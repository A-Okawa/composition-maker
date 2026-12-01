"""品質管理（QC）と解析記録。

ここにある関数は判定と記録だけを行い、データの値は変更しない。
判定は PASS / CAUTION / WARNING / FAIL / NOT EVALUATED の5段階。
総合評価は最も悪い項目を採用し、良好な項目で相殺しない。
必須項目（合計と Total 行の照合）が未評価のときは PASS にしない。
"""
import datetime
import hashlib
import math
import platform
import subprocess
from importlib import metadata
from pathlib import Path

APP_VERSION = "0.3.0"

PASS, CAUTION, WARNING, FAIL, NOT_EVALUATED = "PASS", "CAUTION", "WARNING", "FAIL", "NOT EVALUATED"
_RANK = {PASS: 0, CAUTION: 1, WARNING: 2, FAIL: 3}

# 質量%合計の判定幅。確立した基準はないため暫定値で、画面から変更できる。
DEFAULT_THRESHOLDS = {"total_caution": 2.0, "total_warning": 5.0}

# 原子%（ファイル値）と質量%からの換算値の差に見込む相対幅。原子量表の版の違いを吸収するための暫定値。
AT_REL_TOL = 0.002


def _item(id_, label, status, value="", criterion="", reason="", rows="", advice="", required=False):
    return {"id": id_, "label": label, "status": status, "value": value, "criterion": criterion,
            "reason": reason, "rows": rows, "advice": advice, "required": required}


def decimals(s):
    """数値の文字列の小数点以下の桁数。文字列がなければ None。"""
    if not s:
        return None
    s = str(s).strip().lower().split("e")[0]
    return len(s.split(".")[1]) if "." in s else 0


def _half_unit(row, key, default_dec):
    d = decimals(row.get(key + "_s"))
    d = default_dec if d is None else d
    return 0.5 * 10 ** (-d)


def _where(rows):
    """行の場所を人が読める形にする（行番号があれば付ける）。"""
    out = []
    for r in rows:
        out.append(f"{r['el']}（{r['line']}行目）" if r.get("line") else str(r["el"]))
    return "、".join(out)


def overall(items):
    """項目のリストから総合評価を返す。"""
    ranked = [i["status"] for i in items if i["status"] in _RANK]
    worst = max(ranked, key=lambda s: _RANK[s]) if ranked else NOT_EVALUATED
    if worst == PASS and any(i["required"] and i["status"] == NOT_EVALUATED for i in items):
        return NOT_EVALUATED
    return worst


def check_spectrum(sp, mass, thresholds=None, merge_dups=False):
    """1スペクトルの入力データを検証する。sp は {name, rows, meta}。値は変更しない。"""
    thr = dict(DEFAULT_THRESHOLDS, **(thresholds or {}))
    rows = sp["rows"]
    meta = sp.get("meta") or {}
    img = meta.get("image")
    default_dec = 3 if img else 2
    items = []

    # --- 重複した元素
    seen, dups = {}, []
    for r in rows:
        seen.setdefault(r["el"], []).append(r)
    dups = [v for v in seen.values() if len(v) > 1]
    if dups:
        where = "；".join(_where(v) for v in dups)
        if merge_dups:
            items.append(_item("duplicate", "重複した元素", CAUTION, where, "同じ元素は1行だけ",
                               "同じ元素が複数行あります。設定により質量%・原子%を合算しました（σは合算できないため空欄）。",
                               where, "合算が妥当か（別の線種の結果ではないか）を元データで確認してください。"))
        else:
            items.append(_item("duplicate", "重複した元素", FAIL, where, "同じ元素は1行だけ",
                               "同じ元素が複数行あります。このままでは後ろの行だけが使われ、組成が正しく計算されません。",
                               where, "元データを確認し、必要なら「重複した元素の行を合算する」を選んでください。"))
    else:
        items.append(_item("duplicate", "重複した元素", PASS, "なし", "同じ元素は1行だけ"))

    # --- 表の中で解釈できなかった行
    skipped = meta.get("skipped") or []
    if skipped:
        txt = "；".join(f"{s['line']}行目「{s['text']}」" for s in skipped)
        items.append(_item("skipped", "解釈できなかった行", WARNING, f"{len(skipped)} 行", "表のすべての行を解釈できる",
                           "表の中に、元素の行として読めない行がありました。その行は計算に入っていません。",
                           txt, "元データの該当行を確認してください。"))
    else:
        items.append(_item("skipped", "解釈できなかった行", PASS, "なし", "表のすべての行を解釈できる"))

    # --- 読み込み方法
    if meta.get("guess"):
        items.append(_item("header", "列の見出し", WARNING, "見出しなし", "元素と質量%（または原子%）の見出しがある",
                           "見出しが見つからなかったため、元素記号の次の数値を質量%とみなして読み込みました。",
                           "", "数値が質量%であることを確認してください。"))
    else:
        cols = meta.get("cols") or {}
        used = "、".join(f"{k}＝「{v}」" for k, v in cols.items() if v)
        items.append(_item("header", "列の見出し", PASS, used or "読み取り済み", "元素と質量%（または原子%）の見出しがある"))

    has_wt = any(r["wt"] is not None for r in rows)
    main = "wt" if has_wt else "at"
    main_name = "質量%" if has_wt else "原子%"
    vals = [r[main] for r in rows]

    # --- 空欄
    missing = [r for r in rows if r[main] is None]
    if missing:
        items.append(_item("missing", "空欄・数値でないセル", WARNING, f"{len(missing)} 行", f"すべての行に{main_name}がある",
                           f"{main_name}が空欄、または数値として読めない行があります。その元素は計算から外れています。",
                           _where(missing), "元データの該当セルを確認してください。"))
    else:
        items.append(_item("missing", "空欄・数値でないセル", PASS, "なし", f"すべての行に{main_name}がある"))

    # --- 負の値
    neg = [r for r in rows if r[main] is not None and r[main] < 0]
    if neg:
        items.append(_item("negative", "負の値", WARNING, "、".join(f"{r['el']} {r[main]:g}" for r in neg), "すべて 0 以上",
                           "濃度が負の行があります。値はそのまま計算に使っています（修正していません）。",
                           _where(neg), "検出下限以下の元素でないか確認し、不要なら「除外する元素」で外してください。"))
    else:
        items.append(_item("negative", "負の値", PASS, "なし", "すべて 0 以上"))

    # --- 原子量が分からない記号
    unknown = [r for r in rows if r["el"] not in mass]
    if unknown:
        items.append(_item("unknown", "元素記号", WARNING, "、".join(sorted({r["el"] for r in unknown})), "原子量表にある記号",
                           "原子量が分からない記号があります。質量%と原子%の換算はできません。",
                           _where(unknown), "記号の読み違いでないか確認してください。"))
    else:
        items.append(_item("unknown", "元素記号", PASS, "すべて既知", "原子量表にある記号"))

    # --- 合計
    present = [v for v in vals if v is not None]
    total = sum(present) if present else None
    finite = total is not None and math.isfinite(total)
    if not finite or total <= 0:
        items.append(_item("sum", f"{main_name}の合計", FAIL, "計算不能" if total is None else f"{total:g}", "合計が正の有限値",
                           "合計が 0 以下、または計算できません。組成を求められません。", "", "元データを確認してください。"))
    elif not has_wt:
        items.append(_item("sum", "原子%の合計", PASS, f"{total:.3f}", "合計が正の有限値", "質量%の列がないため、原子%を100%に規格化して使います。"))
    elif total <= 1.5:
        items.append(_item("sum", "質量%の合計", WARNING, f"{total:.4f}", "100 付近",
                           "合計が 1 付近です。% ではなく小数（0–1）で書かれている可能性があります。値はそのまま使っています。",
                           "", "単位を確認してください。"))
    else:
        dev = abs(total - 100)
        crit = f"|合計−100| ≤ {thr['total_caution']:g}（暫定値。{thr['total_warning']:g} を超えると WARNING）"
        if dev > thr["total_warning"]:
            st_, why = WARNING, "合計が100%から大きく外れています。規格化されていない結果、または測定・読み込みに問題がある可能性があります。"
        elif dev > thr["total_caution"]:
            st_, why = CAUTION, "合計が100%から外れています。規格化されていない結果の可能性があります。"
        else:
            st_, why = PASS, ""
        items.append(_item("sum", "質量%の合計", st_, f"{total:.3f}", crit, why, "",
                           "" if st_ == PASS else "規格化の有無と測定条件を確認してください。値は変更していません。"))

    # --- 合計と Total 行の照合（必須）
    rep = meta.get("total_wt") if has_wt else meta.get("total_at")
    if rep is None or not finite:
        why = ("画像から Total 行を読み取れませんでした。" if img else "レポートに Total（合計）の行がないか、読み取れませんでした。")
        items.append(_item("total_row", "合計と Total 行の照合", NOT_EVALUATED, "", "差が丸め誤差の範囲内",
                           why + "行の読み落としがないことを確認できていません。", "",
                           "元データの行数と見比べてください。", required=True))
    else:
        tol = sum(_half_unit(r, main, default_dec) for r in rows if r[main] is not None)
        tol += 0.5 * 10 ** (-(decimals(meta.get("total_s")) if decimals(meta.get("total_s")) is not None else default_dec)) + 1e-9
        diff = abs(total - rep)
        crit = f"|合計−Total| ≤ {tol:.4g}（各値の表示桁の丸め誤差の和）"
        if diff > tol:
            items.append(_item("total_row", "合計と Total 行の照合", FAIL, f"合計 {total:.4f}、Total {rep:g}、差 {diff:.4f}", crit,
                               "読み込んだ値の合計が、レポートの Total と一致しません。行の読み落とし、または数値の読み違いがあります。",
                               "", "元データと行ごとに見比べてください。", required=True))
        else:
            items.append(_item("total_row", "合計と Total 行の照合", PASS, f"差 {diff:.4f}", crit, required=True))

    # --- 原子%（ファイルの値）と質量%からの換算値
    both = [r for r in rows if r["wt"] is not None and r["at"] is not None]
    if len(both) >= 2 and len(both) == len(rows) and not unknown and not dups and finite and total > 0:
        a = sum(r["wt"] / mass[r["el"]] for r in rows)
        bad, worst = [], 0.0
        for r in rows:
            calc = (r["wt"] / mass[r["el"]]) / a * 100 if a > 0 else float("nan")
            d = abs(calc - r["at"])
            worst = max(worst, d)
            # 許容幅：原子%の表示桁の丸め ＋ 質量%の表示桁の丸めが原子%に及ぼす分 ＋ 原子量表の違い
            wt_part = abs(r["at"]) * _half_unit(r, "wt", default_dec) / abs(r["wt"]) if r["wt"] else 0.0
            if d > _half_unit(r, "at", 4 if img else 2) + wt_part + AT_REL_TOL * abs(r["at"]) + 1e-9:
                bad.append(f"{r['el']}（ファイル {r['at']:g}、換算 {calc:.4f}）")
        crit = f"差 ≤ 質量%・原子%の表示桁の丸め誤差 ＋ 値の {AT_REL_TOL * 100:g}%（原子量表の違いを見込む暫定値）"
        if bad:
            items.append(_item("at_consistency", "原子%の整合", CAUTION, f"最大差 {worst:.4f}", crit,
                               "ファイルの原子%と、質量%から換算した原子%が一致しません。表には換算値を使っています。",
                               "、".join(bad), "列の取り違え、または装置側で別の規格化（酸化物換算など）をしていないか確認してください。"))
        else:
            items.append(_item("at_consistency", "原子%の整合", PASS, f"最大差 {worst:.4f}", crit))
    else:
        items.append(_item("at_consistency", "原子%の整合", NOT_EVALUATED, "", "ファイルの原子%と換算値が一致",
                           "質量%と原子%の両方がそろっていないため、照合していません。"))

    # --- 画像からの読み取り
    if img:
        fails = img.get("ratio_fail") or []
        if fails or img.get("lost") or img.get("at_sum_bad") or img.get("unknown_rows") or img.get("dup"):
            parts = []
            if img.get("lost"):
                parts.append(f"数値を読み取れなかった行が {img['lost']} 行")
            if fails:
                parts.append("原子量と合わない行：" + "、".join(fails))
            if img.get("unknown_rows"):
                parts.append(f"元素を決められない行が {img['unknown_rows']} 行")
            if img.get("at_sum_bad") is not None:
                parts.append(f"原子%の合計が {img['at_sum_bad']:.4f}")
            if img.get("dup"):
                parts.append("同じ元素が複数行：" + "、".join(img["dup"]))
            st_ = FAIL if (img.get("at_sum_bad") is not None or img.get("lost")) else WARNING
            items.append(_item("ocr_check", "画像の読み取り照合", st_, "；".join(parts),
                               "原子%の合計が 100、各行の 質量%÷原子% が原子量に比例",
                               "文字認識の誤り、または行の読み落としが疑われます。", "", "元の画像と行ごとに見比べてください。"))
        else:
            items.append(_item("ocr_check", "画像の読み取り照合", PASS, "不一致なし",
                               "原子%の合計が 100、各行の 質量%÷原子% が原子量に比例"))
        ne = img.get("ratio_not_evaluated") or []
        if ne:
            items.append(_item("ocr_ratio_ne", "原子量による照合ができない行", NOT_EVALUATED, "、".join(ne),
                               "質量%÷原子% が原子量に比例",
                               "値が小さく有効桁が足りないため、原子量との照合で読み違いを検出できません。",
                               "、".join(ne), "元の画像の数値と見比べてください。"))
        inferred = img.get("inferred") or []
        if inferred:
            items.append(_item("ocr_symbol", "元素記号の決め方", CAUTION, f"{len(inferred)} 行を数値から推定",
                               "元素記号を文字として読み取れる",
                               "元素記号の文字を読み取れなかった（または数値と矛盾した）行は、質量%÷原子% から原子量を求めて元素を決めています。",
                               "、".join(inferred), "元の画像の元素記号と見比べてください。"))
        else:
            items.append(_item("ocr_symbol", "元素記号の決め方", PASS, "すべて文字として読み取り", "元素記号を文字として読み取れる"))
        fixes = img.get("corrections") or []
        if fixes:
            items.append(_item("ocr_fix", "読み取り文字の補正", CAUTION, f"{len(fixes)} 箇所", "補正なし",
                               "数字として読めるように、紛らわしい文字を置き換えました（例：O→0、-→.）。",
                               "、".join(f"「{a}」→{b}" for a, b in fixes), "元の画像の数値と見比べてください。"))
        else:
            items.append(_item("ocr_fix", "読み取り文字の補正", PASS, "なし", "補正なし"))
    return items


def check_set(spectra):
    """複数スペクトルにまたがる確認。"""
    items = []
    if len(spectra) < 2:
        return items
    sets = [{r["el"] for r in s["rows"]} for s in spectra]
    union = set().union(*sets)
    gaps = []
    for s, have in zip(spectra, sets):
        lack = sorted(union - have)
        if lack:
            gaps.append(f"{s['name']}：{'・'.join(lack)}")
    if gaps:
        items.append(_item("missing_elements", "スペクトル間の元素の違い", CAUTION, f"{len(gaps)} スペクトル", "すべてのスペクトルで同じ元素",
                           "一部のスペクトルにしかない元素があります。平均・標準偏差は「未検出の元素の扱い」の設定に従います。",
                           "；".join(gaps), "未検出なのか、定量の対象から外れただけなのかを確認してください。"))
    else:
        items.append(_item("missing_elements", "スペクトル間の元素の違い", PASS, "なし", "すべてのスペクトルで同じ元素"))
    return items


# ---------------------------------------------------------------- 解析記録
def sha256(data):
    return hashlib.sha256(data).hexdigest()


def _git_commit():
    try:
        here = Path(__file__).resolve().parent
        out = subprocess.run(["git", "-C", str(here), "rev-parse", "HEAD"], capture_output=True, text=True, timeout=3)
        return out.stdout.strip() or None
    except Exception:
        return None


def environment():
    libs = {}
    for name in ("streamlit", "pandas", "matplotlib", "numpy", "Pillow", "rapidocr-onnxruntime", "onnxruntime"):
        try:
            libs[name] = metadata.version(name)
        except metadata.PackageNotFoundError:
            libs[name] = None
    return {"app": "composition-maker", "app_version": APP_VERSION, "git_commit": _git_commit(),
            "python": platform.python_version(), "platform": platform.platform(), "libraries": libs}


def build_record(spectra, per_spectrum_items, set_items, settings, results, mass):
    """解析記録（JSON にできる dict）を作る。"""
    used = sorted({r["el"] for s in spectra for r in s["rows"]})
    inputs = []
    for s, items in zip(spectra, per_spectrum_items):
        meta = s.get("meta") or {}
        inputs.append({
            "name": s["name"], "source": s.get("src"), "file": meta.get("file"), "sha256": meta.get("sha256"),
            "bytes": meta.get("bytes"), "kind": meta.get("kind"), "rows_read": len(s["rows"]),
            "columns": meta.get("cols"), "reported_total_wt": meta.get("total_wt"), "reported_total_at": meta.get("total_at"),
            "skipped_rows": meta.get("skipped") or [], "headerless_guess": bool(meta.get("guess")),
            "image": meta.get("image"),
            "raw_rows": [{"element": r["el"], "wt": r["wt"], "sigma": r.get("sig"), "at": r["at"], "line": r.get("line")} for r in s["rows"]],
            "qc_overall": overall(items), "qc_items": items,
        })
    return {
        "created": datetime.datetime.now().astimezone().isoformat(timespec="seconds"),
        "environment": environment(),
        "settings": settings,
        "formulas": {
            "atomic_percent": "at_i = (wt_i / M_i) / sum_j(wt_j / M_j) * 100",
            "renormalization": "除外した元素を除き、残りの質量%を合計100%に換算（係数 = 100 / 残りの合計）。σも同じ係数を掛ける",
            "sd": "不偏標準偏差（n−1）",
        },
        "atomic_weights": {el: mass.get(el) for el in used},
        "inputs": inputs,
        "set_qc_items": set_items,
        "qc_overall": overall([i for items in per_spectrum_items for i in items] + set_items),
        "results": results,
    }


def qc_rows(spectra, per_spectrum_items, set_items):
    """QC レポートを表（list of dict）にする。CSV 出力と画面表示で共用。"""
    out = []
    for s, items in zip(spectra, per_spectrum_items):
        for i in items:
            out.append({"スペクトル": s["name"], "項目": i["label"], "判定": i["status"], "評価値": i["value"],
                        "判定基準": i["criterion"], "理由": i["reason"], "該当箇所": i["rows"], "確認事項": i["advice"]})
    for i in set_items:
        out.append({"スペクトル": "（全体）", "項目": i["label"], "判定": i["status"], "評価値": i["value"],
                    "判定基準": i["criterion"], "理由": i["reason"], "該当箇所": i["rows"], "確認事項": i["advice"]})
    return out
