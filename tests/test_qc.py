"""composition-maker の検証テスト。

ここで使うデータはすべてテスト用の人工データで、実測データではない。
実行:  python tests/test_qc.py   （pytest があれば  python -m pytest tests）
"""
import math
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import app  # noqa: E402
import qc  # noqa: E402


def spectrum(text):
    sp = app.grid_to_spectra(app.text_to_grid(text))
    assert len(sp) == 1, f"スペクトル数 {len(sp)}"
    s = sp[0]
    return {"name": "t", "rows": s["rows"], "meta": app.spectrum_meta(s, "text", "t.txt", text.encode())}


def status(items, id_):
    return next(i["status"] for i in items if i["id"] == id_)


def check(text, **kw):
    s = spectrum(text)
    items = qc.check_spectrum(s, app.MASS, **kw)
    return s, items, qc.overall(items)


# ------------------------------------------------------------ 正常なデータ
def test_normal_passes():
    s, items, ov = check("Element\tWt%\tAtomic %\nO\t30.00\t65.19\nSi\t20.00\t24.76\nYb\t50.00\t10.05\nTotal\t100.00\t100.00")
    assert ov == qc.PASS, [(i["label"], i["status"]) for i in items]
    assert all(i["status"] in (qc.PASS,) for i in items)


def test_known_composition_yb2si2o7():
    """理論解が既知の人工データ：Yb2Si2O7 の理論質量%から、原子% 2:2:7 が出ること。"""
    M = app.MASS
    fw = 2 * M["Yb"] + 2 * M["Si"] + 7 * M["O"]
    rows = [{"el": "O", "wt": 7 * M["O"] / fw * 100, "sig": None, "at": None},
            {"el": "Si", "wt": 2 * M["Si"] / fw * 100, "sig": None, "at": None},
            {"el": "Yb", "wt": 2 * M["Yb"] / fw * 100, "sig": None, "at": None}]
    c = app.compute(rows, set())
    assert math.isclose(c["O"]["at"], 700 / 11, rel_tol=1e-12)
    assert math.isclose(c["Si"]["at"], 200 / 11, rel_tol=1e-12)
    assert math.isclose(c["Yb"]["at"], 200 / 11, rel_tol=1e-12)
    c2 = app.compute(rows, {"O"})          # O を除外 → カチオン比 1:1、質量%は合計100
    assert math.isclose(c2["Si"]["at"], 50, rel_tol=1e-12) and math.isclose(c2["Yb"]["at"], 50, rel_tol=1e-12)
    assert math.isclose(c2["Si"]["wt"] + c2["Yb"]["wt"], 100, rel_tol=1e-12)


# ------------------------------------------------------------ 異常なデータ
def test_duplicate_element_fails():
    s, items, ov = check("Element\tWt%\nO\t30\nSi\t20\nYb\t25\nYb\t25\nTotal\t100")
    assert status(items, "duplicate") == qc.FAIL and ov == qc.FAIL
    # 合算を選んだときだけ、値が足される
    c = app.compute(s["rows"], set(), merge_dups=True)
    assert math.isclose(c["Yb"]["wt"], 50) and math.isclose(sum(v["at"] for v in c.values()), 100)
    items2 = qc.check_spectrum(s, app.MASS, merge_dups=True)
    assert status(items2, "duplicate") == qc.CAUTION


def test_unparsed_row_is_reported_not_dropped_silently():
    s, items, ov = check("Element\tWt%\nO\t30\nSi K\t20\nYb\t50\nTotal\t100")
    assert [r["el"] for r in s["rows"]] == ["O", "Yb"]            # 後ろの行も読み続ける
    assert status(items, "skipped") == qc.WARNING
    assert status(items, "total_row") == qc.FAIL and ov == qc.FAIL   # 合計 80 と Total 100 が合わない


def test_sum_differs_from_total_row_fails():
    _, items, ov = check("Element\tWt%\nO\t30\nSi\t20\nYb\t40\nTotal\t100")
    assert status(items, "total_row") == qc.FAIL and ov == qc.FAIL


def test_rounding_within_tolerance_passes():
    # 33.33 × 3 = 99.99、Total 100.00 → 差 0.01 は丸め誤差の範囲（3×0.005＋0.005）
    _, items, _ = check("Element\tWt%\nO\t33.33\nSi\t33.33\nYb\t33.33\nTotal\t100.00")
    assert status(items, "total_row") == qc.PASS


def test_no_total_row_is_not_pass():
    _, items, ov = check("Element\tWt%\nO\t30\nSi\t20\nYb\t50")
    assert status(items, "total_row") == qc.NOT_EVALUATED
    assert ov == qc.NOT_EVALUATED                                  # 必須項目が未評価なら PASS にしない


def test_negative_value_warns_and_is_not_modified():
    s, items, ov = check("Element\tWt%\nO\t30\nSi\t20\nYb\t50.5\nC\t-0.5\nTotal\t100")
    assert status(items, "negative") == qc.WARNING and ov == qc.WARNING
    assert next(r for r in s["rows"] if r["el"] == "C")["wt"] == -0.5


def test_missing_cell_warns():
    _, items, _ = check("Element\tWt%\nO\t30\nSi\t\nYb\t50\nTotal\t100")
    assert status(items, "missing") == qc.WARNING
    assert status(items, "total_row") == qc.FAIL


def test_unnormalised_total_levels():
    _, items, _ = check("Element\tWt%\nO\t29.5\nSi\t19.5\nYb\t48\nTotal\t97")
    assert status(items, "sum") == qc.CAUTION
    _, items, _ = check("Element\tWt%\nO\t28\nSi\t18\nYb\t46\nTotal\t92")
    assert status(items, "sum") == qc.WARNING
    _, items, _ = check("Element\tWt%\nO\t28\nSi\t18\nYb\t46\nTotal\t92", thresholds={"total_caution": 10, "total_warning": 20})
    assert status(items, "sum") == qc.PASS                         # 閾値は変更できる


def test_fraction_units_warn():
    _, items, _ = check("Element\tWt%\nO\t0.30\nSi\t0.20\nYb\t0.50\nTotal\t1.00")
    assert status(items, "sum") == qc.WARNING


def test_zero_sum_fails_without_crash():
    s, items, ov = check("Element\tWt%\nO\t0\nSi\t0\nYb\t0\nTotal\t0")
    assert status(items, "sum") == qc.FAIL and ov == qc.FAIL
    c = app.compute(s["rows"], set())                               # ゼロ除算で落ちない
    assert all(v["at"] is None for v in c.values())


def test_all_elements_excluded():
    s = spectrum("Element\tWt%\nO\t30\nSi\t70\nTotal\t100")
    assert app.build_table([s], ["at"], {"O", "Si"}) is None


def test_unknown_symbol_warns():
    s, items, _ = check("Element\tWt%\nO\t30\nXx\t20\nYb\t50\nTotal\t100")
    assert status(items, "unknown") == qc.WARNING
    assert all(v["at"] is None for v in app.compute(s["rows"], set()).values())   # 推測で埋めない


def test_at_percent_mismatch_cautions():
    _, items, _ = check("Element\tWt%\tAtomic %\nO\t30\t70\nSi\t20\t10\nYb\t50\t20\nTotal\t100\t100")
    assert status(items, "at_consistency") == qc.CAUTION


def test_at_percent_low_precision_trace_element_is_not_flagged():
    """微量元素は質量%の有効桁が少ない。その丸めの分は不一致とみなさない。"""
    M = app.MASS
    wt = {"O": 30.000, "Si": 19.902, "Yb": 50.000, "Sb": 0.098}
    a = sum(v / M[k] for k, v in wt.items())
    lines = ["Element\tMass(%)\tAtom(%)"] + [f"{k}\t{v:.3f}\t{(v / M[k]) / a * 100:.4f}" for k, v in wt.items()]
    # Sb の質量%を表示桁の範囲（±0.0005）でずらしても、整合と判定されること
    lines[-1] = f"Sb\t0.098\t{(0.0984 / M['Sb']) / a * 100:.4f}"
    _, items, _ = check("\n".join(lines + ["Total\t100.000\t100.0000"]))
    assert status(items, "at_consistency") == qc.PASS


def test_headerless_guess_warns():
    _, items, _ = check("O 30\nSi 20\nYb 50")
    assert status(items, "header") == qc.WARNING


def test_severe_problem_is_not_offset_by_good_items():
    _, items, ov = check("Element\tWt%\nO\t30\nSi\t20\nYb\t25\nYb\t25\nTotal\t100")
    assert sum(1 for i in items if i["status"] == qc.PASS) >= 4 and ov == qc.FAIL


# ------------------------------------------------------------ 平均・標準偏差
def _two():
    a = spectrum("Element\tWt%\nO\t30\nSi\t20\nYb\t50\nTotal\t100")
    b = spectrum("Element\tWt%\nO\t30\nSi\t20\nYb\t40\nGd\t10\nTotal\t100")
    a["name"], b["name"] = "A", "B"
    return [a, b]


def _cell(tsv, row, col):
    lines = [l.split("\t") for l in tsv.split("\n")]
    return next(l for l in lines if l[0] == row)[lines[0].index(col)]


def test_missing_element_modes():
    sp = _two()
    gd = app.compute(sp[1]["rows"], set())["Gd"]["at"]
    zero = app.build_table(sp, ["at"], set(), dec=4, stats=True, missing="zero")["tsv"]
    present = app.build_table(sp, ["at"], set(), dec=4, stats=True, missing="present")["tsv"]
    none = app.build_table(sp, ["at"], set(), dec=4, stats=True, missing="none")["tsv"]
    assert _cell(zero, "Gd", "Mean") == f"{gd / 2:.4f}"
    assert _cell(present, "Gd", "Mean") == f"{gd:.4f}" and _cell(present, "Gd", "SD") == "–"
    assert _cell(none, "Gd", "Mean") == "–"
    assert _cell(zero, "Gd", "n") == "1" and _cell(zero, "O", "n") == "2"
    assert qc.check_set(sp)[0]["status"] == qc.CAUTION


def test_sd_is_sample_sd():
    a = spectrum("Element\tWt%\nO\t40\nSi\t60\nTotal\t100")
    b = spectrum("Element\tWt%\nO\t50\nSi\t50\nTotal\t100")
    a["name"], b["name"] = "A", "B"
    tsv = app.build_table([a, b], ["wt"], set(), dec=4, stats=True)["tsv"]
    assert _cell(tsv, "O", "SD") == f"{math.sqrt(50):.4f}"          # (40, 50) の不偏標準偏差


# ------------------------------------------------------------ 注記と記録
def test_excluded_note_is_in_table():
    s = spectrum("Element\tWt%\nO\t30\nSi\t20\nYb\t50\nTotal\t100")
    t = app.build_table([s], ["at"], {"O"}, footnotes=["O excluded; renormalized to 100%."])
    assert t["tsv"].endswith("O excluded; renormalized to 100%.") and "O excluded" in t["html"]
    assert app.build_table([s], ["at"], {"O"})["tsv"].count("\n") == t["tsv"].count("\n") - 1


def test_record_is_json_serialisable_and_reproducible():
    import json
    sp = _two()
    per = [qc.check_spectrum(s, app.MASS) for s in sp]
    res = {"per_spectrum": {s["name"]: app.compute(s["rows"], set()) for s in sp}}
    rec1 = qc.build_record(sp, per, qc.check_set(sp), {"excluded_elements": []}, res, app.MASS)
    rec2 = qc.build_record(sp, per, qc.check_set(sp), {"excluded_elements": []}, res, app.MASS)
    j1, j2 = json.loads(json.dumps(rec1, ensure_ascii=False)), json.loads(json.dumps(rec2, ensure_ascii=False))
    j1.pop("created"); j2.pop("created")
    assert j1 == j2                                                 # 同じ入力・設定なら同じ記録
    assert j1["inputs"][0]["sha256"] and j1["environment"]["app_version"] == qc.APP_VERSION
    assert j1["atomic_weights"]["Yb"] == app.MASS["Yb"]


def test_word_table_end_closes_table():
    grid = [["Element", "Wt%"], ["O", "30"], ["Si", "70"], [app.TABLE_END], ["Fe", "15.0"], ["Co", "2"]]
    sp = app.grid_to_spectra(grid)
    assert len(sp) == 1 and [r["el"] for r in sp[0]["rows"]] == ["O", "Si"]


if __name__ == "__main__":
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_") and callable(f)]
    failed = 0
    for n, f in tests:
        try:
            f()
            print("ok   ", n)
        except Exception as e:  # noqa: BLE001
            failed += 1
            print("FAIL ", n, "-", repr(e))
    print(f"{len(tests) - failed} / {len(tests)} passed")
    sys.exit(1 if failed else 0)
