"""Тесты «с подсаженными ошибками»: берём модель, портим её и проверяем, что аудитор ловит именно эту ошибку.
Запуск:  python -m pytest -q tests     (или)   python tests/test_auditor.py
Переменная MODEL_PATH указывает на эталонную модель (по умолчанию — образец из задания)."""
import os, sys, shutil, tempfile, datetime as dt, yaml
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from openpyxl import Workbook, load_workbook
from auditor.core import Model
from auditor import registry, structural, arithmetic, financial, scenarios  # noqa
from auditor.scenarios import recalc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CFG = yaml.safe_load(open(os.path.join(ROOT, "config.yaml")))
MODEL = os.environ.get("MODEL_PATH", os.path.join(ROOT, "sample_models", "Investment_Project_Model_Sample.xlsx"))
TMP = tempfile.mkdtemp()


def need_engine():
    import pytest
    from auditor.scenarios import engine
    if engine() is None:
        pytest.skip("Нужен LibreOffice или MS Excel (Windows) для пересчёта модели")


def run(path, only):
    return {r.id: r for r in registry.run_all(Model(path, CFG), only)}


def mutate(name, fn, do_recalc=True):
    wb = load_workbook(MODEL); fn(wb)
    p = os.path.join(TMP, name + ".xlsx"); wb.save(p)
    if do_recalc:
        need_engine(); recalc(p)
    return p


def _formula_row(wb, sheet="05_Project_Revenue_Opex"):
    ws = wb[sheet]
    for r in range(8, ws.max_row):
        if all(isinstance(ws.cell(r, c).value, str) and str(ws.cell(r, c).value).startswith("=") and not structural._is_input_style(ws.cell(r, c))
               for c in range(3, 23)):          # только расчётная строка, не строка с заливкой «ввод»
            return ws, r
    raise RuntimeError("нет формульной строки")


# ---------- эталон ----------
def test_baseline_known_findings():
    r = run(MODEL, ["S-03", "S-16", "F-12", "F-14"])
    assert r["S-03"].status == "FAIL"          # дрейф дат +365 — реальная ошибка образца
    assert r["S-16"].status == "PASS"
    assert r["F-14"].status == "PASS"
    assert r["F-12"].status == "FAIL"          # WACC не подключён к расчёту


# ---------- подсаженные ошибки в реальной модели ----------
def test_hardcode_in_formula_row():
    def f(wb):
        ws, r = _formula_row(wb); ws.cell(r, 9).value = 123.456
    r = run(mutate("hardcode", f), ["S-07"])
    assert r["S-07"].status == "FAIL" and any("голые числа" in x.issue for x in r["S-07"].findings)


def test_inconsistent_formula():
    def f(wb):
        ws, r = _formula_row(wb); ws.cell(r, 10).value = ws.cell(r, 10).value + "*2"
    r = run(mutate("inconsistent", f), ["S-08"])
    assert r["S-08"].status == "FAIL" and any(x.severity == "High" for x in r["S-08"].findings)


def test_error_cell():
    def f(wb):
        ws, r = _formula_row(wb); ws.cell(r, 8).value = "=1/0"
    r = run(mutate("div0", f), ["S-01"])
    assert r["S-01"].status == "FAIL" and r["S-01"].findings[0].severity == "Critical"


def test_circular_reference():
    def f(wb):
        wb["02_Gen_Assumptions"]["C24"].value = "=C24*1.1"
    r = run(mutate("circ", f, do_recalc=False), ["S-16"])
    assert r["S-16"].status == "FAIL"


def test_hidden_sheet():
    r = run(mutate("hidden", lambda wb: setattr(wb["06_Working_Capital"], "sheet_state", "hidden"), do_recalc=False), ["S-11"])
    assert r["S-11"].status == "FAIL"


def test_bad_scenario_and_final_year():
    def f(wb):
        wb["00_Cover"]["B19"].value = "Midcase"; wb["00_Cover"]["B18"].value = 2040
    r = run(mutate("scen", f), ["S-04", "S-05"])
    assert r["S-04"].status == "FAIL" and r["S-05"].status == "FAIL"


def test_external_link_formula():
    def f(wb):
        ws, r = _formula_row(wb); ws.cell(r, 5).value = "='[1]16_Result'!B13"
    r = run(mutate("ext", f, do_recalc=False), ["S-10"])
    assert r["S-10"].status == "FAIL"


def test_scenario_engine_control_and_stress():
    """Контроль движка пересчёта (C-00) и стресс-тесты (C-02) на исправной модели."""
    need_engine()
    m = Model(MODEL, CFG); m.run_scenarios = True
    r = {x.id: x for x in registry.run_all(m, ["C-00", "C-02"])}
    assert r["C-00"].status == "PASS" and r["C-02"].status == "PASS"


def test_stress_catches_price_not_wired_to_revenue():
    """Подсаженная ошибка: выручка не зависит от цены (жёсткая цена) — C-02 «цена=0» обязан это поймать."""
    def f(wb):
        ws = wb["05_Project_Revenue_Opex"]
        for r in range(8, ws.max_row):
            if str(ws.cell(r, 1).value).strip() == "Oil revenue" and str(ws.cell(r, 3).value).startswith("="):
                for c in range(3, 23):
                    ws.cell(r, c).value = "=1000"          # выручка зашита, цена и объём не влияют
    p = mutate("price_unwired", f)
    m = Model(p, CFG); m.run_scenarios = True
    r = {x.id: x for x in registry.run_all(m, ["C-02"])}
    assert r["C-02"].status == "FAIL", r["C-02"].evidence


# ---------- синтетический DCF для проверок A-01…A-10, F-10, F-11 ----------
def build_dcf(path, break_npv=False, break_cum=False, bad_period=False):
    wb = Workbook(); cv = wb.active; cv.title = "00_Cover"
    cv["B15"] = dt.datetime(2025, 12, 31); cv["B18"] = 2030; cv["B19"] = "Base"; cv["B20"] = 2
    wb.create_sheet("01_Lists")
    g = wb.create_sheet("02_Gen_Assumptions"); n = 5
    for i in range(n):
        g.cell(5, 3 + i, dt.datetime(2026 + i, 12, 31)); g.cell(6, 3 + i, 2026 + i)
    g["A49"] = "Project discount rate / WACC"
    for i in range(n): g.cell(49, 3 + i, 0.15)
    d = wb.create_sheet("16_DCF")
    for i in range(n):
        d.cell(5, 3 + i, dt.datetime(2026 + i, 12, 31)); d.cell(6, 3 + i, 2026 + i)
    flows = [-100, -50, 60, 80, 90]
    labels = {8: "Oil revenue", 9: "Total cost", 10: "Total petroleum fiscal charges nominal", 11: "CIT without leverage", 12: "Change in net working capital",
              13: "Cash project CAPEX", 14: "Free cash flow nominal", 15: "Cumulative undiscounted project FCF", 18: "Discount period",
              19: "Project WACC", 20: "Discount factor", 21: "Present value of project free cash flow", 22: "Cumulative discounted project FCF"}
    for r, t in labels.items(): d.cell(r, 1, t)
    rev, cost, fis, cit, wc, capex = [0, 0, 100, 130, 150], [0, 0, 20, 25, 30], [0, 0, 10, 15, 15], [0, 0, 5, 5, 5], [0, 0, 0, 0, 0], [100, 50, 5, 5, 10]
    for i in range(n):
        c = L = chr(ord("C") + i)
        d[f"{c}8"], d[f"{c}9"], d[f"{c}10"], d[f"{c}11"], d[f"{c}12"], d[f"{c}13"] = rev[i], cost[i], fis[i], cit[i], wc[i], capex[i]
        d[f"{c}14"] = f"={c}8-{c}9-{c}10-{c}11-{c}12-{c}13"
        d[f"{c}15"] = f"=SUM($C14:{c}14)" if not break_cum or i != 3 else f"=SUM($C14:{c}14)+7"
        d[f"{c}18"] = i + 1 if not (bad_period and i == 2) else 2
        d[f"{c}19"] = 0.15; d[f"{c}20"] = f"=1/(1+{c}19)^{c}18"
        d[f"{c}21"] = f"={c}14*{c}20"; d[f"{c}22"] = f"=SUM($C21:{c}21)"
    r = wb.create_sheet("16_Result")
    for row, t in ((13, "Project NPV"), (14, "Project IRR"), (11, "Total cash project CAPEX"), (12, "Peak funding requirement")): r.cell(row, 1, t)
    r["B13"] = "=SUM('16_DCF'!C21:G21)" if not break_npv else "=SUM('16_DCF'!C21:F21)"      # обрезанная сумма
    r["B14"] = "=IRR('16_DCF'!C14:G14)"; r["B11"] = "=SUM('16_DCF'!C13:G13)"; r["B12"] = "=-MIN('16_DCF'!C15:G15)"
    wb.save(path); need_engine(); recalc(path)


def test_dcf_clean_passes():
    p = os.path.join(TMP, "dcf_ok.xlsx"); build_dcf(p)
    r = run(p, ["A-0", "A-10", "F-10"])
    for k in ("A-01", "A-02", "A-03", "A-04", "A-05", "A-06", "A-08", "A-09"):
        assert r[k].status == "PASS", (k, r[k].evidence)


def test_dcf_truncated_npv_caught():
    p = os.path.join(TMP, "dcf_npv.xlsx"); build_dcf(p, break_npv=True)
    r = run(p, ["A-03", "A-06"])
    assert r["A-03"].status == "FAIL" and r["A-03"].findings[0].severity == "Critical"
    assert r["A-06"].status == "FAIL"


def test_dcf_bad_cumulative_caught():
    p = os.path.join(TMP, "dcf_cum.xlsx"); build_dcf(p, break_cum=True)
    assert run(p, ["A-01"])["A-01"].status == "FAIL"


def test_dcf_wrong_discount_period_caught():
    p = os.path.join(TMP, "dcf_per.xlsx"); build_dcf(p, bad_period=True)
    assert run(p, ["A-09"])["A-09"].status == "FAIL"


if __name__ == "__main__":
    fails = 0
    for name, fn in sorted(globals().items()):
        if name.startswith("test_"):
            try:
                fn(); print("PASS ", name)
            except Exception as e:
                fails += 1; print("FAIL ", name, "→", repr(e)[:200])
    shutil.rmtree(TMP, ignore_errors=True)
    sys.exit(1 if fails else 0)
