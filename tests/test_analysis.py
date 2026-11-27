"""Тесты модулей анализа: финансовая математика сверяется с известными ответами,
автоопределение — на двух моделях с разной разметкой. Запуск: python -m pytest -q tests"""
import os, sys
import numpy as np
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from analysis.valuation import Inputs, npv, irr, payback, corporate_tax, build_fcf, metrics
from analysis.extract import ModelData
from analysis import risk
import pipeline

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SAMPLE = os.path.join(ROOT, "sample_models", "Investment_Project_Model_Sample.xlsx")
DEMO = os.path.join(ROOT, "sample_models", "Demo_Retail_Chain_RU.xlsx")


def test_npv_irr_textbook():
    f = np.array([-100, 30, 40, 50, 20.0]); t = np.arange(1, 6, dtype=float)
    # NPV при 10% (дисконтирование на конец года, первый поток через год)
    exp = sum(x / 1.1 ** (i + 1) for i, x in enumerate(f))
    assert abs(npv(0.10, f, t) - exp) < 1e-9
    r = irr(f, t)
    assert abs(npv(r, f, t)) < 1e-6 and 0.1 < r < 0.2


def test_irr_with_decommissioning_outflow():
    # поток с оттоком в конце (ликвидация): две смены знака — IRR всё равно находится
    f = np.array([-100, 60, 60, 60, -30.0]); t = np.arange(1, 6, dtype=float)
    r = irr(f, t)
    assert r is not None and not np.isnan(r) and abs(npv(r, f, t)) < 1e-6


def test_payback_interpolation():
    assert abs(payback([-100, 50, 50, 50], np.array([1, 2, 3, 4.0])) - 3.0) < 1e-9
    assert abs(payback([-100, 40, 40, 40], np.array([1, 2, 3, 4.0])) - 3.5) < 1e-9
    assert payback([-100, 10, 10], np.array([1, 2, 3.0])) is None


def test_tax_loss_carryforward():
    tax = corporate_tax(np.array([-50, 30, 40.0]), 0.2)
    assert np.allclose(tax, [0, 0, 4.0])          # убыток 50 гасит 30, остаток 20 гасит часть 40


def test_build_fcf_identity():
    inp = Inputs(years=[2026, 2027, 2028], revenue=np.array([0, 100, 100.0]), opex=np.array([0, 40, 40.0]),
                 capex=np.array([80, 0, 0.0]), dep=np.array([0, 40, 40.0]), cit_rate=0.2, wacc=0.1)
    fl = build_fcf(inp)
    assert np.allclose(fl["FCF"], [-80, 60 - 4, 60 - 4])     # EBIT 20 → налог 4
    m = metrics(inp, fl["FCF"])
    assert m["NPV"] > 0 and m["IRR"] > 0.1 and m["PI"] > 1


def test_sensitivity_direction():
    inp = Inputs(years=list(range(2026, 2036)), revenue=np.r_[0, np.full(9, 100.0)], opex=np.r_[0, np.full(9, 50.0)],
                 capex=np.r_[200, np.zeros(9)], wacc=0.1)
    base, rows = risk.one_way(inp)
    r = {x["key"]: x for x in rows}
    assert r["price"]["+20%"] > base > r["price"]["-20%"]
    assert r["capex"]["+20%"] < base and r["wacc"]["+20%"] < base and r["opex"]["+20%"] < base
    mc = risk.monte_carlo(inp, n=2000)
    assert 0 <= mc["prob_loss"] <= 1 and mc["p5"] < mc["p50"] < mc["p95"]


def test_detect_on_course_sample():
    md = ModelData(SAMPLE); m = md.detect()
    assert md.years[0] == 2026 and len(md.years) == 20 and md.currency == "KZT bn"
    assert m["revenue"].unit == "KZT bn" and "CAPEX" in m["capex"].label and m["wacc"].values[0] == 0.15


def test_detect_on_other_layout():
    md = ModelData(DEMO); m = md.detect()
    assert md.years[0] == 2027 and m["revenue"].label == "Выручка" and m["fcf"] is not None
    assert m["cogs"] is not None and m["opex"] is not None and abs(m["wacc"].values[0] - 0.14) < 1e-9


def test_full_pipeline_both_models():
    for p in (SAMPLE, DEMO):
        o = pipeline.analyze(p, settings={"mc_n": 1000})
        assert o["metrics"] is not None and o["decision"]["verdict"]
        assert o["audit"]["status"] in ("OK", "WARNING", "ERROR")
