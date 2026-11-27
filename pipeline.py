"""Оркестратор: один вызов analyze() = аудит + извлечение данных + оценка + фин. анализ + риски + решение.
Используется и веб-интерфейсом (app.py), и командной строкой (audit.py)."""
import os, datetime as dt, yaml
import numpy as np
from auditor.core import Model
from auditor import registry, structural, arithmetic, financial, scenarios as audit_scen  # noqa: F401 (регистрация проверок)
from auditor.autoconfig import adapt
from auditor.report import model_status
from analysis.extract import ModelData, ITEMS
from analysis.valuation import Inputs, build_fcf, model_based_fcf, metrics
from analysis import ratios as R, risk, decision

ROOT = os.path.dirname(os.path.abspath(__file__))
BASE_CFG = yaml.safe_load(open(os.path.join(ROOT, "config.yaml"), encoding="utf-8"))

DEFAULTS = dict(wacc=None, cit_rate=0.20, val_year=None, mc_n=10000, run_audit=True, run_recalc=False,
                price_sd=0.15, volume_sd=0.10, capex_max=1.4, opex_max=1.25, wacc_pp=0.02, seed=42)


def load(path):
    """Тяжёлая часть, не зависящая от настроек: чтение книги и индекс строк."""
    return ModelData(path)


def run_audit(path, md, recalc=False):
    cfg = adapt(BASE_CFG, path, md)
    m = Model(path, cfg); m.run_scenarios = recalc
    res = registry.run_all(m)
    return {"results": res, "status": model_status([f for r in res for f in r.findings]), "notes": cfg["_notes"],
            "layout_matches_sample": cfg["_layout_matches_sample"], "extra": getattr(m, "extra", None), "wf": m.wf}


def _arr(l):
    return None if l is None or not l.nonzero else np.array(l.values, float)


def build_inputs(md, mapping, s):
    years = md.years
    wl = mapping.get("wacc")
    wacc = s["wacc"]
    if wacc is None and wl is not None:
        nz = [v for v in wl.values if 0 < v < 0.6]
        wacc = nz[0] if nz else None
    notes = []
    if wacc is None:
        wacc = 0.12; notes.append("Ставка дисконтирования в модели не найдена — использовано 12% (измените в настройках слева).")
    vy = s["val_year"]
    if vy is None:
        vd = next((v for k, v in md.meta.items() if "valuation" in k.lower() or "дата оценки" in k.lower()), None)
        vy = vd.year if isinstance(vd, (dt.datetime, dt.date)) else (years[0] - 1 if years else None)
        if isinstance(vd, (dt.datetime, dt.date)) and vd.month < 12:
            vy = vd.year - 1
    opex = _arr(mapping.get("opex")); cogs = _arr(mapping.get("cogs"))
    if cogs is not None:
        opex = np.abs(cogs) + (np.abs(opex) if opex is not None else 0)
        if _arr(mapping.get("opex")) is not None:
            notes.append("Затраты = себестоимость + операционные расходы.")
    inp = Inputs(years=years, revenue=_arr(mapping.get("revenue")), opex=opex, fiscal=_arr(mapping.get("fiscal")),
                 capex=_arr(mapping.get("capex")), wc=_arr(mapping.get("wc_change")), dep=_arr(mapping.get("depreciation")),
                 tax=_arr(mapping.get("tax")), fcf_model=_arr(mapping.get("fcf")), production=_arr(mapping.get("production")),
                 wacc=float(wacc), cit_rate=s["cit_rate"], val_year=vy, notes=notes)
    # нет OPEX, но есть EBITDA: OPEX = Выручка − EBITDA − фискальные
    if inp.opex is None and inp.revenue is not None and _arr(mapping.get("ebitda")) is not None:
        fis = inp.fiscal if inp.fiscal is not None else 0
        inp.opex = inp.revenue - _arr(mapping["ebitda"]) - np.abs(fis)
        notes.append("OPEX рассчитан как Выручка − EBITDA − фискальные платежи.")
    if inp.tax is None and inp.can_rebuild:
        notes.append(f"Налог на прибыль в модели не заполнен — рассчитан независимо по ставке {inp.cit_rate:.0%} с переносом убытков.")
    if inp.dep is None and inp.can_rebuild:
        notes.append("Амортизация не найдена — налоговая база не уменьшена на D&A (консервативно).")
    if inp.wc is None and inp.can_rebuild:
        notes.append("Изменение оборотного капитала не найдено — принято равным нулю.")
    return inp


def analyze(path, overrides=None, settings=None, md=None, audit=None):
    s = {**DEFAULTS, **(settings or {})}
    md = md or load(path)
    mapping = md.detect()
    for k, v in (overrides or {}).items():
        mapping[k] = md.line(v) if v else None
    out = {"file": os.path.basename(path), "md": md, "mapping": mapping, "settings": s, "currency": md.currency}
    out["audit"] = audit if audit is not None else (run_audit(path, md, s["run_recalc"]) if s["run_audit"] else None)

    inp = build_inputs(md, mapping, s) if md.years else None
    out["inputs"] = inp
    ok = inp is not None and (inp.can_rebuild or inp.fcf_model is not None)
    if ok:
        flows = build_fcf(inp) if inp.can_rebuild else None
        fcf = model_based_fcf(inp)
        met = metrics(inp, fcf)
        out.update(flows=flows, fcf=fcf, metrics=met)
        out["fcf_source"] = "FCF из модели" if inp.fcf_model is not None else "FCF собран аудитором из компонентов модели"
        if inp.fcf_model is not None and flows is not None:
            d = float(np.abs(inp.fcf_model - flows["FCF"]).max())
            out["fcf_gap"] = d
        mn = mapping.get("model_npv")
        out["model_npv"] = mn.values[0] if mn is not None else None
        out["ratios"] = R.compute(mapping, flows)
        if inp.can_rebuild:
            out["sens_base"], out["tornado"] = risk.one_way(inp)
            out["delay"] = risk.delay_test(inp)
            out["grid_price_wacc"] = risk.two_way(inp, "price", "wacc")
            out["grid_price_capex"] = risk.two_way(inp, "price", "capex")
            out["breakeven"] = risk.breakeven(inp)
            out["scenarios"] = risk.scenarios(inp)
            out["mc"] = risk.monte_carlo(inp, n=int(s["mc_n"]), seed=int(s["seed"]), price_sd=s["price_sd"], volume_sd=s["volume_sd"],
                                         opex_rng=(0.9, 1.0, s["opex_max"]), capex_rng=(0.9, 1.0, s["capex_max"]), wacc_pp=s["wacc_pp"])
        else:
            out["ratios"] = R.compute(mapping, None)
    else:
        out.update(metrics=None, ratios=R.compute(mapping, None))
    out["decision"] = decision.decide(out["audit"]["status"] if out["audit"] else None, out.get("metrics"), out.get("mc"),
                                      out.get("breakeven"), out.get("scenarios"), md.currency)
    return out
