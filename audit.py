#!/usr/bin/env python3
"""Командная строка: аудит + полный анализ финансовой модели без веб-интерфейса.

Примеры:
  python audit.py model.xlsx                       # аудит + оценка + риски + решение → audit_output/
  python audit.py model.xlsx --wacc 0.14 --cit 0.2 # свои параметры оценки
  python audit.py model.xlsx --scenarios           # + сценарные тесты самой модели через LibreOffice
  python audit.py new.xlsx --compare old.xlsx      # + сравнение версий (C-04)
"""
import argparse, os, sys
from collections import Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pipeline
from analysis import report as REP
from auditor import compare, report as AR


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("model"); ap.add_argument("--out", default="audit_output")
    ap.add_argument("--scenarios", action="store_true"); ap.add_argument("--compare")
    ap.add_argument("--wacc", type=float); ap.add_argument("--cit", type=float, default=0.20); ap.add_argument("--mc", type=int, default=10000)
    a = ap.parse_args(argv)
    os.makedirs(a.out, exist_ok=True)
    o = pipeline.analyze(a.model, settings=dict(wacc=a.wacc, cit_rate=a.cit, mc_n=a.mc, run_recalc=a.scenarios))
    base = os.path.splitext(os.path.basename(a.model))[0]
    xl = os.path.join(a.out, f"analysis_{base}.xlsx"); js = os.path.join(a.out, f"analysis_{base}.json")
    REP.write(xl, o); open(js, "w", encoding="utf-8").write(REP.to_json(o))
    if a.compare:
        rows, total = compare.diff(a.compare, a.model)
        print(f"Сравнение версий: {total} изменений (первые: {rows[:3]})")
    au = o["audit"]; res = au["results"]
    cnt = Counter(r.status for r in res); sev = Counter(f.severity for r in res for f in r.findings)
    print(f"Аудит: {au['status']} | PASS {cnt['PASS']} · FAIL {cnt['FAIL']} · N/A {cnt['N/A']} | " + " · ".join(f"{k} {sev[k]}" for k in ("Critical", "High", "Medium", "Low")))
    for f in AR.top_fixes([f for r in res for f in r.findings]):
        print(f"  [{f.severity}] {f.check}: {f.issue[:110]}")
    m = o.get("metrics")
    if m:
        print(f"Оценка ({o['fcf_source']}): NPV {m['NPV']:,.2f} {o['currency']} · IRR {m['IRR'] if m['IRR'] is None else format(m['IRR'], '.1%')} · "
              f"PI {m['PI']:.2f} · дисконт. окупаемость {m['DPayback']}")
    if o.get("mc"):
        print(f"Монте-Карло: P(NPV<0) {o['mc']['prob_loss']:.0%}, P5 {o['mc']['p5']:,.1f}, P95 {o['mc']['p95']:,.1f}")
    print(f"РЕШЕНИЕ: {o['decision']['verdict']}")
    print(f"Отчёт: {xl}")
    return au["status"]


if __name__ == "__main__":
    main()
