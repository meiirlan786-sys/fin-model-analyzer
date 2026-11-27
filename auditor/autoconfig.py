"""Адаптация config.yaml под загруженную модель: если модель устроена иначе, чем образец,
временная шкала (строка лет, первая колонка, опорный лист) определяется автоматически."""
import copy
from openpyxl import load_workbook
from analysis.extract import find_timeline


def adapt(cfg, path, md=None):
    cfg = copy.deepcopy(cfg)
    t = cfg["timeline"]
    wb = md.wb if md is not None else load_workbook(path, data_only=True)
    ok = False
    if t["reference_sheet"] in wb.sheetnames:
        v = wb[t["reference_sheet"]].cell(t["years_row"], t["first_col"]).value
        ok = isinstance(v, (int, float)) and 1990 < v < 2200
    notes = []
    if not ok:
        best = None
        for ws in wb:
            tl = find_timeline(ws)
            if tl and (best is None or len(tl[2]) > len(best[1][2])):
                best = (ws.title, tl)
        if best:
            s, (r, c, ys) = best
            t.update(reference_sheet=s, years_row=r, first_col=c, dates_row=max(1, r - 1))
            notes.append(f"Шкала времени определена автоматически: лист «{s}», строка {r}, с колонки {c} ({ys[0]}–{ys[-1]})")
        else:
            notes.append("Временная шкала не найдена — проверки по годам будут N/A")
    t["skip_sheets"] = [s for s in t.get("skip_sheets", []) if s in wb.sheetnames]
    cfg["_notes"] = notes
    cfg["_layout_matches_sample"] = ok
    return cfg
