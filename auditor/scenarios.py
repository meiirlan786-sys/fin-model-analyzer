"""C-00…C-03: изменение вводных, пересчёт движком LibreOffice и проверка реакции модели."""
import json, os, shutil, subprocess, sys, tempfile
from openpyxl import load_workbook
from .registry import check
from .core import Model, split_cell

RECALC = os.environ.get("RECALC_SCRIPT", "/mnt/skills/public/xlsx/scripts/recalc.py")


def _count_errors(path):
    from .core import ERRORS
    wb = load_workbook(path, data_only=True)
    return sum(1 for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.strip() in ERRORS)


def _soffice():
    for p in (shutil.which("soffice"), r"C:\Program Files\LibreOffice\program\soffice.exe", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if p and os.path.exists(p):
            return p
    return None


def engine():
    """Чем можно пересчитать модель: 'libreoffice', 'excel' (Windows + MS Excel) или None."""
    if os.path.exists(RECALC) or _soffice():
        return "libreoffice"
    if sys.platform == "win32" and shutil.which("powershell"):
        r = subprocess.run(["powershell", "-NoProfile", "-Command", "[type]::GetTypeFromProgID('Excel.Application') -ne $null"],
                           capture_output=True, text=True)
        if "True" in r.stdout:
            return "excel"
    return None


def recalc(path, timeout=180):
    """Пересчёт файла в LibreOffice или (на Windows) в установленном MS Excel. Возвращает dict с числом ошибок."""
    if os.path.exists(RECALC):
        r = subprocess.run([sys.executable, RECALC, path, str(timeout)], capture_output=True, text=True, cwd=os.path.dirname(RECALC))
        return json.loads(r.stdout)
    so = _soffice()
    if so:
        out = os.path.join(os.path.dirname(path), "out")
        subprocess.run([so, "--headless", "--convert-to", "xlsx", "--outdir", out, path], check=True, capture_output=True, timeout=timeout)
        shutil.move(os.path.join(out, os.path.basename(path)), path)
    elif engine() == "excel":
        ap = os.path.abspath(path).replace("'", "''")
        ps = ("$x=New-Object -ComObject Excel.Application;$x.Visible=$false;$x.DisplayAlerts=$false;"
              f"try{{$w=$x.Workbooks.Open('{ap}');$x.CalculateFull();$w.Save();$w.Close($false)}}finally{{$x.Quit()}}")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True, capture_output=True, timeout=timeout)
    else:
        raise RuntimeError("Для пересчёта нужен LibreOffice (soffice) или MS Excel на Windows")
    return {"status": "success", "total_errors": _count_errors(path)}


def metrics(m: Model):
    out = {}
    n = m.scalar("res_npv", m.cfg["results_sheet"])
    out["NPV"] = float(n) if isinstance(n, (int, float)) else None
    for k, nm in (("Выручка Σ", "Oil_revenue"), ("CAPEX Σ", "Total_CAPEX"), ("Добыча Σ", "Gross_oil_production")):
        s = m.name_series(nm)
        out[k] = sum(x for x in s if isinstance(x, (int, float))) if s else None
    s = m.name_series("Gross_oil_production")
    ys = m.years()
    out["Первая нефть"] = next((y for y, v in zip(ys, s) if isinstance(v, (int, float)) and v > 0), None) if s else None
    e = m.name_series("_2P_recoverable_reserves_end")
    out["Мин. остаток запасов"] = min(x for x in e if isinstance(x, (int, float))) if e else None
    return out


def variant(m: Model, label, cell_edits=(), row_edits=()):
    """cell_edits: [(sheet, 'B19', value)], row_edits: [(sheet, row, fn(old)->new)]"""
    cache = m.__dict__.setdefault("_variants", {})
    if label in cache:
        return cache[label]
    tmp = tempfile.mkdtemp(); p = os.path.join(tmp, "v.xlsx")
    wb = load_workbook(m.path)
    for sh, a, v in cell_edits:
        wb[sh][a].value = v
    for sh, r, fn in row_edits:
        for c in range(m.first_col, m.last_col + 1):
            cell = wb[sh].cell(r, c)
            if isinstance(cell.value, (int, float)):
                cell.value = fn(cell.value)
    wb.save(p)
    info = recalc(p)
    mm = Model(p, m.cfg)
    res = {"label": label, "errors": info.get("total_errors", 0), **metrics(mm)}
    shutil.rmtree(tmp, ignore_errors=True)
    cache[label] = res
    return res


def _row(m, key):
    pat = m.cfg["stress"][key]
    hit = m.find_row(pat)
    return hit


def _need(m, c):
    if not getattr(m, "run_scenarios", False):
        c.na("Сценарные тесты не запускались (флаг --scenarios)")
        return False
    return True


def _fmt(x):
    return "—" if x is None else f"{x:,.2f}"


@check("C-00", "Изменения", "Контроль движка: пересчёт LibreOffice воспроизводит значения Excel")
def c00(m, c):
    if not _need(m, c): return
    base = variant(m, "Контроль (без изменений)")
    orig = metrics(m)
    diffs = [k for k in ("Выручка Σ", "CAPEX Σ", "Добыча Σ", "NPV") if orig[k] is not None and base[k] is not None and abs(orig[k] - base[k]) > m.cfg["tolerance"]]
    c.note(f"Ошибок после пересчёта: {base['errors']}; расхождения с кэшем Excel: {diffs or 'нет'}")
    if base["errors"] or diffs:
        c.fail("High", "workbook", "Пересчёт не воспроизводит значения Excel (формулы, не поддерживаемые LibreOffice, или устаревший кэш)")


@check("C-01", "Изменения", "Переключение сценариев: метрики двигаются в ожидаемом направлении, без ошибок")
def c01(m, c):
    if not _need(m, c): return
    cv = m.cfg["cover"]; rows = {}
    for sc in ("Downside", "Base", "Upside"):
        rows[sc] = variant(m, f"Сценарий {sc}", cell_edits=[(cv["sheet"], cv["scenario_cell"], sc)])
    m.extra = getattr(m, "extra", {}); m.extra["scenarios"] = list(rows.values())
    d, b, u = rows["Downside"], rows["Base"], rows["Upside"]
    problems = []
    for k, sign in (("Выручка Σ", 1), ("Добыча Σ", 1), ("CAPEX Σ", -1), ("NPV", 1)):
        if None in (d[k], b[k], u[k]): continue
        if not (sign * d[k] <= sign * b[k] + 1e-9 <= sign * u[k] + 2e-9):
            problems.append(f"{k}: D={_fmt(d[k])} B={_fmt(b[k])} U={_fmt(u[k])}")
    errs = sum(r["errors"] for r in rows.values())
    c.note("; ".join(f"{k}: D={_fmt(d[k])} / B={_fmt(b[k])} / U={_fmt(u[k])}" for k in ("Выручка Σ", "CAPEX Σ", "Добыча Σ", "NPV")) + f"; ошибок: {errs}")
    for p in problems:
        c.fail("High", "сценарии", "Нарушен порядок Downside ≤ Base ≤ Upside: " + p)
    if errs:
        c.fail("Critical", "сценарии", f"После переключения сценария появилось {errs} ошибок Excel")


@check("C-02", "Изменения", "Экстремальные входные: цена нефти = 0, CAPEX ×2, задержка +3 года")
def c02(m, c):
    if not _need(m, c): return
    ref = m.cfg["timeline"]["reference_sheet"]; cv = m.cfg["cover"]; sc = (cv["sheet"], cv["scenario_cell"], "Base")
    brent, delay, capex = _row(m, "brent_row_label"), _row(m, "delay_row_label"), _row(m, "capex_mult_label")
    if not (brent and delay and capex):
        return c.na("Не найдены строки рычагов (Brent / задержка / CAPEX) по подписям из config.yaml")
    base = variant(m, "Сценарий Base", cell_edits=[sc])
    p0 = variant(m, "Цена нефти = 0", cell_edits=[sc], row_edits=[(brent[0], brent[1], lambda v: 0)])
    cx = variant(m, "CAPEX ×2", cell_edits=[sc], row_edits=[(capex[0], capex[1], lambda v: v * 2)])
    dl = variant(m, "Задержка +3 года", cell_edits=[sc], row_edits=[(delay[0], delay[1], lambda v: v + 3)])
    m.extra = getattr(m, "extra", {}); m.extra["stress"] = [base, p0, cx, dl]
    errs = sum(r["errors"] for r in (p0, cx, dl))
    c.note(f"Цена=0: выручка {_fmt(p0['Выручка Σ'])}; CAPEX×2: CAPEX {_fmt(base['CAPEX Σ'])}→{_fmt(cx['CAPEX Σ'])}; задержка +3: первая нефть {base['Первая нефть']}→{dl['Первая нефть']}; ошибок: {errs}")
    if errs:
        c.fail("Critical", "стресс", f"Модель выдаёт {errs} ошибок Excel при экстремальных вводных")
    if p0["Выручка Σ"] is not None and abs(p0["Выручка Σ"]) > m.cfg["tolerance"]:
        c.fail("High", "05_Project_Revenue_Opex", f"При цене нефти 0 выручка не нулевая ({p0['Выручка Σ']:.2f})")
    if base["CAPEX Σ"] and cx["CAPEX Σ"] < base["CAPEX Σ"] * 1.5:
        c.fail("High", "07_Project_Capex_DDA", "При удвоении множителя CAPEX затраты выросли менее чем в 1,5 раза — часть CAPEX не зависит от множителя")
    if dl["Первая нефть"] and base["Первая нефть"] and dl["Первая нефть"] != base["Первая нефть"] + 3:
        c.fail("High", "03_Project_Development", f"Задержка +3 года сдвинула первую нефть на {dl['Первая нефть'] - base['Первая нефть']} г., ожидалось 3")
    for r in (p0, cx, dl):
        if r["Мин. остаток запасов"] is not None and r["Мин. остаток запасов"] < -m.cfg["tolerance"]:
            c.fail("High", "04_Project_Production", f"Отрицательный остаток запасов в тесте «{r['label']}»")


@check("C-03", "Изменения", "Чувствительность: Brent и WACC ±10/20% меняют результат в ожидаемую сторону")
def c03(m, c):
    if not _need(m, c): return
    cv = m.cfg["cover"]; sc = (cv["sheet"], cv["scenario_cell"], "Base")
    brent, wacc = _row(m, "brent_row_label"), _row(m, "wacc_row_label")
    if not (brent and wacc):
        return c.na("Не найдены строки Brent/WACC для чувствительности")
    steps = m.cfg["stress"]["sens_steps"]; rows = []
    for s in steps:
        rows.append(("Brent", s, variant(m, f"Brent {s:+.0%}", cell_edits=[sc], row_edits=[(brent[0], brent[1], lambda v, s=s: v * (1 + s))])))
    for s in (steps[0], steps[-1]):
        rows.append(("WACC", s, variant(m, f"WACC {s:+.0%}", cell_edits=[sc], row_edits=[(wacc[0], wacc[1], lambda v, s=s: v * (1 + s))])))
    base = variant(m, "Сценарий Base", cell_edits=[sc])
    m.extra = getattr(m, "extra", {}); m.extra["sens"] = [{"lever": k, "step": s, **r} for k, s, r in rows]
    key = "NPV" if base["NPV"] is not None else "Выручка Σ"
    br = [r[key] for k, s, r in rows if k == "Brent"]
    c.note(f"Метрика чувствительности: {key}; Brent −20%…+20%: " + " / ".join(_fmt(x) for x in br))
    if None not in br and br != sorted(br):
        c.fail("High", "02_Gen_Assumptions", "Результат не растёт монотонно с ценой нефти")
    wv = [r[key] for k, s, r in rows if k == "WACC"]
    if base["NPV"] is None:
        c.fail("High", "02_Gen_Assumptions: Project discount rate / WACC", "NPV не рассчитан, поэтому чувствительность к WACC измерить нельзя",
               "Ключевая метрика инвестиционного решения отсутствует", "Заполнить 15_WACC, 16_DCF, 16_Result")
    elif None not in wv and wv[0] <= wv[1]:
        c.fail("High", "16_DCF", "NPV не падает при росте WACC")
