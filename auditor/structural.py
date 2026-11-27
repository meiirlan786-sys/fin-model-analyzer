"""S-01…S-16: структурные проверки."""
import re, zipfile, datetime as dt
from collections import Counter, defaultdict
from openpyxl.utils import get_column_letter as L
from .registry import check
from .core import ERRORS, REF_RE, split_cell, addr, Model


def _lst(cells, n=8):
    cells = list(cells)
    return ", ".join(cells[:n]) + (f" … (+{len(cells)-n})" if len(cells) > n else "")


@check("S-01", "Структура", "Нет ошибок Excel (#REF!, #DIV/0!, #N/A …)")
def s01(m, c):
    bad = []
    for ws in m.wv:
        for row in ws.iter_rows():
            for x in row:
                if isinstance(x.value, str) and x.value.strip() in ERRORS:
                    bad.append(f"{ws.title}!{x.coordinate}={x.value}")
    nocache = [addr(s, cc, r) for s, cc, r, t in m.formulas() if m.val(s, cc, r) is None and not m.is_array_member(s, cc, r)]
    c.note(f"Ячеек с ошибками: {len(bad)}; формул без рассчитанного значения: {len(nocache)}")
    if bad:
        c.fail("Critical", _lst(bad), "В модели есть ячейки с ошибками Excel", "Ошибка распространяется на зависимые расчёты", "Исправить исходную формулу")
    if nocache and len(nocache) == len(m.formulas()):
        c.fail("Medium", "вся модель", "Нет кэшированных значений: файл не пересчитан", "Значения недоступны без пересчёта", "Открыть и сохранить в Excel")


@check("S-02", "Структура", "Временная шкала: годы без пропусков, одинаковые на всех листах")
def s02(m, c):
    if m.cfg["timeline"]["reference_sheet"] not in m.sheets:
        return c.na(f"Опорный лист {m.cfg['timeline']['reference_sheet']} отсутствует — файл является фрагментом модели")
    ref = m.years()
    bad = []
    if any(not isinstance(y, (int, float)) for y in ref) or any(b - a != 1 for a, b in zip(ref, ref[1:])):
        c.fail("Critical", m.cfg["timeline"]["reference_sheet"], "Годы на опорном листе не образуют непрерывный ряд")
    for s in m.timeline_sheets:
        y = m.years(s)
        if y != ref:
            bad.append(s)
    c.note(f"Опорный ряд: {ref[0]}–{ref[-1]} ({len(ref)} лет); листов с временной шкалой: {len(m.timeline_sheets)}")
    if bad:
        c.fail("High", _lst(bad), "Строка лет на этих листах не совпадает с опорной (формулы YEAR(...) без рассчитанных дат или другой диапазон)",
               "Выпадающие годы ломают сверку периодов между листами", "Привязать шапку к опорному листу: =02_Gen_Assumptions!C6")


@check("S-03", "Структура", "Даты периодов: конец года 31 декабря, без дрейфа +365")
def s03(m, c):
    bad, drift = [], []
    for s in m.timeline_sheets:
        for col in range(m.first_col, m.last_col + 1):
            v = m.val(s, col, m.dates_row)
            f = m.ftext(m.raw(s, col, m.dates_row))
            if f and "365" in f:
                drift.append(addr(s, col, m.dates_row))
            if isinstance(v, dt.datetime) and not (v.month == 12 and v.day == 31):
                bad.append(f"{addr(s, col, m.dates_row)}={v:%d.%m.%Y}")
    c.note(f"Дат не на 31 декабря: {len(bad)}; формул с жёстким +365: {len(drift)}")
    if bad or drift:
        c.fail("High", _lst(bad or drift), "Даты периодов считаются как «предыдущая дата + 365», високосные годы сдвигают дату на день назад",
               "Влияет на любые расчёты по датам (XNPV, периоды дисконтирования, дни в году)",
               "Использовать =EOMONTH(пред_дата;12) или =DATE(год;12;31)")


@check("S-04", "Структура", "Финальный год модели совпадает с последним годом шкалы")
def s04(m, c):
    cv = m.cfg["cover"]
    if cv["sheet"] not in m.sheets or m.cfg["timeline"]["reference_sheet"] not in m.sheets:
        return c.na("Нет обложки или опорного листа — файл является фрагментом модели")
    fy = m.val(cv["sheet"], *split_cell(cv["final_year_cell"]))
    last = m.years()[-1]
    c.note(f"Final model year = {fy}; последний год шкалы = {last}")
    if fy != last:
        c.fail("High", f"{cv['sheet']}!{cv['final_year_cell']}", f"Заявлен {fy}, шкала заканчивается {last}")


@check("S-05", "Структура", "Выбор сценария: значение из списка, номер корректен")
def s05(m, c):
    cv = m.cfg["cover"]; sh = cv["sheet"]
    if sh not in m.sheets:
        return c.na(f"Лист {sh} отсутствует — файл является фрагментом модели")
    sel = m.val(sh, *split_cell(cv["scenario_cell"])); num = m.val(sh, *split_cell(cv["scenario_number_cell"]))
    ls, rng = cv["scenario_list"]
    (c1, r1), (c2, r2) = [split_cell(x) for x in rng.split(":")]
    opts = [m.val(ls, c1, r) for r in range(r1, r2 + 1)]
    c.note(f"Сценарий '{sel}' (№{num}); допустимые: {opts}")
    if sel not in opts:
        c.fail("Critical", f"{sh}!{cv['scenario_cell']}", f"'{sel}' нет в списке {opts}")
    elif num != opts.index(sel) + 1:
        c.fail("Critical", f"{sh}!{cv['scenario_number_cell']}", "Номер сценария не соответствует названию")
    ws = m.wf[sh]
    if not ws.data_validations.dataValidation:
        c.r.evidence += "; выпадающий список (Data Validation) на выборе сценария не обнаружен"


def _is_input_style(cell):
    f = cell.fill
    if f is None or f.fill_type != "solid":
        return False
    fc = f.fgColor
    if fc.type == "rgb" and isinstance(fc.rgb, str) and fc.rgb.upper() in ("FFFFFF00", "FFFFFFCC", "FFFFF2CC", "FFFFEB9C"):
        return True
    return fc.type == "theme" and fc.theme == 5 and (fc.tint or 0) > 0.5


def _fontkind(cell):
    fc = cell.font.color if cell.font else None
    if fc is None:
        return "black"
    if fc.type == "rgb":
        return {"FF000000": "black", "FF0000FF": "blue", "FF008000": "green", "FFFF0000": "red", "FF808080": "grey"}.get(str(fc.rgb).upper(), "other")
    if fc.type == "theme":
        return {1: "black", 0: "black", 9: "green", 5: "blue"}.get(fc.theme, "other")
    return "other"


@check("S-06", "Структура", "Вводные ячейки (заливка ввода) не содержат формул; формулы не оформлены как ввод")
def s06(m, c):
    bad = []
    for sh, col, r, t in m.formulas():
        if _is_input_style(m.wf[sh].cell(r, col)) and not m.is_array_member(sh, col, r):
            bad.append(addr(sh, col, r))
    c.note(f"Формул в ячейках стиля «ввод»: {len(bad)}")
    if bad:
        c.fail("Medium", _lst(bad), "Формулы оформлены как вводные ячейки", "Пользователь может перезаписать формулу, считая её вводом", "Снять заливку ввода или заменить формулу значением")


@check("S-07", "Структура", "Нет хардкода в расчётных строках и в формулах")
def s07(m, c):
    allowed = set(m.cfg["allowed_literals"])
    mixed, lit = [], defaultdict(list)
    for s in m.timeline_sheets:
        ws = m.wf[s]
        for r in range(m.years_row + 1, ws.max_row + 1):
            kinds = Counter()
            consts = []
            for col in range(m.first_col, m.last_col + 1):
                v = ws.cell(r, col).value
                if v is None or m.is_array_member(s, col, r):
                    continue
                if m.ftext(v):
                    kinds["f"] += 1
                elif isinstance(v, (int, float)) and not _is_input_style(ws.cell(r, col)):
                    kinds["c"] += 1; consts.append(addr(s, col, r))
            if kinds["f"] and kinds["c"]:
                mixed.append((s, r, consts))
    SAFE_FUNCS = {"VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "ROUND", "ROUNDUP", "ROUNDDOWN", "CHOOSE", "EOMONTH", "DATE", "ROW", "COLUMN", "IFERROR", "OFFSET", "LARGE", "SMALL"}
    lit = defaultdict(list)
    for sh, col, r, t in m.formulas():
        _, _, lits, _ = m.parse_refs(sh, t)
        for x, fn in lits:
            try:
                if float(x) not in allowed and fn not in SAFE_FUNCS:
                    lit[x].append(addr(sh, col, r))
            except ValueError:
                pass
    nlit = sum(len(v) for v in lit.values())
    c.note(f"Строк со смесью формул и констант: {len(mixed)}; формул с «зашитыми» числами: {nlit} (уникальных значений: {len(lit)})")
    if mixed:
        w = [x for _, _, cs in mixed for x in cs]
        c.fail("High", _lst(w), "В расчётных строках среди формул стоят голые числа", "Значение не реагирует на изменение вводных", "Заменить формулой, как в соседних периодах")
    for x, cells in lit.items():
        is365 = float(x) == 365
        c.fail("High" if is365 else "Medium", _lst(cells, 4), f"Число {x} зашито в {len(cells)} формул(ах)" + (" (дни в году — есть именованная вводная Days_per_year)" if is365 else ""),
               "Допущение не видно в блоке вводных и не меняется в сценариях", "Вынести в подписанную вводную ячейку с источником")


def _norm(t, col, row):
    """Приводит формулу к относительной (R1C1-подобной) форме для сравнения между колонками."""
    from openpyxl.formula import Tokenizer
    out = []
    try:
        toks = Tokenizer(t).items
    except Exception:
        return t
    pat = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
    from openpyxl.utils import column_index_from_string as CI
    for k in toks:
        v = k.value
        if k.type == "OPERAND" and k.subtype == "RANGE" and REF_RE.match(v):
            pre, _, body = v.rpartition("!")
            def rep(mm):
                ca, cl, ra, rw = mm.groups()
                cc = f"C{CI(cl)}" if ca else f"C[{CI(cl)-col}]"
                rr = f"R{rw}" if ra else f"R[{int(rw)-row}]"
                return rr + cc
            v = (pre + "!" if pre else "") + pat.sub(rep, body)
        out.append(v)
    return "".join(out)


@check("S-08", "Структура", "Одинаковые формулы по всей строке временной шкалы")
def s08(m, c):
    first_only, other = [], []
    nrows = 0
    for s in m.timeline_sheets:
        ws = m.wf[s]
        for r in range(m.years_row + 1, ws.max_row + 1):
            pats = {}
            for col in range(m.first_col, m.last_col + 1):
                v = ws.cell(r, col).value
                if isinstance(v, __import__("openpyxl").worksheet.formula.ArrayFormula) or m.is_array_member(s, col, r):
                    continue
                t = m.ftext(v)
                if t:
                    pats[col] = _norm(t, col, r)
            if len(pats) < 3:
                continue
            nrows += 1
            top, n = Counter(pats.values()).most_common(1)[0]
            for col, p in pats.items():
                if p != top:
                    (first_only if col == m.first_col else other).append(addr(s, col, r))
    c.note(f"Проверено строк: {nrows}; отклонений только в первом периоде: {len(first_only)}; в других периодах: {len(other)}")
    if other:
        c.fail("High", _lst(other), "Формула в периоде отличается от формул соседей в строке", "Тихая ошибка: один год считается иначе", "Протянуть формулу из соседней ячейки")
    if first_only:
        c.fail("Low", _lst(first_only), "Первый период отличается от остальных (возможно, открывающий баланс) — подтвердить обоснованность")


@check("S-09", "Структура", "Формулы не ссылаются на пустые ячейки")
def s09(m, c):
    bad = []
    for sh, col, r, t in m.formulas():
        refs, _, _, _ = m.parse_refs(sh, t)
        for ref in refs:
            if ref.sheet not in m.wf.sheetnames:
                continue
            cells = ref.cells()
            if not cells:
                continue
            empty = [x for x in cells if m.raw(*x) is None and not m.is_array_member(*x)]
            if (not ref.is_range and empty) or (ref.is_range and len(empty) == len(cells)):
                bad.append(f"{addr(sh, col, r)}→{ref.raw}")
    c.note(f"Ссылок на пустые ячейки: {len(bad)}")
    if bad:
        c.fail("Medium", _lst(bad), "Формула ссылается на пустую ячейку (трактуется как 0)", "Возможен незаметный нулевой вклад", "Проверить адрес ссылки или заполнить источник")


@check("S-10", "Структура", "Нет внешних связей с другими файлами")
def s10(m, c):
    z = zipfile.ZipFile(m.path)
    ext = [n for n in z.namelist() if "externalLinks/" in n and n.endswith(".xml")]
    f = [addr(s, cc, r) for s, cc, r, t in m.formulas() if re.search(r"\[\d+\]", t)]
    c.note(f"Внешних книг: {len(ext)}; формул со ссылкой на другой файл: {len(f)}")
    if ext or f:
        c.fail("High", _lst(f) or "externalLinks", "Модель берёт данные из другого файла", "При переносе/пересылке файла значения устареют или станут #REF!",
               "Вставить значения или перенести лист в основную модель")


@check("S-11", "Структура", "Нет скрытых листов, строк и колонок")
def s11(m, c):
    hid = []
    for ws in m.wf:
        if ws.sheet_state != "visible":
            hid.append(f"лист {ws.title} ({ws.sheet_state})")
        for r, d in ws.row_dimensions.items():
            if d.hidden:
                hid.append(f"{ws.title}: строка {r}")
        for k, d in ws.column_dimensions.items():
            if d.hidden:
                hid.append(f"{ws.title}: колонка {k}")
    c.note(f"Скрытых объектов: {len(hid)}")
    if hid:
        c.fail("Medium", _lst(hid), "В модели есть скрытые объекты")


@check("S-12", "Структура", "Объединённые ячейки не участвуют в расчётах")
def s12(m, c):
    bad = []
    for ws in m.wf:
        mr = list(ws.merged_cells.ranges)
        if not mr:
            continue
        for sh, col, r, t in m.formulas():
            if sh == ws.title and any(x.min_col <= col <= x.max_col and x.min_row <= r <= x.max_row for x in mr):
                bad.append(addr(sh, col, r))
        for sh, col, r, t in m.formulas():
            for ref in m.parse_refs(sh, t)[0]:
                if ref.sheet == ws.title and any(not (ref.c2 < x.min_col or ref.c1 > x.max_col or ref.r2 < x.min_row or ref.r1 > x.max_row) for x in mr):
                    bad.append(f"{addr(sh, col, r)}→{ref.raw}")
    c.note(f"Расчётных обращений к объединённым ячейкам: {len(bad)}")
    if bad:
        c.fail("Low", _lst(bad), "Формулы связаны с объединёнными ячейками", fix="Заменить объединение на «по центру выделения»")


@check("S-13", "Структура", "Именованные диапазоны: корректны, покрывают шкалу, используются")
def s13(m, c):
    names = m.wf.defined_names
    invalid, wrong, unused = [], [], []
    used = set()
    for sh, col, r, t in m.formulas():
        used.update(m.parse_refs(sh, t)[1])
    for n, dn in names.items():
        txt = dn.attr_text or ""
        if "#REF" in txt:
            invalid.append(n); continue
        for part in txt.split(","):
            mm = REF_RE.match(part.strip())
            if mm and mm.group(4) and (mm.group(1) or mm.group(2)) in m.timeline_sheets:
                (c1, r1), (c2, r2) = split_cell(mm.group(3)), split_cell(mm.group(4))
                if r1 == r2 and (c1 != m.first_col or c2 != m.last_col):
                    wrong.append(f"{n}={part.strip()}")
        if n not in used and not any(n in (o.attr_text or "") for k, o in names.items() if k != n):
            unused.append(n)
    c.note(f"Имён всего: {len(names)}; с #REF!: {len(invalid)}; не по шкале: {len(wrong)}; неиспользуемых: {len(unused)}")
    if invalid:
        c.fail("Critical", _lst(invalid), "Имя указывает на #REF!")
    if wrong:
        c.fail("High", _lst(wrong), "Диапазон имени не совпадает с временной шкалой", "SUM/SUMPRODUCT по имени пропустит или захватит лишние периоды")
    if unused:
        c.fail("Low", _lst(unused, 12), "Именованные диапазоны нигде не используются", fix="Удалить или использовать в формулах")


@check("S-14", "Структура", "Диапазоны формул не выходят за шкалу и не обрезаны")
def s14(m, c):
    over, short = [], []
    for sh, col, r, t in m.formulas():
        if sh not in m.timeline_sheets:
            continue
        for ref in m.parse_refs(sh, t)[0]:
            if ref.sheet in m.timeline_sheets and ref.is_range and ref.r1 == ref.r2 and ref.r1 > m.years_row:
                if ref.c2 > m.last_col:
                    over.append(f"{addr(sh, col, r)}→{ref.raw}")
                elif ref.c1 == m.first_col and ref.c2 == m.last_col - 1:
                    short.append(f"{addr(sh, col, r)}→{ref.raw}")
    c.note(f"Диапазонов за границей шкалы: {len(over)}; обрезанных на 1 период: {len(short)}")
    if over:
        c.fail("Medium", _lst(over), f"Диапазон уходит правее последнего года ({L(m.last_col)}); из-за относительных ссылок он «съезжает» вправо",
               "Сейчас безвредно, но при вставке колонок/годов может захватить чужие данные", "Зафиксировать диапазон абсолютными ссылками ($C:$V)")
    if short:
        c.fail("High", _lst(short), "Диапазон обрезан на один период", "Итог пропускает последний год")


@check("S-15", "Структура", "Цветовая легенда соблюдена")
def s15(m, c):
    leg = Counter(); ex = defaultdict(list)
    for sh in m.sheets:
        if sh in ("00_Cover", "01_Lists"):
            continue
        ws = m.wf[sh]
        for row in ws.iter_rows(min_row=7, min_col=3):
            for x in row:
                v = x.value
                if v is None or m.is_array_member(sh, x.column, x.row) or not isinstance(v, (int, float, str, type(m.raw(sh, 3, 1)) )) and not m.ftext(v):
                    continue
                f = m.ftext(v); k = _fontkind(x)
                if f:
                    cross = any(rf.sheet != sh for rf in m.parse_refs(sh, f)[0])
                    exp = "red" if re.search(r"\[\d+\]", f) else "green" if cross else "black"
                    kind = "формула (чужой лист)" if exp == "green" else "формула (тот же лист)" if exp == "black" else "внешняя ссылка"
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    exp, kind = "blue", "ввод"
                    if not _is_input_style(x) and k in ("green", "black"):
                        exp, kind = "input-style", "константа вне блока ввода"
                else:
                    continue
                if exp == "input-style":
                    leg[kind] += 1; ex[kind].append(addr(sh, x.column, x.row)); continue
                ok = (k == exp) or (exp == "blue" and _is_input_style(x) and k in ("black", "blue"))
                if exp == "blue" and k != "blue":
                    leg["ввод без синего шрифта"] += 1; ex["ввод без синего шрифта"].append(addr(sh, x.column, x.row))
                elif not ok:
                    leg[f"{kind}: шрифт {k}"] += 1; ex[f"{kind}: шрифт {k}"].append(addr(sh, x.column, x.row))
    c.note("; ".join(f"{k}: {v}" for k, v in leg.items()) or "Нарушений легенды нет")
    for k, n in leg.items():
        sev = "Medium" if "константа вне" in k else "Low"
        c.fail(sev, _lst(ex[k], 5), f"Цветовая легенда: {k} ({n} яч.)", "Пользователь не отличит ввод от расчёта", "Привести шрифт/заливку к легенде на 00_Cover")


@check("S-16", "Структура", "Нет циклических ссылок")
def s16(m, c):
    cyc = m.find_cycle()
    it = m.wf.calculation.iterate
    c.note(f"Итеративный расчёт включён: {bool(it)}; цикл: {'найден' if cyc else 'нет'}")
    if cyc:
        c.fail("Critical", _lst([addr(*x) for x in cyc]), "Найдена циклическая ссылка", "Результат зависит от числа итераций", "Разорвать цикл (проценты считать от входящего/среднего остатка)")
    elif it:
        c.fail("Medium", "workbook", "Включён итеративный расчёт, хотя циклов нет — может маскировать будущие циклы")
