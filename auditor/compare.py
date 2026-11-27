"""C-04: сравнение двух версий модели — что изменилось в формулах и вводных."""
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula


def _v(x):
    return x.text if isinstance(x, ArrayFormula) else x


def diff(old_path, new_path, limit=200):
    a, b = load_workbook(old_path), load_workbook(new_path)
    rows = []
    for sh in sorted(set(a.sheetnames) | set(b.sheetnames)):
        if sh not in a.sheetnames: rows.append((sh, "", "лист добавлен", "", "")); continue
        if sh not in b.sheetnames: rows.append((sh, "", "лист удалён", "", "")); continue
        wa, wb = a[sh], b[sh]
        for r in range(1, max(wa.max_row, wb.max_row) + 1):
            for c in range(1, max(wa.max_column, wb.max_column) + 1):
                x, y = _v(wa.cell(r, c).value), _v(wb.cell(r, c).value)
                if x != y:
                    kind = "формула" if (isinstance(y, str) and y.startswith("=")) or (isinstance(x, str) and str(x).startswith("=")) else "значение"
                    rows.append((sh, wb.cell(r, c).coordinate, kind, str(x)[:60], str(y)[:60]))
    return rows[:limit], len(rows)
