"""Offline XLSX inspection; no production workbooks or results belong in git."""
import json
import sys
from openpyxl import load_workbook


def style(cell):
    if cell is None or not cell.has_style:
        return None
    return {
        "font": str(cell.font), "fill": str(cell.fill), "border": str(cell.border),
        "alignment": str(cell.alignment), "number_format": cell.number_format,
        "protection": str(cell.protection),
    }


def compare(reference, generated):
    a = load_workbook(reference, data_only=False)
    b = load_workbook(generated, data_only=False)
    differences = []
    def add(sheet, location, category, expected, actual):
        if expected != actual:
            differences.append({"sheet": sheet, "location": location, "category": category,
                                "manual": str(expected), "generated": str(actual)})
    add("", "", "sheet_order", a.sheetnames, b.sheetnames)
    for name in sorted(set(a.sheetnames) | set(b.sheetnames)):
        if name not in a.sheetnames or name not in b.sheetnames:
            add(name, "", "sheet_presence", name in a.sheetnames, name in b.sheetnames)
            continue
        x, y = a[name], b[name]
        add(name, "", "merged_cells", sorted(map(str, x.merged_cells.ranges)), sorted(map(str, y.merged_cells.ranges)))
        add(name, "", "sheet_state", x.sheet_state, y.sheet_state)
        cols = set(x.column_dimensions) | set(y.column_dimensions)
        for col in sorted(cols):
            p, q = x.column_dimensions.get(col), y.column_dimensions.get(col)
            add(name, col, "column_dimension", None if p is None else (p.width,p.hidden,p.min,p.max), None if q is None else (q.width,q.hidden,q.min,q.max))
        rows = set(x.row_dimensions) | set(y.row_dimensions)
        for row in sorted(rows):
            p, q = x.row_dimensions.get(row), y.row_dimensions.get(row)
            add(name, str(row), "row_dimension", None if p is None else (p.height,p.hidden), None if q is None else (q.height,q.hidden))
        # Inspect the union of materialized cells, including formatted blanks and history.
        for address in sorted(set(x._cells) | set(y._cells)):
            p, q = x._cells.get(address), y._cells.get(address)
            coord = p.coordinate if p else q.coordinate
            pv, qv = p.value if p else None, q.value if q else None
            category = "formula" if (p and p.data_type == 'f') or (q and q.data_type == 'f') else "value"
            add(name, coord, category, pv, qv)
            add(name, coord, "format", style(p), style(q))
    a.close(); b.close()
    return differences


if __name__ == '__main__':
    if len(sys.argv) != 4:
        raise SystemExit('usage: golden_compare.py MANUAL.xlsx GENERATED.xlsx DIFFERENCES.json')
    differences = compare(sys.argv[1],sys.argv[2])
    with open(sys.argv[3],'w',encoding='utf-8') as out:
        json.dump(differences,out,ensure_ascii=False,indent=2)
    print(json.dumps({'differences':len(differences)},ensure_ascii=False))
