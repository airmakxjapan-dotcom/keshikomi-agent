#!/usr/bin/env python3
"""Check Excel structure to debug vendorGroups detection."""
import openpyxl
import re

path = '/Users/mak/Desktop/調達部_２＆４CIMASデータから協力会社毎明細書種分け_260324_【作業所決裁依頼】080-70.ガラス手摺_数量表示.xlsx'
wb = openpyxl.load_workbook(path, data_only=True)
ws = wb['見積比較']

print("=== Merged cell ranges ===")
for m in ws.merged_cells.ranges:
    print(f"  {m.coord} (rows {m.min_row}-{m.max_row}, cols {m.min_col}-{m.max_col})")

print("\n=== First 8 rows, all non-empty cells ===")
for row_idx in range(1, 9):
    cells = []
    for col_idx in range(1, ws.max_column + 1):
        v = ws.cell(row=row_idx, column=col_idx).value
        if v is not None:
            from openpyxl.utils import get_column_letter
            col_letter = get_column_letter(col_idx)
            cells.append(f"  {col_letter}{row_idx}(col{col_idx-1}): {repr(v)}")
    print(f"\n--- Row {row_idx} (0-idx {row_idx-1}) ---")
    for c in cells:
        print(c)

print("\n=== HDR_KW check: which row first matches? ===")
HDR_KW = re.compile(r'名称|品名|品目|数量|単位|単価|金額|連番|摘要|規格|仕様|通番|No[^a-z]|番号')
for row_idx in range(1, 15):
    row_vals = []
    for col_idx in range(1, ws.max_column + 1):
        v = ws.cell(row=row_idx, column=col_idx).value
        if v is not None and isinstance(v, str) and v.strip():
            row_vals.append(v.strip())
    str_count = len(row_vals)
    has_kw = any(HDR_KW.search(v) for v in row_vals)
    if str_count >= 3 and has_kw:
        print(f"  Row {row_idx} (0-idx {row_idx-1}): MATCH! str_count={str_count}, has_kw={has_kw}")
        print(f"    Values: {row_vals[:20]}")
        break
    else:
        print(f"  Row {row_idx} (0-idx {row_idx-1}): str_count={str_count}, has_kw={has_kw}")

print("\n=== 連番10446 row data (cols 44-70, 0-indexed) ===")
# Find row with 10446
for row_idx in range(1, ws.max_row + 1):
    # Check column B (col 2, 0-idx 1) for renban
    v = ws.cell(row=row_idx, column=2).value
    if v is not None and str(int(v) if isinstance(v, float) else v) == '10446':
        print(f"Found 連番10446 at Excel row {row_idx} (0-idx {row_idx-1})")
        from openpyxl.utils import get_column_letter
        for col_idx in range(45, 72):  # cols 44-70 (0-indexed) = 45-72 (1-indexed)
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                print(f"  col {col_idx-1} ({get_column_letter(col_idx)}): {repr(cell.value)}")
        break
