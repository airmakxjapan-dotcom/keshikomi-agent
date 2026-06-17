#!/usr/bin/env python3
"""Check row 5 (vendor name row) and specific renban data."""
import openpyxl
from openpyxl.utils import get_column_letter

path = '/Users/mak/Desktop/調達部_２＆４CIMASデータから協力会社毎明細書種分け_260324_【作業所決裁依頼】080-70.ガラス手摺_数量表示.xlsx'
wb = openpyxl.load_workbook(path, data_only=True)
ws = wb['見積比較']

print("=== Row 5 (1-indexed) = vendor name row ===")
for col_idx in range(1, ws.max_column + 1):
    v = ws.cell(row=5, column=col_idx).value
    if v is not None and str(v).strip():
        print(f"  col {col_idx-1} ({get_column_letter(col_idx)}): {repr(v)}")

print("\n=== Row 6 (1-indexed) = main header row ===")
for col_idx in range(1, 25):  # just first 24 cols
    v = ws.cell(row=6, column=col_idx).value
    if v is not None:
        print(f"  col {col_idx-1} ({get_column_letter(col_idx)}): {repr(v)}")

print("\n=== Rows around 連番10444/10445/10446 ===")
for row_idx in range(240, 270):
    renban = ws.cell(row=row_idx, column=2).value  # col B = renban
    if renban is not None:
        renban_str = str(int(renban)) if isinstance(renban, (int, float)) else str(renban)
        if renban_str in ['10444', '10445', '10446']:
            print(f"\nRow {row_idx} (0-idx {row_idx-1}): 連番={renban_str}")
            # Show all relevant columns
            for col_idx in range(1, 12):  # first few metadata cols
                v = ws.cell(row=row_idx, column=col_idx).value
                if v is not None:
                    print(f"  col {col_idx-1} ({get_column_letter(col_idx)}): {repr(v)}")
            # Vendor qty columns
            for col_idx in [47, 48, 49, 65, 66, 67, 83, 84, 85]:  # AU, AV, AW (トロイム), BM, BN, BO (三興), CE, CF, CG (鈴屋)
                v = ws.cell(row=row_idx, column=col_idx).value
                col_letter = get_column_letter(col_idx)
                print(f"  col {col_idx-1} ({col_letter}): {repr(v)}")
