import openpyxl
import os

hpg_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
out_path = os.path.join(hpg_dir, "Output", "Mapping_CoA_HPG.xlsx")
sz = os.path.getsize(out_path)
print(f"File size: {sz:,} bytes ({sz / (1024*1024):.2f} MB)")

wb = openpyxl.load_workbook(out_path, data_only=True)
print("Sheet names:", wb.sheetnames)

for sheet in wb.sheetnames:
    ws = wb[sheet]
    print(f"\n=== Sheet: {sheet} ===")
    print(f"  Max row: {ws.max_row:,}, Max column: {ws.max_column}")
    rows_preview = list(ws.iter_rows(values_only=True))
    for r_idx in range(min(5, len(rows_preview))):
        print(f"  Row {r_idx+1}: {[str(x)[:30] for x in rows_preview[r_idx] if x is not None][:6]}")

# Detailed check on Tong_Hop_Mapping
ws_m = wb['Tong_Hop_Mapping']
parents_cnt = 0
leaves_cnt = 0
unmapped_leaves = 0
units = set()

for r in list(ws_m.iter_rows(values_only=True))[4:]:
    stt, unit, unit_name, sub_code, sub_name, is_p, g_code, g_name, loai, tt, ben_du, ky_han, note = r[:13]
    units.add(unit)
    if is_p == '✔':
        parents_cnt += 1
        if g_code:
            print("ERROR: Parent has group code:", r)
    else:
        leaves_cnt += 1
        if not g_code or len(str(g_code)) != 8:
            unmapped_leaves += 1

print("\n--- Tong_Hop_Mapping Verification ---")
print(f"Distinct Units: {len(units)} (List: {sorted(list(units))})")
print(f"Parent Accounts: {parents_cnt:,}")
print(f"Leaf Accounts: {leaves_cnt:,}")
print(f"Unmapped Leaf Accounts: {unmapped_leaves}")
print(f"Is B00 present? {'YES - ERROR' if 'B00' in units else 'NO - EXCLUDED CLEANLY'}")

# Detailed check on Thong_Ke_TK_Thieu
ws_thieu = wb['Thong_Ke_TK_Thieu']
miss_types = set()
for r in list(ws_thieu.iter_rows(values_only=True))[4:]:
    miss_types.add(r[5])
print("\n--- Thong_Ke_TK_Thieu Verification ---")
print(f"Missing Account Types present: {miss_types}")

