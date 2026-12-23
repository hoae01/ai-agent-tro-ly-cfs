# -*- coding: utf-8 -*-
"""
update_group_coa_hpg_full.py
Bổ sung các tài khoản chuẩn mực và đặc thù còn thiếu vào GroupCoA_HPG.xlsx:
- Nhóm 154: 15410010 (chung) và các tài khoản 154 đặc thù theo khối ngành (Điện lạnh D10, Điện máy D2A, Container GAA, Cảng biển G3F/G8B, Vận tải G6A, Cơ khí G3K/O30, Khoáng sản G5A/G5C, Ván sàn O6A, Khách sạn G3G)
- Nhóm 156: 15610011 (kho/CN), 15610012 (hàng gửi kho), sửa 15620010 thành "Chi phí thu mua hàng hóa", bổ sung 15670010 "Hàng hóa bất động sản"
- Nhóm 161, 461, 466, 441: Chi sự nghiệp và nguồn kinh phí sự nghiệp, nguồn vốn ĐTXDCB
- Nhóm 911: Xác định kết quả kinh doanh (9111, 9112, 9113, 9118)
- Nhóm 999: Tài khoản kỹ thuật kết chuyển và thống kê ngoài bảng
"""

import os
import shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE_DIR = r"c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS"
HPG_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
FILE_MAIN = os.path.join(HPG_DIR, "Output", "GroupCoA_HPG.xlsx")
FILE_V2   = os.path.join(HPG_DIR, "Output", "GroupCoA_HPG_v2.xlsx")
FILE_SYNC = os.path.join(BASE_DIR, r"Output\GroupCoA\GroupCoA_HPG.xlsx")

wb = openpyxl.load_workbook(FILE_MAIN)
ws_main = wb['GroupCoA_HPG']

# 1. Update 15620010
for r in range(2, ws_main.max_row + 1):
    c_val = str(ws_main.cell(row=r, column=1).value).strip()
    if c_val == '15620010':
        ws_main.cell(row=r, column=2, value="Chi phí thu mua hàng hóa")
        ws_main.cell(row=r, column=9, value="Chi phí thu mua hàng hóa theo TT99/2025/TT-BTC")
        print("Updated 15620010 -> Chi phí thu mua hàng hóa")

# Existing codes
existing_codes = {str(ws_main.cell(row=r, column=1).value).strip() for r in range(2, ws_main.max_row + 1)}

# Accounts to add
NEW_ACCOUNTS = [
    # 154
    ("15410010", "Chi phí sản xuất, kinh doanh dở dang chung", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Chi phí SXKD dở dang chung toàn tập đoàn"),
    ("15410140", "Chi phí SXKD dở dang - Sản xuất than cốc và nhiệt điện luyện kim", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Thép & Năng lượng"),
    ("15410150", "Chi phí SXKD dở dang - Chế tạo kim loại, rút dây, mạ thép", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Chế tạo kim loại (O30)"),
    ("15410160", "Chi phí SXKD dở dang - Sản xuất ống thép và tôn mạ", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Ống thép & Tôn mạ (O10, O2A)"),
    ("15410310", "Chi phí SXKD dở dang - Sản xuất điện lạnh (Tủ lạnh, tủ đông, điều hòa, máy giặt)", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Điện lạnh (D10)"),
    ("15410320", "Chi phí SXKD dở dang - Sản xuất điện máy gia dụng (Nồi cơm điện, máy làm mát)", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Điện máy gia dụng (D2A)"),
    ("15410410", "Chi phí SXKD dở dang - Sản xuất vỏ Container", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Container (GAA)"),
    ("15410510", "Chi phí SXKD dở dang - Dịch vụ cảng biển và logistics cảng", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Cảng biển (G3F, G8B)"),
    ("15410520", "Chi phí SXKD dở dang - Dịch vụ vận tải biển", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Vận tải biển (G6A)"),
    ("15410610", "Chi phí SXKD dở dang - Chế tạo thiết bị và phụ kiện cơ khí", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Thiết bị & Cơ khí (G3K)"),
    ("15410710", "Chi phí SXKD dở dang - Khai thác và tuyển quặng khoáng sản", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Khai khoáng (G5A, G5C)"),
    ("15410810", "Chi phí SXKD dở dang - Sản xuất ván sàn và vật liệu nội thất", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Ván sàn (O6A)"),
    ("15410910", "Chi phí SXKD dở dang - Dịch vụ khách sạn, ẩm thực, du lịch", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Khối Khách sạn & Dịch vụ (G3G - Harmonia)"),
    
    # 156
    ("15610011", "Giá mua hàng hóa - Chi nhánh và kho hàng", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Hàng hóa kho chi nhánh"),
    ("15610012", "Hàng hóa gửi kho, gửi bán", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Hàng hóa gửi kho"),
    ("15670010", "Hàng hóa bất động sản", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Hàng hóa BĐS theo chuẩn TT99/2025/TT-BTC"),
    
    # 161, 441, 461, 466
    ("16110010", "Chi sự nghiệp năm trước", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Chi sự nghiệp chờ quyết toán"),
    ("16120010", "Chi sự nghiệp năm nay", "TK Đặc thù của HPG", "A", "Dr", "False", "True", "01/01/2025", "Chi sự nghiệp trong năm"),
    ("44110010", "Nguồn vốn đầu tư xây dựng cơ bản", "TK Đặc thù của HPG", "E", "Cr", "False", "True", "01/01/2025", "Nguồn vốn ĐTXDCB"),
    ("46110010", "Nguồn kinh phí sự nghiệp năm trước", "TK Đặc thù của HPG", "E", "Cr", "False", "True", "01/01/2025", "Kinh phí sự nghiệp năm trước"),
    ("46120010", "Nguồn kinh phí sự nghiệp năm nay", "TK Đặc thù của HPG", "E", "Cr", "False", "True", "01/01/2025", "Kinh phí sự nghiệp năm nay"),
    ("46610010", "Nguồn kinh phí đã hình thành TSCĐ", "TK Đặc thù của HPG", "E", "Cr", "False", "True", "01/01/2025", "Nguồn kinh phí hình thành TSCĐ"),
    
    # 911
    ("91110010", "Xác định kết quả hoạt động sản xuất kinh doanh", "TK Chuẩn TT99", "E", "", "False", "True", "01/01/2025", "Kết quả HĐ SXKD"),
    ("91120010", "Xác định kết quả hoạt động tài chính", "TK Chuẩn TT99", "E", "", "False", "True", "01/01/2025", "Kết quả HĐ Tài chính"),
    ("91130010", "Xác định kết quả hoạt động khác", "TK Chuẩn TT99", "E", "", "False", "True", "01/01/2025", "Kết quả HĐ Khác"),
    ("91180010", "Xác định kết quả kinh doanh khác", "TK Chuẩn TT99", "E", "", "False", "True", "01/01/2025", "Kết quả kinh doanh khác"),
    
    # 999
    ("99990010", "Tài khoản đối ứng kỹ thuật đổ số dư đầu kỳ", "TK Hệ thống", "E", "", "True", "True", "01/01/2025", "Tài khoản kỹ thuật ERP/SAP"),
    ("99000010", "Chỉ tiêu thống kê hoạt động kinh doanh ngoài bảng", "TK Hệ thống", "E", "", "True", "True", "01/01/2025", "Thống kê phòng, dịch vụ ngoài bảng")
]

font_reg = Font(name='Arial', size=9)
font_code = Font(name='Arial', size=9, bold=True, color='002060')
thin_border = Border(
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'),
    bottom=Side(style='thin', color='D9D9D9')
)

added_cnt = 0
for acc in NEW_ACCOUNTS:
    code = acc[0]
    if code not in existing_codes:
        new_row = ws_main.max_row + 1
        for col_idx, val in enumerate(acc, start=1):
            cell = ws_main.cell(row=new_row, column=col_idx, value=val)
            cell.font = font_code if col_idx == 1 else font_reg
            cell.border = thin_border
            if col_idx in [1, 4, 5, 6, 7, 8]:
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center')
            if col_idx == 1:
                cell.number_format = '@'
        existing_codes.add(code)
        added_cnt += 1

print(f"Added {added_cnt} new accounts to GroupCoA_HPG. Total now: {ws_main.max_row - 1}")

# Update TK_Dac_Thu_HPG sheet as well
if 'TK_Dac_Thu_HPG' in wb.sheetnames:
    ws_dac_thu = wb['TK_Dac_Thu_HPG']
    existing_dac_thu = {str(ws_dac_thu.cell(row=r, column=1).value).strip() for r in range(2, ws_dac_thu.max_row + 1)}
    for acc in NEW_ACCOUNTS:
        if acc[2] == 'TK Đặc thù của HPG' and acc[0] not in existing_dac_thu:
            nr = ws_dac_thu.max_row + 1
            ws_dac_thu.cell(row=nr, column=1, value=acc[0]).font = font_code
            ws_dac_thu.cell(row=nr, column=2, value=acc[1]).font = font_reg
            ws_dac_thu.cell(row=nr, column=3, value=acc[3]).font = font_reg
            ws_dac_thu.cell(row=nr, column=4, value=acc[4]).font = font_reg
            ws_dac_thu.cell(row=nr, column=5, value=acc[8]).font = font_reg
            ws_dac_thu.cell(row=nr, column=1).number_format = '@'
            for ci in range(1, 6):
                ws_dac_thu.cell(row=nr, column=ci).border = thin_border
            existing_dac_thu.add(acc[0])

# Update Summary sheet
if 'Summary' in wb.sheetnames:
    ws_sum = wb['Summary']
    ws_sum.cell(row=7, column=3, value=ws_main.max_row - 1)
    # update distribution counts
    types = [ws_main.cell(row=r, column=3).value for r in range(2, ws_main.max_row + 1)]
    c_types = openpyxl.utils.datetime.Counter(types) if hasattr(openpyxl.utils.datetime, 'Counter') else {}
    from collections import Counter
    c_types = Counter(types)
    for r in range(10, 16):
        t_name = ws_sum.cell(row=r, column=2).value
        if t_name in c_types:
            ws_sum.cell(row=r, column=3, value=c_types[t_name])

# Save
wb.save(FILE_MAIN)
shutil.copy2(FILE_MAIN, FILE_V2)
shutil.copy2(FILE_MAIN, FILE_SYNC)
print(f"Saved & Synchronized {FILE_MAIN} -> {FILE_SYNC}")
