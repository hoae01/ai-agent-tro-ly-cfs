# -*- coding: utf-8 -*-
"""
apply_user_comments_to_coa.py
Skill: group-coa-generator
Tập đoàn: Tập đoàn Hòa Phát (HPG)

Cập nhật Group CoA theo 52 nhận xét/comment từ tệp GroupCoA_HPG cmt V1.xlsx:
1. Xóa bỏ ~37 tài khoản trùng lặp và dư thừa:
   - 1281 ngoại tệ (12810011..13, 12810021..23)
   - 1282, 1283, 1284 trùng lặp (12820011/12, 12830011/12, 12840011..14)
   - 1288 chi tiết kỳ hạn (12880011..13)
   - 1312 ngoại tệ trùng lặp (13120011/16, 13122011/16)
   - 13310030 (gộp vào 13320010)
   - 1383, 1388 dự thu lãi & trùng (13830011..14, 13830021, 13880013/14, 13880090)
   - 141 tạm ứng trùng (14111001, 14111020)
   - 14410010 (đã có 244)
   - 21450010 (đã có 21512201)
   - 2293 trùng lặp (22930110, 22930210, 22931121)
   - 311, 315 vay theo QĐ15 cũ (31110010, 31120010, 31510010, 31510020)
2. Bổ sung các tài khoản còn thiếu:
   - 12880010 & 12880020 (Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn & dài hạn khác)
   - 1542 bộ CPSXKD DD dài hạn theo yếu tố (15421001, 15423001, 15424001, 15427001, 15428001)
   - 22930820 (Dự phòng lãi cho vay dài hạn khó đòi)
3. Chuyển phân loại các tài khoản đặc thù sang "TK Đặc thù của HPG":
   - Vận tải biển G6A (51130011, 52130003, 63230011)
   - Cảng biển G3F, G8B (51130012, 51130030, 52130004, 63230012, 63230030)
   - Logistics G3L-ICD (51130013, 51130035, 63230013, 63230035)
   - Khách sạn Harmonia G3G (51130038)
   - BĐS & KCN (51130040, 63230040)
   - Hàng bán bị trả lại thành phẩm khối thép/nông nghiệp (52130002)
4. Chuẩn hóa tên và phân loại theo thứ tự ưu tiên:
   TK Bắt buộc phải có > TK Hệ thống > TK Phải chi tiết > TK Thuyết minh > TK Đặc thù của HPG > TK Chuẩn TT99.
5. Loại bỏ 11 tài khoản trùng khỏi sheet TK_Phai_Chi_Tiet.
6. Cập nhật đồng bộ các sheet con: TK_Bat_Buoc, TK_Phai_Chi_Tiet, TK_He_Thong, TK_Thuyet_Minh, TK_Dac_Thu_HPG, Summary.
"""

import os
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

BASE_DIR = r"c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS"
HPG_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))

FILE_SRC = os.path.join(HPG_DIR, "Output", "GroupCoA_HPG.xlsx")
FILE_OUT_1 = os.path.join(HPG_DIR, "Output", "GroupCoA_HPG.xlsx")
FILE_OUT_V2 = os.path.join(HPG_DIR, "Output", "GroupCoA_HPG_v2.xlsx")
FILE_SYNC = os.path.join(BASE_DIR, r"Output\GroupCoA\GroupCoA_HPG.xlsx")

def main():
    print("=== BẮT ĐẦU CẬP NHẬT GROUP CoA HPG THEO 52 COMMENTS ===")
    
    # 1. Đọc dữ liệu từ file hiện tại
    wb_in = openpyxl.load_workbook(FILE_SRC, data_only=True)
    ws_main_in = wb_in['GroupCoA_HPG']
    
    accounts = {}
    for r in range(2, ws_main_in.max_row + 1):
        code = str(ws_main_in.cell(r, 1).value or '').strip()
        if not code:
            continue
        accounts[code] = {
            'code': code,
            'name': str(ws_main_in.cell(r, 2).value or '').strip(),
            'type': str(ws_main_in.cell(r, 3).value or '').strip(),
            'attr': str(ws_main_in.cell(r, 4).value or '').strip(),
            'dr_cr': str(ws_main_in.cell(r, 5).value or '').strip(),
            'off_bs': str(ws_main_in.cell(r, 6).value or 'False').strip(),
            'active': str(ws_main_in.cell(r, 7).value or 'True').strip(),
            'valid_from': str(ws_main_in.cell(r, 8).value or '01/01/2025').strip(),
            'note': str(ws_main_in.cell(r, 9).value or '').strip()
        }
    
    print(f"Tổng số tài khoản ban đầu: {len(accounts)}")
    
    # 2. Danh sách tài khoản XÓA BỎ theo 52 comments
    ACCOUNTS_TO_DELETE = {
        # Nhóm 1281 ngoại tệ (6 TK)
        '12810011', '12810012', '12810013',
        '12810021', '12810022', '12810023',
        # Nhóm 1282 trái phiếu thừa (2 TK)
        '12820011', '12820012',
        # Nhóm 1283 cho vay thừa (2 TK)
        '12830011', '12830012',
        # Nhóm 1284 dự thu lãi thừa (4 TK)
        '12840011', '12840012', '12840013', '12840014',
        # Nhóm 1288 chi tiết kỳ hạn thừa (3 TK)
        '12880011', '12880012', '12880013',
        # Nhóm 1312 ngoại tệ trùng lặp (4 TK)
        '13120011', '13120016', '13122011', '13122016',
        # Nhóm 133 thuế GTGT TSCĐ trùng (1 TK)
        '13310030',
        # Nhóm 138 dự thu lãi & trùng (8 TK)
        '13830011', '13830012', '13830013', '13830014', '13830021',
        '13880013', '13880014', '13880090',
        # Nhóm 141 tạm ứng thừa (2 TK)
        '14111001', '14111020',
        # Nhóm 144 cầm cố thừa (1 TK)
        '14410010',
        # Nhóm 2145 hao mòn sinh học thừa (1 TK)
        '21450010',
        # Nhóm 2293 trùng (3 TK)
        '22930110', '22930210', '22931121',
        # Nhóm 311 & 315 vay theo QĐ15 cũ (4 TK)
        '31110010', '31120010', '31510010', '31510020'
    }
    
    deleted_cnt = 0
    for code in ACCOUNTS_TO_DELETE:
        if code in accounts:
            del accounts[code]
            deleted_cnt += 1
    print(f"Đã xóa {deleted_cnt} tài khoản trùng lặp/dư thừa theo comment.")
    
    # 3. Danh sách tài khoản BỔ SUNG MỚI
    ACCOUNTS_TO_ADD = [
        {
            'code': '12880010',
            'name': 'Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn khác (kỳ hạn còn lại <= 12 tháng)',
            'type': 'TK Phải chi tiết', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn khác'
        },
        {
            'code': '12880020',
            'name': 'Đầu tư nắm giữ đến ngày đáo hạn dài hạn khác (kỳ hạn còn lại > 12 tháng)',
            'type': 'TK Phải chi tiết', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Đầu tư nắm giữ đến ngày đáo hạn dài hạn khác'
        },
        {
            'code': '15421001',
            'name': 'CPSXKD DD dài hạn - Chi phí Nhân viên',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố'
        },
        {
            'code': '15423001',
            'name': 'CPSXKD DD dài hạn - Chi phí Dụng cụ, công cụ',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố'
        },
        {
            'code': '15424001',
            'name': 'CPSXKD DD dài hạn - Chi phí Khấu hao TSCĐ',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố'
        },
        {
            'code': '15427001',
            'name': 'CPSXKD DD dài hạn - Chi phí Dịch vụ mua ngoài',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố'
        },
        {
            'code': '15428001',
            'name': 'CPSXKD DD dài hạn - Chi phí Bằng tiền khác',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố'
        },
        {
            'code': '22930820',
            'name': 'Dự phòng lãi cho vay dài hạn khó đòi',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Dự phòng lãi cho vay dài hạn theo chuẩn TT99'
        }
    ]
    
    added_cnt = 0
    for acc in ACCOUNTS_TO_ADD:
        code = acc['code']
        accounts[code] = acc
        added_cnt += 1
    print(f"Đã bổ sung {added_cnt} tài khoản mới.")
    
    # 4. CẬP NHẬT TÊN, LOẠI TK VÀ GHI CHÚ THEO COMMENT
    # Cập nhật tên nhóm 1284 để bao quát cả tiền gửi và cho vay
    if '12840010' in accounts:
        accounts['12840010']['name'] = 'Dự thu lãi tiền gửi, tiền cho vay ngắn hạn (gốc <= 3 tháng)'
    if '12840020' in accounts:
        accounts['12840020']['name'] = 'Dự thu lãi tiền gửi, tiền cho vay ngắn hạn (kỳ hạn còn lại <= 12 tháng)'
    if '12840030' in accounts:
        accounts['12840030']['name'] = 'Dự thu lãi tiền gửi, tiền cho vay dài hạn (kỳ hạn còn lại > 12 tháng)'
        
    # Cập nhật 13320010
    if '13320010' in accounts:
        accounts['13320010']['name'] = 'Thuế GTGT được khấu trừ của TSCĐ và hoạt động đầu tư'
        
    # Chuẩn hóa 1411
    if '14110010' in accounts:
        accounts['14110010']['name'] = 'Tạm ứng ngắn hạn'
        accounts['14110010']['type'] = 'TK Phải chi tiết'
    if '14110020' in accounts:
        accounts['14110020']['name'] = 'Tạm ứng dài hạn'
        accounts['14110020']['type'] = 'TK Phải chi tiết'
        
    # Chuyển 2293 sang TK Bắt buộc phải có (thay cho các mã trùng đã xóa)
    if '22930010' in accounts:
        accounts['22930010']['type'] = 'TK Bắt buộc phải có'
        accounts['22930010']['note'] = 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'
    if '22930020' in accounts:
        accounts['22930020']['type'] = 'TK Bắt buộc phải có'
        accounts['22930020']['note'] = 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'
    if '22930310' in accounts:
        accounts['22930310']['type'] = 'TK Bắt buộc phải có'
        accounts['22930310']['note'] = 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'
        
    # Chuyển sang TK Đặc thù của HPG kèm ghi chú đơn vị
    SPECIAL_HPG_UPDATES = {
        '51130011': ('TK Đặc thù của HPG', 'Khối Vận tải biển (G6A - Vận tải biển Hòa Phát)'),
        '51130012': ('TK Đặc thù của HPG', 'Khối Cảng biển (G3F - Cảng Tổng hợp, G8B - Cảng Dung Quất)'),
        '51130013': ('TK Đặc thù của HPG', 'Khối Logistics & Cảng cạn ICD (G3L - ICD, G3L - RAY)'),
        '51130030': ('TK Đặc thù của HPG', 'Khối Cảng biển (G3F, G8B)'),
        '51130035': ('TK Đặc thù của HPG', 'Khối Logistics & Cảng cạn ICD (G3L - ICD)'),
        '51130038': ('TK Đặc thù của HPG', 'Khối Khách sạn & Dịch vụ (G3G - Khách sạn Harmonia)'),
        '51130040': ('TK Đặc thù của HPG', 'Khối Bất động sản KCN (G20, O10...)'),
        '52130002': ('TK Đặc thù của HPG', 'Khối Sản xuất Thép & Nông nghiệp (D10, D2A, G0A, G10, G20, GAA, N1A...)'),
        '52130003': ('TK Đặc thù của HPG', 'Khối Vận tải biển (G6A)'),
        '52130004': ('TK Đặc thù của HPG', 'Khối Cảng biển (G3F, G8B)'),
        '63230011': ('TK Đặc thù của HPG', 'Khối Vận tải biển (G6A)'),
        '63230012': ('TK Đặc thù của HPG', 'Khối Cảng biển (G3F, G8B)'),
        '63230013': ('TK Đặc thù của HPG', 'Khối Logistics & Cảng cạn ICD (G3L - ICD, G3L - RAY)'),
        '63230030': ('TK Đặc thù của HPG', 'Khối Cảng biển (G3F, G8B)'),
        '63230035': ('TK Đặc thù của HPG', 'Khối Logistics & Cảng cạn ICD (G3L - ICD)'),
        '63230040': ('TK Đặc thù của HPG', 'Khối Bất động sản KCN (G20, O10...)')
    }
    
    for code, (new_type, new_note) in SPECIAL_HPG_UPDATES.items():
        if code in accounts:
            accounts[code]['type'] = new_type
            accounts[code]['note'] = new_note
            
    sorted_codes = sorted(accounts.keys())
    print(f"TỔNG SỐ TÀI KHOẢN SAU KHI CẬP NHẬT: {len(sorted_codes)} TK")
    
    type_counts = Counter(accounts[c]['type'] for c in sorted_codes)
    for t_name, cnt in type_counts.most_common():
        print(f"  - {t_name}: {cnt} TK ({cnt/len(sorted_codes)*100:.1f}%)")
        
    # 5. KHỞI TẠO WORKBOOK MỚI
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active) # xóa default sheet
    
    # Styles
    title_font = Font(name='Arial', size=14, bold=True, color='002060')
    meta_font = Font(name='Arial', size=9, italic=True, color='595959')
    subhead_font = Font(name='Arial', size=9, bold=True, color='FFFFFF')
    subhead_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    font_bold = Font(name='Arial', size=9, bold=True)
    font_regular = Font(name='Arial', size=9)
    font_code = Font(name='Arial', size=9, bold=True, color='002060')
    
    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    align_right = Alignment(horizontal='right', vertical='center')
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    fill_bat_buoc = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    font_bat_buoc = Font(name='Arial', size=9, bold=True, color='B25900')
    fill_chi_tiet = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    font_chi_tiet = Font(name='Arial', size=9, bold=True, color='375623')
    fill_he_thong = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
    font_he_thong = Font(name='Arial', size=9, bold=True, color='C65911')
    fill_dac_thu = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    font_dac_thu = Font(name='Arial', size=9, bold=True, color='203764')
    fill_thuyet_minh = PatternFill(start_color='E8D0F5', end_color='E8D0F5', fill_type='solid')
    font_thuyet_minh = Font(name='Arial', size=9, bold=True, color='5B1E8A')
    fill_tt99 = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    font_tt99 = Font(name='Arial', size=9, color='595959')
    zebra_fill = PatternFill(start_color='F9FAFB', end_color='F9FAFB', fill_type='solid')
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 1: Summary
    # ─────────────────────────────────────────────────────────────────────────
    ws_sum = wb_out.create_sheet('Summary')
    ws_sum.views.sheetView[0].showGridLines = True
    
    ws_sum.merge_cells('B2:G2')
    c_title = ws_sum.cell(2, 2, 'TẬP ĐOÀN HÒA PHÁT (HPG) — HỆ THỐNG TÀI KHOẢN HỢP NHẤT (GROUP CoA)')
    c_title.font = title_font; c_title.alignment = align_left
    
    ws_sum.merge_cells('B3:G3')
    c_sub = ws_sum.cell(3, 2, 'Chuẩn hóa danh mục tài khoản 8 số theo Thông tư 99/2025/TT-BTC & Giải pháp Hợp nhất BCTC (CFS) — Đã rà soát cập nhật 52 comments')
    c_sub.font = meta_font; c_sub.alignment = align_left
    
    ws_sum.cell(5, 2, '1. THỐNG KÊ CẤU TRÚC THEO LOẠI TÀI KHOẢN').font = font_bold
    
    t_headers = ['STT', 'Loại Tài Khoản', 'Số Lượng TK', 'Tỷ Lệ (%)', 'Mục Đích Sử Dụng & Phạm Vi Áp Dụng']
    for c_idx, h_text in enumerate(t_headers, 2):
        c = ws_sum.cell(6, c_idx, h_text)
        c.font = subhead_font; c.fill = subhead_fill; c.alignment = align_center; c.border = thin_border
    ws_sum.row_dimensions[6].height = 24
    
    type_order = [
        ('TK Bắt buộc phải có', 'Tài khoản trọng yếu mà tất cả các công ty con/đơn vị thành viên HPG bắt buộc phải có trên PMKT'),
        ('TK Hệ thống', 'Tài khoản chuyên biệt phục vụ các bút toán hợp nhất tự động trên hệ thống CFS (Goodwill, NCI, Khử trùng vốn)'),
        ('TK Phải chi tiết', 'Tài khoản đơn vị bắt buộc phải mở tiểu khoản con chi tiết, không được hạch toán gộp lên tài khoản mẹ'),
        ('TK Thuyết minh', 'Tài khoản chuyên trách phục vụ bóc tách, lên số liệu Thuyết minh BCTC tự động cho Tập đoàn Hòa Phát'),
        ('TK Đặc thù của HPG', 'Tài khoản thiết kế riêng biệt bao phủ các ngành đặc thù HPG (Vận tải biển G6A, Cảng biển G3F/G8B, Logistics G3L, Thép & Nông nghiệp)'),
        ('TK Chuẩn TT99', 'Hệ thống tài khoản chuẩn mực kế toán doanh nghiệp theo Thông tư 99/2025/TT-BTC kế thừa từ GroupCoA_Ref')
    ]
    
    total_acc_count = len(sorted_codes)
    r_sum = 7
    for idx, (t_name, t_desc) in enumerate(type_order, 1):
        cnt = type_counts.get(t_name, 0)
        pct = (cnt / total_acc_count) * 100 if total_acc_count > 0 else 0
        
        ws_sum.cell(r_sum, 2, idx).alignment = align_center
        ws_sum.cell(r_sum, 2).font = font_regular
        
        c_type = ws_sum.cell(r_sum, 3, t_name)
        c_type.alignment = align_left
        if t_name == 'TK Hệ thống': c_type.fill = fill_he_thong; c_type.font = font_he_thong
        elif t_name == 'TK Bắt buộc phải có': c_type.fill = fill_bat_buoc; c_type.font = font_bat_buoc
        elif t_name == 'TK Phải chi tiết': c_type.fill = fill_chi_tiet; c_type.font = font_chi_tiet
        elif t_name == 'TK Đặc thù của HPG': c_type.fill = fill_dac_thu; c_type.font = font_dac_thu
        elif t_name == 'TK Thuyết minh': c_type.fill = fill_thuyet_minh; c_type.font = font_thuyet_minh
        else: c_type.fill = fill_tt99; c_type.font = font_tt99
        
        ws_sum.cell(r_sum, 4, cnt).alignment = align_right
        ws_sum.cell(r_sum, 4).font = font_bold
        ws_sum.cell(r_sum, 4).number_format = '#,##0'
        
        ws_sum.cell(r_sum, 5, f'{pct:.1f}%').alignment = align_right
        ws_sum.cell(r_sum, 5).font = font_regular
        
        ws_sum.cell(r_sum, 6, t_desc).alignment = align_left
        ws_sum.cell(r_sum, 6).font = font_regular
        
        for c_idx in range(2, 7):
            ws_sum.cell(r_sum, c_idx).border = thin_border
        ws_sum.row_dimensions[r_sum].height = 20
        r_sum += 1
        
    # Tổng cộng
    ws_sum.cell(r_sum, 2, '').alignment = align_center
    ws_sum.cell(r_sum, 3, 'TỔNG CỘNG TOÀN BỘ GROUP CoA').font = font_bold
    ws_sum.cell(r_sum, 4, total_acc_count).font = font_bold
    ws_sum.cell(r_sum, 4).alignment = align_right
    ws_sum.cell(r_sum, 4).number_format = '#,##0'
    ws_sum.cell(r_sum, 5, '100.0%').font = font_bold
    ws_sum.cell(r_sum, 5).alignment = align_right
    ws_sum.cell(r_sum, 6, 'Toàn bộ danh mục tài khoản phục vụ công tác hợp nhất BCTC và Thuyết minh tự động của Hòa Phát').font = font_bold
    for c_idx in range(2, 7):
        ws_sum.cell(r_sum, c_idx).border = thin_border
        ws_sum.cell(r_sum, c_idx).fill = PatternFill(start_color='EBF3FB', end_color='EBF3FB', fill_type='solid')
    ws_sum.row_dimensions[r_sum].height = 22
    r_sum += 2
    
    # Phân bổ cấp 1 đến cấp 9
    ws_sum.cell(r_sum, 2, '2. PHÂN BỔ THEO NHÓM TÀI KHOẢN (CẤP 1 ĐẾN CẤP 9)').font = font_bold
    r_sum += 1
    
    acc_groups = [
        ('1xx', 'Tài sản ngắn hạn (Tiền, ĐTTC, Phải thu, HTK...)', 'A'),
        ('2xx', 'Tài sản dài hạn (TSCĐ, BĐSĐT, TSSH, XDCB, Đầu tư dài hạn...)', 'A'),
        ('3xx', 'Nợ phải trả (Phải trả người bán, Vay nợ, Thuế, Chi phí phải trả...)', 'L'),
        ('4xx', 'Vốn chủ sở hữu (Vốn góp, Thặng dư, Quỹ, LNST chưa phân phối, NCI...)', 'E'),
        ('5xx', 'Doanh thu và Thu nhập thuần (Bán hàng, Hoạt động tài chính...)', 'R'),
        ('6xx', 'Chi phí sản xuất, kinh doanh (Giá vốn, Chi phí bán hàng, QLDN, Lãi vay...)', 'Exp'),
        ('7xx', 'Thu nhập khác (Thanh lý tài sản, Thu phạt...)', 'R'),
        ('8xx', 'Chi phí khác & Thuế TNDN (Thanh lý, Thuế hiện hành, Hoãn lại...)', 'Exp'),
        ('9xx', 'Xác định kết quả kinh doanh', 'Exp')
    ]
    
    for c_idx, h_text in enumerate(['Mã Nhóm', 'Tên Nhóm Tài Khoản', 'Thuộc Tính', 'Số Lượng TK', 'Tỷ Trọng (%)'], 2):
        c = ws_sum.cell(r_sum, c_idx, h_text)
        c.font = subhead_font; c.fill = subhead_fill; c.alignment = align_center; c.border = thin_border
    ws_sum.row_dimensions[r_sum].height = 24
    r_sum += 1
    
    for grp_prefix, grp_name, grp_attr in acc_groups:
        grp_cnt = sum(1 for c in sorted_codes if c.startswith(grp_prefix[0]))
        grp_pct = (grp_cnt / total_acc_count) * 100 if total_acc_count > 0 else 0
        
        ws_sum.cell(r_sum, 2, grp_prefix).alignment = align_center
        ws_sum.cell(r_sum, 2).font = font_code
        ws_sum.cell(r_sum, 3, grp_name).alignment = align_left
        ws_sum.cell(r_sum, 3).font = font_regular
        ws_sum.cell(r_sum, 4, grp_attr).alignment = align_center
        ws_sum.cell(r_sum, 4).font = font_bold
        ws_sum.cell(r_sum, 5, grp_cnt).alignment = align_right
        ws_sum.cell(r_sum, 5).font = font_regular
        ws_sum.cell(r_sum, 5).number_format = '#,##0'
        ws_sum.cell(r_sum, 6, f'{grp_pct:.1f}%').alignment = align_right
        ws_sum.cell(r_sum, 6).font = font_regular
        
        for c_idx in range(2, 7):
            ws_sum.cell(r_sum, c_idx).border = thin_border
        ws_sum.row_dimensions[r_sum].height = 19
        r_sum += 1
        
    ws_sum.column_dimensions['A'].width = 4
    ws_sum.column_dimensions['B'].width = 12
    ws_sum.column_dimensions['C'].width = 45
    ws_sum.column_dimensions['D'].width = 16
    ws_sum.column_dimensions['E'].width = 15
    ws_sum.column_dimensions['F'].width = 80
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 2: GroupCoA_HPG
    # ─────────────────────────────────────────────────────────────────────────
    ws_main = wb_out.create_sheet('GroupCoA_HPG')
    ws_main.views.sheetView[0].showGridLines = True
    
    main_headers = [
        'Mã số Tài khoản', 'Tên Tài khoản', 'Loại TK', 'Thuộc tính', 
        'Bên Dư', 'Ngoại Bảng', 'Hoạt động?', 'Hiệu lực Từ', 'Khối ngành / Ghi chú áp dụng HPG'
    ]
    for c_idx, h_text in enumerate(main_headers, 1):
        c = ws_main.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = header_fill; c.alignment = align_center; c.border = thin_border
    ws_main.row_dimensions[1].height = 26
    
    r_idx = 2
    for code in sorted_codes:
        acc = accounts[code]
        c1 = ws_main.cell(r_idx, 1, code)
        c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        
        c2 = ws_main.cell(r_idx, 2, acc['name'])
        c2.alignment = align_left
        c2.font = font_bold if acc['type'] in ['TK Hệ thống', 'TK Bắt buộc phải có', 'TK Đặc thù của HPG', 'TK Thuyết minh'] else font_regular
        
        c3 = ws_main.cell(r_idx, 3, acc['type'])
        c3.alignment = align_center
        if acc['type'] == 'TK Hệ thống': c3.fill = fill_he_thong; c3.font = font_he_thong
        elif acc['type'] == 'TK Bắt buộc phải có': c3.fill = fill_bat_buoc; c3.font = font_bat_buoc
        elif acc['type'] == 'TK Phải chi tiết': c3.fill = fill_chi_tiet; c3.font = font_chi_tiet
        elif acc['type'] == 'TK Đặc thù của HPG': c3.fill = fill_dac_thu; c3.font = font_dac_thu
        elif acc['type'] == 'TK Thuyết minh': c3.fill = fill_thuyet_minh; c3.font = font_thuyet_minh
        else: c3.fill = fill_tt99; c3.font = font_tt99
        
        c4 = ws_main.cell(r_idx, 4, acc['attr']); c4.alignment = align_center; c4.font = font_regular
        c5 = ws_main.cell(r_idx, 5, acc['dr_cr']); c5.alignment = align_center; c5.font = font_regular
        c6 = ws_main.cell(r_idx, 6, acc['off_bs']); c6.alignment = align_center; c6.font = font_regular
        c7 = ws_main.cell(r_idx, 7, acc['active']); c7.alignment = align_center; c7.font = font_regular
        c8 = ws_main.cell(r_idx, 8, acc['valid_from']); c8.alignment = align_center; c8.font = font_regular
        c9 = ws_main.cell(r_idx, 9, acc['note']); c9.alignment = align_left; c9.font = font_regular
        
        for c_idx in range(1, 10):
            ws_main.cell(r_idx, c_idx).border = thin_border
            if r_idx % 2 == 1 and acc['type'] == 'TK Chuẩn TT99':
                ws_main.cell(r_idx, c_idx).fill = zebra_fill
        ws_main.row_dimensions[r_idx].height = 20
        r_idx += 1
        
    ws_main.freeze_panes = 'A2'
    ws_main.auto_filter.ref = f'A1:I{r_idx-1}'
    ws_main.column_dimensions['A'].width = 18
    ws_main.column_dimensions['B'].width = 65
    ws_main.column_dimensions['C'].width = 20
    ws_main.column_dimensions['D'].width = 12
    ws_main.column_dimensions['E'].width = 12
    ws_main.column_dimensions['F'].width = 12
    ws_main.column_dimensions['G'].width = 12
    ws_main.column_dimensions['H'].width = 14
    ws_main.column_dimensions['I'].width = 70
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 3: TK_Thuyet_Minh
    # ─────────────────────────────────────────────────────────────────────────
    # Giữ nguyên cấu trúc Sheet TK_Thuyet_Minh, loại bỏ các mã bị xóa và cập nhật mã mới
    ws_tm_in = wb_in['TK_Thuyet_Minh']
    ws_tm = wb_out.create_sheet('TK_Thuyet_Minh')
    ws_tm.views.sheetView[0].showGridLines = True
    
    for c in range(1, ws_tm_in.max_column + 1):
        cell_val = ws_tm_in.cell(1, c).value
        cell_out = ws_tm.cell(1, c, cell_val)
        cell_out.font = header_font
        cell_out.fill = PatternFill(start_color='5B1E8A', end_color='5B1E8A', fill_type='solid')
        cell_out.alignment = align_center
        cell_out.border = thin_border
    ws_tm.row_dimensions[1].height = 26
    
    r_tm = 2
    for r in range(2, ws_tm_in.max_row + 1):
        c_code = str(ws_tm_in.cell(r, 2).value or '').strip()
        if not c_code or c_code in ACCOUNTS_TO_DELETE:
            continue
        
        # Cập nhật thông tin từ accounts dict nếu có
        acc_info = accounts.get(c_code, {})
        acc_name = acc_info.get('name', str(ws_tm_in.cell(r, 3).value or '').strip())
        acc_type = acc_info.get('type', str(ws_tm_in.cell(r, 4).value or '').strip())
        
        ws_tm.cell(r_tm, 1, r_tm - 1).alignment = align_center
        ws_tm.cell(r_tm, 1).font = font_regular
        
        c2 = ws_tm.cell(r_tm, 2, c_code)
        c2.alignment = align_center; c2.font = font_code; c2.number_format = '@'
        
        c3 = ws_tm.cell(r_tm, 3, acc_name)
        c3.alignment = align_left
        c3.font = font_bold if acc_type == 'TK Thuyết minh' else font_regular
        
        c4 = ws_tm.cell(r_tm, 4, acc_type)
        c4.alignment = align_center
        if acc_type == 'TK Thuyết minh': c4.fill = fill_thuyet_minh; c4.font = font_thuyet_minh
        elif acc_type == 'TK Hệ thống': c4.fill = fill_he_thong; c4.font = font_he_thong
        elif acc_type == 'TK Bắt buộc phải có': c4.fill = fill_bat_buoc; c4.font = font_bat_buoc
        elif acc_type == 'TK Phải chi tiết': c4.fill = fill_chi_tiet; c4.font = font_chi_tiet
        elif acc_type == 'TK Đặc thù của HPG': c4.fill = fill_dac_thu; c4.font = font_dac_thu
        else: c4.fill = fill_tt99; c4.font = font_tt99
        
        for c_idx in range(5, ws_tm_in.max_column + 1):
            val = ws_tm_in.cell(r, c_idx).value
            cell_out = ws_tm.cell(r_tm, c_idx, val)
            cell_out.font = font_regular
            cell_out.alignment = align_center if c_idx in [5, 6, 7] else align_left
            
        for c_idx in range(1, ws_tm_in.max_column + 1):
            ws_tm.cell(r_tm, c_idx).border = thin_border
            if r_tm % 2 == 1:
                ws_tm.cell(r_tm, c_idx).fill = zebra_fill
        ws_tm.row_dimensions[r_tm].height = 20
        r_tm += 1
        
    ws_tm.freeze_panes = 'A2'
    ws_tm.auto_filter.ref = f'A1:I{r_tm-1}'
    ws_tm.column_dimensions['A'].width = 8
    ws_tm.column_dimensions['B'].width = 18
    ws_tm.column_dimensions['C'].width = 55
    ws_tm.column_dimensions['D'].width = 20
    ws_tm.column_dimensions['E'].width = 12
    ws_tm.column_dimensions['F'].width = 12
    ws_tm.column_dimensions['G'].width = 24
    ws_tm.column_dimensions['H'].width = 45
    ws_tm.column_dimensions['I'].width = 65
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 4: TK_Dac_Thu_HPG
    # ─────────────────────────────────────────────────────────────────────────
    ws_dt = wb_out.create_sheet('TK_Dac_Thu_HPG')
    ws_dt.views.sheetView[0].showGridLines = True
    
    dt_headers = ['Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Khối Ngành Áp Dụng', 'Ghi chú Nghiệp vụ']
    for c_idx, h_text in enumerate(dt_headers, 1):
        c = ws_dt.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = PatternFill(start_color='203764', end_color='203764', fill_type='solid')
        c.alignment = align_center
        c.border = thin_border
    ws_dt.row_dimensions[1].height = 26
    
    dac_thu_codes = [c for c in sorted_codes if accounts[c]['type'] == 'TK Đặc thù của HPG']
    r_dt = 2
    for code in dac_thu_codes:
        acc = accounts[code]
        c1 = ws_dt.cell(r_dt, 1, code)
        c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        
        c2 = ws_dt.cell(r_dt, 2, acc['name'])
        c2.alignment = align_left; c2.font = font_bold
        
        c3 = ws_dt.cell(r_dt, 3, acc['attr']); c3.alignment = align_center; c3.font = font_regular
        c4 = ws_dt.cell(r_dt, 4, acc['dr_cr']); c4.alignment = align_center; c4.font = font_regular
        
        c5 = ws_dt.cell(r_dt, 5, acc['note'])
        c5.alignment = align_left; c5.font = font_bold
        
        c6 = ws_dt.cell(r_dt, 6, 'Áp dụng cho đơn vị thành viên HPG theo đúng phân kỳ hoạt động')
        c6.alignment = align_left; c6.font = font_regular
        
        for c_idx in range(1, 7):
            ws_dt.cell(r_dt, c_idx).border = thin_border
            if r_dt % 2 == 1:
                ws_dt.cell(r_dt, c_idx).fill = zebra_fill
        ws_dt.row_dimensions[r_dt].height = 20
        r_dt += 1
        
    ws_dt.freeze_panes = 'A2'
    ws_dt.auto_filter.ref = f'A1:F{r_dt-1}'
    ws_dt.column_dimensions['A'].width = 18
    ws_dt.column_dimensions['B'].width = 65
    ws_dt.column_dimensions['C'].width = 12
    ws_dt.column_dimensions['D'].width = 12
    ws_dt.column_dimensions['E'].width = 45
    ws_dt.column_dimensions['F'].width = 65
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 5: TK_Bat_Buoc
    # ─────────────────────────────────────────────────────────────────────────
    ws_bb = wb_out.create_sheet('TK_Bat_Buoc')
    ws_bb.views.sheetView[0].showGridLines = True
    
    bb_headers = ['Mã số Tài khoản', 'Tên Tài khoản Tập đoàn', 'Trạng thái trong GroupCoA_HPG', 'Ghi chú Nghiệp vụ']
    for c_idx, h_text in enumerate(bb_headers, 1):
        c = ws_bb.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = PatternFill(start_color='B25900', end_color='B25900', fill_type='solid')
        c.alignment = align_center
        c.border = thin_border
    ws_bb.row_dimensions[1].height = 26
    
    bat_buoc_codes = [c for c in sorted_codes if accounts[c]['type'] == 'TK Bắt buộc phải có']
    r_bb = 2
    for code in bat_buoc_codes:
        acc = accounts[code]
        c1 = ws_bb.cell(r_bb, 1, code)
        c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        
        c2 = ws_bb.cell(r_bb, 2, acc['name'])
        c2.alignment = align_left; c2.font = font_bold
        
        c3 = ws_bb.cell(r_bb, 3, 'Đã chuẩn hóa')
        c3.alignment = align_center; c3.font = font_regular
        
        c4 = ws_bb.cell(r_bb, 4, acc['note'] or 'TK Bắt buộc phải có của Tập đoàn Hòa Phát')
        c4.alignment = align_left; c4.font = font_regular
        
        for c_idx in range(1, 5):
            ws_bb.cell(r_bb, c_idx).border = thin_border
            if r_bb % 2 == 1:
                ws_bb.cell(r_bb, c_idx).fill = zebra_fill
        ws_bb.row_dimensions[r_bb].height = 20
        r_bb += 1
        
    ws_bb.freeze_panes = 'A2'
    ws_bb.auto_filter.ref = f'A1:D{r_bb-1}'
    ws_bb.column_dimensions['A'].width = 18
    ws_bb.column_dimensions['B'].width = 65
    ws_bb.column_dimensions['C'].width = 18
    ws_bb.column_dimensions['D'].width = 65
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 6: TK_Phai_Chi_Tiet (LOẠI BỎ 11 TK TRÙNG VỚI TK_BAT_BUOC)
    # ─────────────────────────────────────────────────────────────────────────
    ws_ct = wb_out.create_sheet('TK_Phai_Chi_Tiet')
    ws_ct.views.sheetView[0].showGridLines = True
    
    ct_headers = ['Mã số Tài khoản', 'Tên Tài khoản Tập đoàn', 'Phân loại trong GroupCoA_HPG', 'Yêu cầu Chi tiết trên PMKT Đơn vị']
    for c_idx, h_text in enumerate(ct_headers, 1):
        c = ws_ct.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = PatternFill(start_color='375623', end_color='375623', fill_type='solid')
        c.alignment = align_center
        c.border = thin_border
    ws_ct.row_dimensions[1].height = 26
    
    # 11 mã tài khoản trùng lặp phải loại bỏ khỏi Sheet TK_Phai_Chi_Tiet
    DUPLICATE_CODES_TO_REMOVE_FROM_CHI_TIET = {
        '12810010', '12810020', '12810030',
        '13110010', '13110020', '13120010', '13120020',
        '33110010', '33110020', '33120010', '33120020'
    }
    
    chi_tiet_codes = [
        c for c in sorted_codes 
        if accounts[c]['type'] == 'TK Phải chi tiết' and c not in DUPLICATE_CODES_TO_REMOVE_FROM_CHI_TIET
    ]
    
    r_ct = 2
    for code in chi_tiet_codes:
        acc = accounts[code]
        c1 = ws_ct.cell(r_ct, 1, code)
        c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        
        c2 = ws_ct.cell(r_ct, 2, acc['name'])
        c2.alignment = align_left; c2.font = font_bold
        
        c3 = ws_ct.cell(r_ct, 3, 'TK Phải chi tiết')
        c3.alignment = align_center; c3.font = font_regular
        
        c4 = ws_ct.cell(r_ct, 4, acc['note'] or 'Bắt buộc mở tiểu khoản chi tiết trên phần mềm kế toán đơn vị')
        c4.alignment = align_left; c4.font = font_regular
        
        for c_idx in range(1, 5):
            ws_ct.cell(r_ct, c_idx).border = thin_border
            if r_ct % 2 == 1:
                ws_ct.cell(r_ct, c_idx).fill = zebra_fill
        ws_ct.row_dimensions[r_ct].height = 20
        r_ct += 1
        
    ws_ct.freeze_panes = 'A2'
    ws_ct.auto_filter.ref = f'A1:D{r_ct-1}'
    ws_ct.column_dimensions['A'].width = 18
    ws_ct.column_dimensions['B'].width = 65
    ws_ct.column_dimensions['C'].width = 22
    ws_ct.column_dimensions['D'].width = 65
    
    # ─────────────────────────────────────────────────────────────────────────
    # SHEET 7: TK_He_Thong
    # ─────────────────────────────────────────────────────────────────────────
    ws_ht = wb_out.create_sheet('TK_He_Thong')
    ws_ht.views.sheetView[0].showGridLines = True
    
    ht_headers = ['Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Chức năng Nghiệp vụ Hợp nhất CFS']
    for c_idx, h_text in enumerate(ht_headers, 1):
        c = ws_ht.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = PatternFill(start_color='C65911', end_color='C65911', fill_type='solid')
        c.alignment = align_center
        c.border = thin_border
    ws_ht.row_dimensions[1].height = 26
    
    he_thong_codes = [c for c in sorted_codes if accounts[c]['type'] == 'TK Hệ thống']
    r_ht = 2
    for code in he_thong_codes:
        acc = accounts[code]
        c1 = ws_ht.cell(r_ht, 1, code)
        c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        
        c2 = ws_ht.cell(r_ht, 2, acc['name'])
        c2.alignment = align_left; c2.font = font_bold
        
        c3 = ws_ht.cell(r_ht, 3, acc['attr']); c3.alignment = align_center; c3.font = font_regular
        c4 = ws_ht.cell(r_ht, 4, acc['dr_cr']); c4.alignment = align_center; c4.font = font_regular
        
        c5 = ws_ht.cell(r_ht, 5, acc['note'] or 'Bút toán hợp nhất tự động trên hệ thống CFS')
        c5.alignment = align_left; c5.font = font_regular
        
        for c_idx in range(1, 6):
            ws_ht.cell(r_ht, c_idx).border = thin_border
            if r_ht % 2 == 1:
                ws_ht.cell(r_ht, c_idx).fill = zebra_fill
        ws_ht.row_dimensions[r_ht].height = 20
        r_ht += 1
        
    ws_ht.freeze_panes = 'A2'
    ws_ht.auto_filter.ref = f'A1:E{r_ht-1}'
    ws_ht.column_dimensions['A'].width = 18
    ws_ht.column_dimensions['B'].width = 65
    ws_ht.column_dimensions['C'].width = 12
    ws_ht.column_dimensions['D'].width = 12
    ws_ht.column_dimensions['E'].width = 60
    
    # ─────────────────────────────────────────────────────────────────────────
    # LƯU FILE WORKBOOK
    # ─────────────────────────────────────────────────────────────────────────
    os.makedirs(os.path.dirname(FILE_SYNC), exist_ok=True)
    wb_out.save(FILE_SYNC)
    print(f"1. ĐÃ ĐỒNG BỘ: {FILE_SYNC}")
    
    wb_out.save(FILE_OUT_V2)
    print(f"2. ĐÃ LƯU BẢN V2: {FILE_OUT_V2}")
    
    try:
        wb_out.save(FILE_OUT_1)
        print(f"3. ĐÃ GHI ĐÈ THÀNH CÔNG: {FILE_OUT_1}")
    except PermissionError:
        print(f"3. CẢNH BÁO: {FILE_OUT_1} đang mở bởi Excel. Bản cập nhật mới nhất đã lưu tại V2 và SYNC.")

if __name__ == '__main__':
    main()
