# -*- coding: utf-8 -*-
"""
generate_group_coa_ldlk.py
Skill: group-coa-generator
Dự án: Hệ thống Tài khoản Tập đoàn (Group CoA) cho các CÔNG TY LIÊN KẾT (Affiliates / Associates - B00)
Dự án: Hệ thống Tài khoản Tập đoàn (Group CoA) cho các CÔNG TY LIÊN DOANH, LIÊN KẾT (Affiliates / Associates - B00)
Tập đoàn: Tập đoàn Hòa Phát (HPG)

Căn cứ:
- B00 - công ty liên kết.xls (21 công ty liên kết khối Bất động sản, Hạ tầng KCN, Xây lắp, Dịch vụ tòa nhà & Vật liệu)
- Checklist_GroupCoA_Ref.xlsx (Chuẩn TT99/2025/TT-BTC & Chuẩn CFS)
- Chuẩn mực kế toán VAS 07 & TT99 về Phương pháp Vốn chủ sở hữu (Equity Method)

Nguyên tắc thiết kế:
1. Format tài khoản 8 số đồng bộ theo chuẩn CFS & TT99 (vd: 11110010, 15410210...).
2. Phân loại Loại TK theo đúng thứ tự ưu tiên:
   TK Bắt buộc phải có > TK Hệ thống > TK Phải chi tiết > TK Thuyết minh > TK Đặc thù Công ty Liên kết (BĐS & KCN) > TK Chuẩn TT99.
3. Không để trùng lặp giữa TK Bắt buộc phải có và TK Phải chi tiết (loại 11 mã trùng).
4. Bao quát 100% các nghiệp vụ đặc thù của 21 công ty liên kết:
   - Bất động sản đầu tư (217, 2147)
   - Dự án KCN, đô thị, xây lắp (154, 155, 1567, 2412, 621..627)
   - Doanh thu & giá vốn BĐS, cho thuê đất KCN, QLDV KCN & Tòa nhà, xử lý nước thải (5112, 5113, 5117, 6322, 6323, 6327)
   - Doanh thu chưa thực hiện tiền thuê đất nhận trước (3387)
   - Đặt cọc thuê đất KCN, cọc mua căn hộ, Quỹ bảo trì 2% (3388)
   - Chi phí trích trước giá vốn đất KCN, bảo dưỡng hạ tầng KCN (335)
   - Bút toán hợp nhất phương pháp vốn chủ sở hữu Equity Method (222, 515, 635)
5. Tạo Workbook 8 sheet chuyên biệt:
Căn cứ thiết kế & chuẩn hóa:
1. Danh mục 21 công ty liên kết khối Bất động sản, Hạ tầng KCN, Xây dựng, Dịch vụ tòa nhà & VLXD từ tệp B00 - công ty liên kết.xls.
2. Checklist_GroupCoA_Ref.xlsx (Chuẩn TT99/2025/TT-BTC & Chuẩn CFS).
3. 52 nhận xét/comment từ tệp GroupCoA_HPG cmt V1.xlsx (áp dụng đồng bộ như bộ Công ty con):
   - Loại bỏ ~37 tài khoản trùng lặp và chi tiết thừa (1281 ngoại tệ, 1282/1283/1284 trùng, 1288 chi tiết, 1312 ngoại tệ, 13310030, 138 dự thu lãi, 141 tạm ứng thừa, 2293 trùng, 311/315 vay QĐ15 cũ).
   - Loại bỏ các tài khoản không thuộc phạm vi ngành BĐS & KCN (tài sản sinh học nông nghiệp 2115, 21415, 2145, 215*, 2295; vận tải biển & cảng biển 51130011, 51130012, 521*, 63230011, 63230012).
   - Bổ sung 06 tài khoản CPSXKD DD dài hạn theo yếu tố (15421001, 15422001, 15423001, 15424001, 15427001, 15428001).
   - Bổ sung dự phòng lãi cho vay dài hạn khó đòi (22930820) và 12880010, 12880020.
   - Chuẩn hóa tên các tài khoản: 12840010/20/30, 13320010, 14110010/20.
   - Chuyển nhóm 22930010, 22930020, 22930310 thành "TK Bắt buộc phải có".
   - Loại bỏ 11 tài khoản trùng lặp giữa TK Bắt buộc phải có và TK Phải chi tiết.
   - Thứ tự ưu tiên giải quyết trùng lặp nghiêm ngặt:
     TK Bắt buộc phải có > TK Hệ thống > TK Phải chi tiết > TK Thuyết minh > TK Đặc thù Công ty Liên kết (BĐS & KCN) > TK Chuẩn TT99.
4. Cấu trúc Workbook 8 sheet chuyên biệt:
   Summary, GroupCoA_LDLK, TK_Dac_Thu_LDLK, TK_Bat_Buoc, TK_Phai_Chi_Tiet, TK_He_Thong, TK_Thuyet_Minh, Danh_Sach_21_Cty_Lien_Ket.
"""

import os
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict
from collections import Counter

BASE_DIR = r"c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS"
HPG_DIR = os.path.join(BASE_DIR, "Skill-GroupCoA Generator", "Project - HPG")
B00_FILE = os.path.join(HPG_DIR, "Input", "Danh muc TKKT", "B00 - công ty liên kết.xls")
REF_FILE = os.path.join(BASE_DIR, "Skill-GroupCoA Generator", "References", "Checklist_GroupCoA_Ref.xlsx")

OUT_FILE = os.path.join(HPG_DIR, "Output", "GroupCoA_LDLK_HPG.xlsx")
SYNC_FILE = os.path.join(BASE_DIR, "Output", "GroupCoA", "GroupCoA_LDLK_HPG.xlsx")
# Output files
OUT_LATEST = os.path.join(HPG_DIR, "Output", "GroupCoA_HPG_CongTyLienKet_LATEST.xlsx")
OUT_ALIAS = os.path.join(HPG_DIR, "Output", "GroupCoA_LDLK_HPG.xlsx")
SYNC_LATEST = os.path.join(BASE_DIR, "Output", "GroupCoA", "GroupCoA_HPG_CongTyLienKet_LATEST.xlsx")
SYNC_ALIAS = os.path.join(BASE_DIR, "Output", "GroupCoA", "GroupCoA_LDLK_HPG.xlsx")

# Bảng mã TCVN3
TCVN3_MAP = {
    '\xb8': 'á', '\xb5': 'à', '\xb6': 'ả', '\xb7': 'ã', '\xb9': 'ạ',
    '\xa8': 'ă', '\xbe': 'ắ', '\xbb': 'ằ', '\xbc': 'ẳ', '\xbd': 'ẵ', '\xc6': 'ặ',
    '\xa9': 'â', '\xca': 'ấ', '\xc7': 'ầ', '\xc8': 'ẩ', '\xc9': 'ẫ', '\xcb': 'ậ',
    '\xd0': 'é', '\xcc': 'è', '\xcd': 'ẻ', '\xce': 'ẽ', '\xcf': 'ẹ',
    '\xaa': 'ê', '\xd5': 'ế', '\xd2': 'ề', '\xd3': 'ể', '\xd4': 'ễ', '\xd6': 'ệ',
    '\xdd': 'í', '\xd7': 'ì', '\xd8': 'ỉ', '\xd9': 'ĩ', '\xdc': 'ị',
    '\xdf': 'ó', '\xde': 'ò', '\xe1': 'ỏ', '\xe2': 'õ', '\xe0': 'ọ',
    '\xab': 'ô', '\xe9': 'ố', '\xe5': 'ồ', '\xe6': 'ổ', '\xe7': 'ỗ', '\xe8': 'ộ',
    '\xac': 'ơ', '\xee': 'ớ', '\xea': 'ờ', '\xeb': 'ở', '\xec': 'ỡ', '\xed': 'ợ',
    '\xf3': 'ú', '\xef': 'ù', '\xf1': 'ủ', '\xf2': 'ũ', '\xf4': 'ụ',
    '\xad': 'ư', '\xf9': 'ứ', '\xf5': 'ừ', '\xf6': 'ử', '\xf7': 'ữ', '\xf8': 'ự',
    '\xfd': 'ý', '\xfa': 'ỳ', '\xfb': 'ỷ', '\xfc': 'ỹ', '\xfe': 'ỵ',
    '\xae': 'đ', '\xa7': 'Đ',
    'Ò': 'ề', 'Ö': 'ệ', 'Æ': 'ặ', '«': 'ô', '¨': 'ă', 'ß': 'ó', 'ö': 'ử',
    '©': 'â', 'µ': 'à', '®': 'đ', '§': 'Đ', 'Ó': 'ể', 'Ç': 'ầ',
    'ø': 'ứ', '¸': 'á', '¾': 'ắ', '¹': 'ạ', 'æ': 'ổ', 'Õ': 'ế', 'ô': 'ộ',
    'Ý': 'í', '÷': 'ữ', 'å': 'ộ', 'é': 'ớ', 'ª': 'ê', '¬': 'ơ', 'Ì': 'è',
    'ê': 'ợ', 'è': 'ỡ', 'ã': 'ó', 'ä': 'ố', 'á': 'ồ', 'Í': 'ẻ', 'Î': 'ẽ',
    'Ï': 'é', 'Ð': 'ẹ', '×': 'ì', 'Ø': 'ỉ', 'Ù': 'ĩ', 'Ú': 'í', 'Û': 'ị',
    'Ü': 'ò', 'Þ': 'õ', 'à': 'ọ', 'ë': 'ù', 'ì': 'ủ', 'í': 'ũ',
    'î': 'ú', 'ï': 'ụ', 'ñ': 'ử', 'ð': 'ừ', 'ó': 'ứ', 'ò': 'ữ', 'õ': 'ớ',
    'ö': 'ử', '÷': 'ữ', 'ø': 'ứ', 'ù': 'ỵ', 'ú': 'ừ', 'û': 'ữ', 'ü': 'ự',
    'ý': 'ý', 'þ': 'ỳ', 'ÿ': 'ỷ'
}
def decode_tcvn3(s):
    if not isinstance(s, str):
        return str(s) if s is not None else ''
    return ''.join(TCVN3_MAP.get(c, c) for c in s).strip()

def run():
    print("=== BẮT ĐẦU TẠO GROUP CoA CHO CÁC CÔNG TY LIÊN KẾT (B00) HPG ===")
    print("=== BẮT ĐẦU TẠO GROUP CoA CÔNG TY LIÊN KẾT (B00) HPG CHUẨN HÓA ===")
    
    # 1. ĐỌC CHECKLIST_GROUPCOA_REF
    # -------------------------------------------------------------------------
    # 1. ĐỌC DỮ LIỆU TỪ CHECKLIST_GROUPCOA_REF.XLSX
    # -------------------------------------------------------------------------
    print(f"Đọc dữ liệu chuẩn từ: {REF_FILE}")
    wb_ref = openpyxl.load_workbook(REF_FILE, data_only=True)
    all_accounts = {}
    
    # a. Đọc 605 TK GroupCoA_Ref
    ws_ref = wb_ref['GroupCoA_Ref']
    all_accounts = {}
    for r in range(2, ws_ref.max_row + 1):
        c = str(ws_ref.cell(r, 1).value or '').strip()
        if c:
            all_accounts[c] = {
                'code': c,
                'name': str(ws_ref.cell(r, 2).value or '').strip(),
                'type': 'TK Chuẩn TT99',
                'attr': str(ws_ref.cell(r, 3).value or '').strip(),
                'dr_cr': str(ws_ref.cell(r, 4).value or '').strip().replace('\u200b', ''),
                'off_bs': str(ws_ref.cell(r, 5).value or 'False').strip(),
                'active': str(ws_ref.cell(r, 6).value or 'True').strip(),
                'valid_from': str(ws_ref.cell(r, 7).value or '01/01/2025').strip(),
                'note': 'Hệ thống tài khoản chuẩn Thông tư 99/2025/TT-BTC'
            }
    print(f"Đã nạp {len(all_accounts)} tài khoản chuẩn TT99 từ GroupCoA_Ref")
    print(f"  - Đã nạp {len(all_accounts)} tài khoản chuẩn TT99")
    
    # b. Đọc TK Hệ thống (18 TK)
    # b. Đọc TK Hệ thống
    ws_ht = wb_ref['TK Hệ thống']
    for r in range(2, ws_ht.max_row + 1):
        c = str(ws_ht.cell(r, 1).value or '').strip()
        if c:
            if c not in all_accounts:
                all_accounts[c] = {
                    'code': c,
                    'name': str(ws_ht.cell(r, 2).value or '').strip(),
                    'type': 'TK Hệ thống',
                    'attr': str(ws_ht.cell(r, 3).value or '').strip(),
                    'dr_cr': str(ws_ht.cell(r, 4).value or '').strip().replace('\u200b', ''),
                    'off_bs': str(ws_ht.cell(r, 5).value or 'False').strip(),
                    'active': str(ws_ht.cell(r, 6).value or 'True').strip(),
                    'valid_from': str(ws_ht.cell(r, 7).value or '01/01/2025').strip(),
                    'note': 'Tài khoản hệ thống CFS phục vụ hợp nhất tự động'
                }
            else:
                all_accounts[c]['type'] = 'TK Hệ thống'
                all_accounts[c]['note'] = 'Tài khoản hệ thống CFS phục vụ hợp nhất tự động'
                
    # c. Đọc TK Bắt buộc phải có (48 TK)
    # c. Đọc TK Bắt buộc phải có
    ws_bb = wb_ref['TK Bắt buộc phải có']
    for r in range(2, ws_bb.max_row + 1):
        c = str(ws_bb.cell(r, 1).value or '').strip()
        n = str(ws_bb.cell(r, 2).value or '').strip()
        if c:
            if c in all_accounts:
                all_accounts[c]['type'] = 'TK Bắt buộc phải có'
                all_accounts[c]['name'] = n
                all_accounts[c]['note'] = 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'
            else:
                attr = 'A' if c[0] in ['1', '2'] else ('L' if c[0] == '3' else ('E' if c[0] == '4' else ('R' if c[0] in ['5', '7'] else 'Exp')))
                dr_cr = 'Cr' if (c[0] in ['3', '4'] or c.startswith('214') or c.startswith('229') or c[0] in ['5', '7']) else 'Dr'
                all_accounts[c] = {
                    'code': c, 'name': n, 'type': 'TK Bắt buộc phải có', 'attr': attr, 'dr_cr': dr_cr,
                    'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
                    'note': 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'
                }
                
    # d. Đọc TK Phải chi tiết (34 TK)
    # LOẠI BỎ 11 TK TRÙNG VỚI TK BẮT BUỘC
    # d. Đọc TK Phải chi tiết (loại 11 mã trùng với Bắt buộc)
    OVERLAP_11 = {
        '12810010', '12810020', '12810030',
        '13110010', '13110020', '13120010', '13120020',
        '33110010', '33110020', '33120010', '33120020'
    }
    ws_ct = wb_ref['TK Phải chi tiết']
    for r in range(2, ws_ct.max_row + 1):
        c = str(ws_ct.cell(r, 1).value or '').strip()
        n = str(ws_ct.cell(r, 2).value or '').strip()
        if c and c not in OVERLAP_11:
            if c in all_accounts and all_accounts[c]['type'] not in ['TK Bắt buộc phải có', 'TK Hệ thống']:
                all_accounts[c]['type'] = 'TK Phải chi tiết'
                all_accounts[c]['name'] = n
                all_accounts[c]['note'] = 'Bắt buộc mở tiểu khoản chi tiết trên PMKT đơn vị'
            elif c not in all_accounts:
                attr = 'A' if c[0] in ['1', '2'] else ('L' if c[0] == '3' else ('E' if c[0] == '4' else ('R' if c[0] in ['5', '7'] else 'Exp')))
                dr_cr = 'Cr' if (c[0] in ['3', '4'] or c.startswith('214') or c.startswith('229') or c[0] in ['5', '7']) else 'Dr'
                all_accounts[c] = {
                    'code': c, 'name': n, 'type': 'TK Phải chi tiết', 'attr': attr, 'dr_cr': dr_cr,
                    'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
                    'note': 'Bắt buộc mở tiểu khoản chi tiết trên PMKT đơn vị'
                }
                
    # Chuẩn hóa 1411 (Tạm ứng ngắn hạn & dài hạn)
    if '14110010' in all_accounts:
        all_accounts['14110010']['name'] = 'Tạm ứng ngắn hạn'
        all_accounts['14110010']['type'] = 'TK Phải chi tiết'
    if '14110020' in all_accounts:
        all_accounts['14110020']['name'] = 'Tạm ứng dài hạn'
        all_accounts['14110020']['type'] = 'TK Phải chi tiết'
    # Đầu tư nắm giữ đến ngày đáo hạn khác 1288
    all_accounts['12880010'] = {
        'code': '12880010', 'name': 'Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn khác (kỳ hạn còn lại <= 12 tháng)',
        'type': 'TK Phải chi tiết', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
        'valid_from': '01/01/2025', 'note': 'Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn khác'
    }
    all_accounts['12880020'] = {
        'code': '12880020', 'name': 'Đầu tư nắm giữ đến ngày đáo hạn dài hạn khác (kỳ hạn còn lại > 12 tháng)',
        'type': 'TK Phải chi tiết', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
        'valid_from': '01/01/2025', 'note': 'Đầu tư nắm giữ đến ngày đáo hạn dài hạn khác'
    }

    # 2. ĐỌC DỮ LIỆU TỪ TỆP B00 - CÔNG TY LIÊN KẾT.XLS
    print(f"Đọc dữ liệu 21 công ty liên kết từ: {B00_FILE}")
    with open(B00_FILE, 'rb') as f:
        bio = io.BytesIO(f.read())
    wb_b00 = openpyxl.load_workbook(bio, data_only=True)
    
    # Đọc danh sách 21 công ty từ sheet 'TH công ty'
    ws_th = wb_b00['TH công ty']
    companies_b00 = []
    for r in range(4, 25):
        stt = ws_th.cell(r, 1).value
        cap_do = str(ws_th.cell(r, 2).value or '').strip()
        c_name = str(ws_th.cell(r, 3).value or '').strip()
        if c_name and c_name != 'Cộng':
            companies_b00.append({
                'stt': stt,
                'cap_do': cap_do,
                'name': c_name,
                'code_tag': str(ws_th.cell(r, 4).value or '').strip()
            })
            
    # Ánh xạ tên sheet tương ứng cho từng công ty
    sheet_mapping = {
        1: 'BĐS HP', 2: 'BĐS Sàigòn', 3: 'BĐS Hà Nội', 4: 'Phú Thọ', 5: 'TP Mới',
        6: 'Đô thị', 7: 'Hạ tầng HY', 8: 'Lý thường kiệt', 9: 'KCN Số 6', 10: 'Hoàng diệu',
        11: 'Thanh miện', 12: 'GGVN', 13: 'DVHN', 14: 'Bảo vệ', 15: 'KDDV',
        16: 'Hoà mạc', 17: 'Đồng phúc', 18: 'Yên Mỹ', 19: 'Thăng Long', 20: 'Hưng Long',
        21: 'Vật liệu'
    }
    
    for comp in companies_b00:
        stt = comp['stt']
        sname = sheet_mapping.get(stt, '')
        comp['sheet_name'] = sname
        if sname in wb_b00.sheetnames:
            ws_c = wb_b00[sname]
            comp['row_count'] = ws_c.max_row
            # đếm số tk
            cnt = 0
            for r in range(1, ws_c.max_row + 1):
                v1 = str(ws_c.cell(r, 1).value or '').strip()
                v2 = str(ws_c.cell(r, 2).value or '').strip()
                v3 = str(ws_c.cell(r, 3).value or '').strip()
                if (v1 and v1[0].isdigit()) or (v2 and v2[0].isdigit()) or (v3 and v3[0].isdigit()):
                    cnt += 1
            comp['account_count'] = cnt
        else:
            comp['row_count'] = 0
            comp['account_count'] = 0
            
    print(f"Đã lập danh mục {len(companies_b00)} công ty liên kết nhóm BĐS, KCN, Xây dựng, Dịch vụ.")

    # 3. BỔ SUNG CÁC TÀI KHOẢN ĐẶC THÙ KHỐI BẤT ĐỘNG SẢN & HẠ TẦNG KCN (B00)
    # -------------------------------------------------------------------------
    # 2. BỔ SUNG CÁC TÀI KHOẢN ĐẶC THÙ KHỐI BẤT ĐỘNG SẢN & KCN (B00)
    # -------------------------------------------------------------------------
    SPECIAL_LDLK_ACCOUNTS = [
        # Nhóm 154: Chi phí SXKD dở dang BĐS, KCN, Xây lắp, Dịch vụ
        ("15410010", "Chi phí sản xuất, kinh doanh dở dang chung", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Chi phí SXKD dở dang chung"),
        ("15410210", "Chi phí SXKD dở dang - Dự án BĐS Đô thị, Nhà ở và Chung cư", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Khối BĐS Đô thị (BĐS HP, BĐS Sài Gòn, BĐS Hà Nội, TP Mới, Đô thị)"),
        ("15410220", "Chi phí SXKD dở dang - Dự án Hạ tầng Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Khối Hạ tầng KCN (Hạ tầng HY, Hòa Mạc, Yên Mỹ, Đồng Phúc, KCN 6, Hoàng Diệu...)"),
        ("15410230", "Chi phí SXKD dở dang - Hợp đồng thi công Xây lắp công trình", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Khối Xây lắp hạ tầng (Thăng Long, Hưng Long)"),
        ("15410240", "Chi phí SXKD dở dang - Dịch vụ Quản lý vận hành Tòa nhà & KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Khối Quản lý Dịch vụ (DVHN, Golden Gain, KDDV, Bảo vệ Hà Nội)"),
        ("15410250", "Chi phí SXKD dở dang - Sản xuất Vật liệu xây dựng", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Công ty CP Chế biến và SX Vật liệu Xây dựng Hòa Phát"),
        ("15420210", "Chi phí SXKD dở dang dài hạn - Dự án BĐS và Hạ tầng KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Chi phí SXKD dở dang dài hạn các dự án quy mô lớn"),

        # Nhóm 155 & 156: Thành phẩm BĐS và Hàng hóa BĐS
        ("15510210", "Thành phẩm Bất động sản (Căn hộ, nhà ở hoàn thiện)", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Căn hộ, nhà liền kề, biệt thự đã hoàn thành chờ bàn giao"),
        ("15510220", "Thành phẩm Đất nền hạ tầng KCN hoàn thiện", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Đất KCN hoàn thiện hạ tầng sẵn sàng cho thuê (Phố Nối A, Yên Mỹ, Hòa Mạc...)"),
        ("15510230", "Thành phẩm Nước sạch và Điện năng Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Nhà máy nước sạch và trạm điện KCN phục vụ khách thuê"),
        ("15510240", "Thành phẩm Vật liệu xây dựng và cấu kiện", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Vật liệu xây dựng, gạch, bê tông thương phẩm"),
        ("15670010", "Hàng hóa bất động sản", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Bất động sản mua về để bán theo chuẩn TT99/2025/TT-BTC"),

        # Nhóm 217 & 2147: Bất động sản đầu tư
        ("21710010", "Bất động sản đầu tư - Nhà xưởng, kho bãi KCN cho thuê", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Kho xưởng tiêu chuẩn cho thuê tại các KCN"),
        ("21720010", "Bất động sản đầu tư - Tòa nhà văn phòng cho thuê", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Văn phòng cho thuê tại Hà Nội, TP.HCM và các tỉnh"),
        ("21730010", "Bất động sản đầu tư - Mặt bằng thương mại và Tầng hầm", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Mặt bằng thương mại khối đế chung cư và diện tích trông giữ xe"),
        ("21780010", "Bất động sản đầu tư khác", "TK Chuẩn TT99", "A", "Dr", "False", "True", "01/01/2025", "Bất động sản đầu tư khác theo TT99"),
        ("21470010", "Hao mòn bất động sản đầu tư", "TK Chuẩn TT99", "A", "Cr", "False", "True", "01/01/2025", "Khấu hao lũy kế BĐS đầu tư cho thuê"),

        # Nhóm 241: Xây dựng cơ bản dở dang
        ("24120210", "XDCB dở dang - Dự án Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Đền bù GPMB và thi công hạ tầng KCN (Hưng Yên, Bắc Ninh, Hà Nam...)"),
        ("24120220", "XDCB dở dang - Dự án Khu đô thị và Nhà ở", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "A", "Dr", "False", "True", "01/01/2025", "Chi phí đầu tư các dự án khu đô thị và nhà ở cao tầng"),

        # Nhóm 335: Chi phí phải trả trích trước
        ("33530010", "Chi phí trích trước giá vốn đất KCN đã ghi nhận doanh thu", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Trích trước giá vốn hạ tầng KCN tương ứng DT đất cho thuê"),
        ("33540010", "Chi phí trích trước duy tu, bảo dưỡng hạ tầng KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Chi phí bảo dưỡng định kỳ đường giao thông, hệ thống thoát nước KCN"),
        ("33550010", "Chi phí trích trước bảo hành công trình xây dựng", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Trích trước nghĩa vụ bảo hành nhà ở, công trình xây lắp"),
        ("33580010", "Chi phí lãi vay phải trả trích trước", "TK Chuẩn TT99", "L", "Cr", "False", "True", "01/01/2025", "Lãi vay dự án trích trước chưa đến kỳ thanh toán"),

        # Nhóm 338: Doanh thu chưa thực hiện và đặt cọc BĐS
        ("33870010", "Doanh thu chưa thực hiện ngắn hạn", "TK Chuẩn TT99", "L", "Cr", "False", "True", "01/01/2025", "Tiền thuê đất KCN, thuê văn phòng nhận trước phân bổ trong 12 tháng"),
        ("33870020", "Doanh thu chưa thực hiện dài hạn - Tiền thuê đất KCN nhận trước", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Tiền thuê đất KCN thu trước 30-50 năm phân bổ dần theo thời gian thuê"),
        ("33880010", "Phải trả về tiền đặt cọc giữ chỗ, thuê đất KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Tiền cọc giữ chỗ và ký hợp đồng nguyên tắc thuê đất KCN"),
        ("33880020", "Phải trả về tiền đặt cọc mua căn hộ, nhà ở dự án BĐS", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Tiền cọc mua căn hộ chung cư, nhà liền kề"),
        ("33880030", "Quỹ bảo trì 2% nhà chung cư chờ bàn giao BQT", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "2% kinh phí bảo trì phần sở hữu chung nhà chung cư thu hộ cư dân"),

        # Nhóm 352: Dự phòng phải trả
        ("35210010", "Dự phòng bảo hành công trình xây dựng", "TK Chuẩn TT99", "L", "Cr", "False", "True", "01/01/2025", "Dự phòng bảo hành công trình xây dựng theo hợp đồng"),
        ("35220010", "Dự phòng bảo hành hạ tầng KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "L", "Cr", "False", "True", "01/01/2025", "Dự phòng bảo hành cơ sở hạ tầng bàn giao cho khách thuê"),

        # Nhóm 511: Doanh thu bán hàng và cung cấp dịch vụ BĐS & KCN
        ("51120010", "Doanh thu chuyển nhượng BĐS, bán căn hộ và nhà ở", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Doanh thu bàn giao căn hộ, nhà ở dự án đô thị"),
        ("51120020", "Doanh thu cho thuê đất Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Doanh thu cho thuê đất hạ tầng KCN"),
        ("51130010", "Doanh thu dịch vụ Quản lý vận hành Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Phí dịch vụ sử dụng hạ tầng KCN thu hàng năm"),
        ("51130020", "Doanh thu dịch vụ Xử lý nước thải Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Phí xử lý nước thải trạm xử lý KCN thu từ doanh nghiệp"),
        ("51130030", "Doanh thu dịch vụ Cung cấp Điện và Nước sạch KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Doanh thu bán điện và cấp nước sạch công nghiệp"),
        ("51130040", "Doanh thu dịch vụ Quản lý Tòa nhà, Trông xe, Vệ sinh & Bảo vệ", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Dịch vụ quản lý chung cư, trông giữ xe, bảo vệ tòa nhà"),
        ("51130050", "Doanh thu Hoạt động Thi công Xây lắp Công trình", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "R", "Cr", "False", "True", "01/01/2025", "Doanh thu hợp đồng xây dựng, thi công dân dụng & công nghiệp"),
        ("51170010", "Doanh thu Kinh doanh Bất động sản đầu tư (Cho thuê kho xưởng, VP)", "TK Chuẩn TT99", "R", "Cr", "False", "True", "01/01/2025", "Doanh thu cho thuê BĐSĐT theo TT99"),

        # Nhóm 621, 622, 623, 627: Chi phí thi công xây lắp
        ("62110010", "Chi phí nguyên vật liệu trực tiếp thi công xây lắp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Chi phí sắt, thép, xi măng, đá, cát công trường xây dựng"),
        ("62210010", "Chi phí nhân công trực tiếp thi công xây lắp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Lương thợ xây dựng, thợ cơ giới trực tiếp thi công"),
        ("62310010", "Chi phí sử dụng máy thi công", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Nhiên liệu, khấu hao, sửa chữa máy đào, cẩu, lu, trạm trộn"),
        ("62710010", "Chi phí sản xuất chung ban chỉ huy công trường", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Lương kỹ sư, lán trại, bảo hộ lao động, dịch vụ mua ngoài"),

        # Nhóm 632: Giá vốn hàng bán và dịch vụ BĐS & KCN
        ("63220010", "Giá vốn Bất động sản chuyển nhượng, bán căn hộ và nhà ở", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Giá vốn căn hộ, nhà liền kề bàn giao cho khách hàng"),
        ("63220020", "Giá vốn cho thuê đất Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Giá vốn đất hạ tầng KCN tương ứng phần diện tích cho thuê"),
        ("63230010", "Giá vốn dịch vụ Quản lý vận hành Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Chi phí nhân sự, bảo trì hạ tầng, cây xanh KCN"),
        ("63230020", "Giá vốn dịch vụ Xử lý nước thải Khu công nghiệp", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Hóa chất, điện năng, nhân công trạm xử lý nước thải"),
        ("63230030", "Giá vốn dịch vụ Cung cấp Điện và Nước sạch KCN", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Chi phí mua điện, khai thác và xử lý nước sạch cấp cho KCN"),
        ("63230040", "Giá vốn dịch vụ Quản lý Tòa nhà, Trông xe, Vệ sinh & Bảo vệ", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Chi phí lương bảo vệ, vệ sinh, chi phí quản lý vận hành tòa nhà"),
        ("63230050", "Giá vốn Hoạt động Thi công Xây lắp Công trình", "TK Đặc thù Công ty Liên kết (BĐS & KCN)", "Exp", "Dr", "False", "True", "01/01/2025", "Giá vốn công trình xây dựng nghiệm thu theo giai đoạn"),
        ("63270010", "Giá vốn Kinh doanh Bất động sản đầu tư (Cho thuê kho xưởng, VP)", "TK Chuẩn TT99", "Exp", "Dr", "False", "True", "01/01/2025", "Khấu hao BĐSĐT, chi phí quản lý vận hành kho xưởng cho thuê"),

        # Nhóm Hệ thống & Phương pháp vốn chủ sở hữu (Equity Method)
        ("22210010", "Đầu tư vào công ty liên kết", "TK Hệ thống", "A", "Dr", "False", "True", "01/01/2025", "Theo dõi giá trị khoản đầu tư vào công ty liên kết theo TT99"),
        ("51510030", "Phần lãi trong công ty liên doanh, liên kết", "TK Hệ thống", "R", "Cr", "False", "True", "01/01/2025", "Ghi nhận phần lãi theo phương pháp vốn chủ sở hữu (Equity Method)"),
        ("63510030", "Phần lỗ trong công ty liên doanh, liên kết", "TK Hệ thống", "Exp", "Dr", "False", "True", "01/01/2025", "Ghi nhận phần lỗ theo phương pháp vốn chủ sở hữu (Equity Method)"),
        ("99990010", "Tài khoản đối ứng kỹ thuật đổ số dư đầu kỳ", "TK Hệ thống", "E", "", "True", "True", "01/01/2025", "Tài khoản kỹ thuật ERP/CFS"),
        ("99000010", "Chỉ tiêu thống kê hoạt động kinh doanh ngoài bảng", "TK Hệ thống", "E", "", "True", "True", "01/01/2025", "Thống kê chỉ tiêu ngoài bảng phục vụ phân tích quản trị")
    ]
    
    for item in SPECIAL_LDLK_ACCOUNTS:
        code, name, loai, attr, dr_cr, off_bs, active, valid_from, note = item
        all_accounts[code] = {
            'code': code,
            'name': name,
            'type': loai,
            'attr': attr,
            'dr_cr': dr_cr,
            'off_bs': off_bs,
            'active': active,
            'valid_from': valid_from,
            'note': note
            'code': code, 'name': name, 'type': loai, 'attr': attr, 'dr_cr': dr_cr,
            'off_bs': off_bs, 'active': active, 'valid_from': valid_from, 'note': note
        }
        
    print(f"  - Đã nạp {len(SPECIAL_LDLK_ACCOUNTS)} tài khoản đặc thù BĐS & KCN")

    # -------------------------------------------------------------------------
    # 3. LOẠI BỎ TÀI KHOẢN TRÙNG LẶP & KHÔNG THUỘC NGÀNH LIÊN KẾT THEO COMMENTS
    # -------------------------------------------------------------------------
    ACCOUNTS_TO_DELETE = {
        # 1281 ngoại tệ trùng (6 TK) -> Giữ 12810010, 12810020, 12810030
        '12810011', '12810012', '12810013',
        '12810021', '12810022', '12810023',
        # 1282 trái phiếu thừa (2 TK) -> Giữ 12820010, 12820020
        '12820011', '12820012',
        # 1283 cho vay thừa (2 TK) -> Giữ 12830010, 12830020
        '12830011', '12830012',
        # 1284 dự thu lãi thừa (4 TK) -> Giữ 12840010, 12840020, 12840030
        '12840011', '12840012', '12840013', '12840014',
        # 1288 chi tiết kỳ hạn nhỏ thừa (3 TK) -> Chuẩn hóa 12880010 (ngắn) & 12880020 (dài)
        '12880011', '12880012', '12880013',
        # 1312 chi tiết ngoại tệ thừa (4 TK) -> Giữ 13120010, 13120020
        '13120011', '13120016', '13122011', '13122016',
        # 13310030 trùng với 13320010 (1 TK)
        '13310030',
        # 138 dự thu lãi & trùng (8 TK) -> Đã có tại nhóm 1284
        '13830011', '13830012', '13830013', '13830014', '13830021',
        '13880013', '13880014', '13880090',
        # 141 tạm ứng thừa (2 TK) -> Giữ 14110010 (ngắn), 14110020 (dài)
        '14111001', '14111020',
        # 144 cầm cố thừa (1 TK) -> Đã chuyển 244
        '14410010',
        # 2293 trùng lặp (3 TK) -> Giữ 22930010, 22930020, 22930310
        '22930110', '22930210', '22931121',
        # 311 & 315 vay theo QĐ15 cũ (4 TK) -> Chuyển nhóm 341
        '31110010', '31120010', '31510010', '31510020',
        # Tài sản sinh học & súc vật giống nông nghiệp (Khối Nông nghiệp - không thuộc B00)
        '21150010', '21415010', '21450010', '21511001', '21512101', '21512201', '21520001', '22950010',
        # Vận tải biển & cảng biển (Khối Vận tải biển & Cảng biển G6A, G3F, G8B - không thuộc B00)
        '33870120', '33870220', '51130011', '51130012',
        '52110003', '52110004', '52120003', '52120004', '52130003', '52130004',
        '63230011', '63230012'
    }
    deleted_cnt = 0
    for c in ACCOUNTS_TO_DELETE:
        if c in all_accounts:
            del all_accounts[c]
            deleted_cnt += 1
    print(f"  - Đã loại bỏ {deleted_cnt} tài khoản trùng lặp & ngoài ngành B00 theo comments")

    # -------------------------------------------------------------------------
    # 4. BỔ SUNG CÁC TÀI KHOẢN CÒN THIẾU
    # -------------------------------------------------------------------------
    ACCOUNTS_TO_ADD = [
        # Trọn bộ 06 tài khoản CPSXKD DD dài hạn theo yếu tố (Nhóm 1542)
        {
            'code': '15421001', 'name': 'CPSXKD DD dài hạn - Chi phí Nhân viên',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố nhân viên'
        },
        {
            'code': '15422001', 'name': 'CPSXKD DD dài hạn - Chi phí Nguyên vật liệu',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố nguyên vật liệu'
        },
        {
            'code': '15423001', 'name': 'CPSXKD DD dài hạn - Chi phí Dụng cụ, công cụ',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố dụng cụ, công cụ'
        },
        {
            'code': '15424001', 'name': 'CPSXKD DD dài hạn - Chi phí Khấu hao TSCĐ',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố khấu hao'
        },
        {
            'code': '15427001', 'name': 'CPSXKD DD dài hạn - Chi phí Dịch vụ mua ngoài',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố dịch vụ mua ngoài'
        },
        {
            'code': '15428001', 'name': 'CPSXKD DD dài hạn - Chi phí Bằng tiền khác',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Chi phí SXKD dở dang dài hạn theo yếu tố bằng tiền khác'
        },
        # 1288 chuẩn hóa ngắn hạn & dài hạn
        {
            'code': '12880010', 'name': 'Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn khác (kỳ hạn còn lại <= 12 tháng)',
            'type': 'TK Phải chi tiết', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Đầu tư nắm giữ đến ngày đáo hạn ngắn hạn khác'
        },
        {
            'code': '12880020', 'name': 'Đầu tư nắm giữ đến ngày đáo hạn dài hạn khác (kỳ hạn còn lại > 12 tháng)',
            'type': 'TK Phải chi tiết', 'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Đầu tư nắm giữ đến ngày đáo hạn dài hạn khác'
        },
        # Dự phòng lãi cho vay dài hạn khó đòi
        {
            'code': '22930820', 'name': 'Dự phòng lãi cho vay dài hạn khó đòi',
            'type': 'TK Chuẩn TT99', 'attr': 'A', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True',
            'valid_from': '01/01/2025', 'note': 'Dự phòng lãi cho vay dài hạn theo chuẩn TT99'
        }
    ]
    for acc in ACCOUNTS_TO_ADD:
        all_accounts[acc['code']] = acc
    print(f"  - Đã bổ sung {len(ACCOUNTS_TO_ADD)} tài khoản (bao gồm 06 TK CPSXKD DD dài hạn 1542 và 22930820)")

    # -------------------------------------------------------------------------
    # 5. CHUẨN HÓA TÊN, PHÂN LOẠI & THỨ TỰ ƯU TIÊN
    # -------------------------------------------------------------------------
    # Chuẩn hóa tên 1284
    if '12840010' in all_accounts:
        all_accounts['12840010']['name'] = 'Dự thu lãi tiền gửi, tiền cho vay ngắn hạn (gốc <= 3 tháng)'
    if '12840020' in all_accounts:
        all_accounts['12840020']['name'] = 'Dự thu lãi tiền gửi, tiền cho vay ngắn hạn (kỳ hạn còn lại <= 12 tháng)'
    if '12840030' in all_accounts:
        all_accounts['12840030']['name'] = 'Dự thu lãi tiền gửi, tiền cho vay dài hạn (kỳ hạn còn lại > 12 tháng)'
    # Chuẩn hóa 13320010
    if '13320010' in all_accounts:
        all_accounts['13320010']['name'] = 'Thuế GTGT được khấu trừ của TSCĐ và hoạt động đầu tư'
    # Chuẩn hóa 1411 (Tạm ứng ngắn & dài hạn)
    if '14110010' in all_accounts:
        all_accounts['14110010']['name'] = 'Tạm ứng ngắn hạn'
        all_accounts['14110010']['type'] = 'TK Phải chi tiết'
    if '14110020' in all_accounts:
        all_accounts['14110020']['name'] = 'Tạm ứng dài hạn'
        all_accounts['14110020']['type'] = 'TK Phải chi tiết'
    # Chuyển nhóm 2293 sang TK Bắt buộc phải có
    for c_2293 in ['22930010', '22930020', '22930310']:
        if c_2293 in all_accounts:
            all_accounts[c_2293]['type'] = 'TK Bắt buộc phải có'
            all_accounts[c_2293]['note'] = 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'

    # Phân loại TK Thuyết minh cho BĐS & KCN
    specific_tm_prefixes = [
        '242100', '242200', '138100', '352110', '352210', 
        '641100', '641200', '641300', '641400', '641500', '641700', '641800', 
        '642100', '642200', '642300', '642400', '642500', '642600', '642700', '642800',
        '811600', '811700', '229100', '229200', '229400'
    ]
    for c, acc in all_accounts.items():
        if acc['type'] == 'TK Chuẩn TT99':
            for pref in specific_tm_prefixes:
                if c.startswith(pref):
                    acc['type'] = 'TK Thuyết minh'
                    acc['note'] = 'TK phục vụ lập Thuyết minh BCTC tự động theo biểu mẫu CFS'
                    break
                    
    # Loại bỏ các tài khoản vay QĐ15 cũ (311, 315) và tài khoản thừa nếu có
    CODES_TO_REMOVE = {'31110010', '31120010', '31510010', '31510020', '14410010', '13310030'}
    for c in CODES_TO_REMOVE:
        if c in all_accounts:
            del all_accounts[c]
            

    sorted_codes = sorted(all_accounts.keys())
    print(f"TỔNG SỐ TÀI KHOẢN GROUP COA LIÊN KẾT (B00): {len(sorted_codes)} TK")
    
    print(f"  -> TỔNG SỐ TÀI KHOẢN GROUP COA LIÊN KẾT (B00) SAU CHUẨN HÓA: {len(sorted_codes)} TK")

    type_counts = Counter(all_accounts[c]['type'] for c in sorted_codes)
    for t_name, cnt in type_counts.most_common():
        print(f"  - {t_name}: {cnt} TK ({cnt/len(sorted_codes)*100:.1f}%)")
        
    # 4. KHỞI TẠO VÀ ĐỊNH DẠNG WORKBOOK
        print(f"     - {t_name}: {cnt} TK ({cnt/len(sorted_codes)*100:.1f}%)")

    # -------------------------------------------------------------------------
    # 6. ĐỌC DANH MỤC 21 CÔNG TY TỪ B00 - CÔNG TY LIÊN KẾT.XLS
    # -------------------------------------------------------------------------
    print(f"Đọc dữ liệu 21 công ty liên kết từ: {B00_FILE}")
    with open(B00_FILE, 'rb') as f:
        bio = io.BytesIO(f.read())
    wb_b00 = openpyxl.load_workbook(bio, data_only=True)
    ws_th = wb_b00['TH công ty']
    companies_b00 = []
    for r in range(4, 25):
        stt = ws_th.cell(r, 1).value
        cap_do = str(ws_th.cell(r, 2).value or '').strip()
        c_name = str(ws_th.cell(r, 3).value or '').strip()
        if c_name and c_name != 'Cộng':
            companies_b00.append({
                'stt': stt,
                'cap_do': cap_do,
                'name': c_name,
                'code_tag': str(ws_th.cell(r, 4).value or '').strip()
            })
            
    sheet_mapping = {
        1: 'BĐS HP', 2: 'BĐS Sàigòn', 3: 'BĐS Hà Nội', 4: 'Phú Thọ', 5: 'TP Mới',
        6: 'Đô thị', 7: 'Hạ tầng HY', 8: 'Lý thường kiệt', 9: 'KCN Số 6', 10: 'Hoàng diệu',
        11: 'Thanh miện', 12: 'GGVN', 13: 'DVHN', 14: 'Bảo vệ', 15: 'KDDV',
        16: 'Hoà mạc', 17: 'Đồng phúc', 18: 'Yên Mỹ', 19: 'Thăng Long', 20: 'Hưng Long',
        21: 'Vật liệu'
    }
    for comp in companies_b00:
        stt = comp['stt']
        sname = sheet_mapping.get(stt, '')
        comp['sheet_name'] = sname
        if sname in wb_b00.sheetnames:
            ws_c = wb_b00[sname]
            comp['row_count'] = ws_c.max_row
            cnt = 0
            for r in range(1, ws_c.max_row + 1):
                v1 = str(ws_c.cell(r, 1).value or '').strip()
                v2 = str(ws_c.cell(r, 2).value or '').strip()
                v3 = str(ws_c.cell(r, 3).value or '').strip()
                if (v1 and v1[0].isdigit()) or (v2 and v2[0].isdigit()) or (v3 and v3[0].isdigit()):
                    cnt += 1
            comp['account_count'] = cnt
        else:
            comp['row_count'] = 0
            comp['account_count'] = 0

    # -------------------------------------------------------------------------
    # 7. KHỞI TẠO VÀ FORMAT WORKBOOK 8 SHEET CHUYÊN BIỆT
    # -------------------------------------------------------------------------
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    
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
    

    def style_loai_tk(cell, loai):
        if loai == 'TK Bắt buộc phải có': cell.fill = fill_bat_buoc; cell.font = font_bat_buoc
        elif loai == 'TK Hệ thống': cell.fill = fill_he_thong; cell.font = font_he_thong
        elif loai == 'TK Phải chi tiết': cell.fill = fill_chi_tiet; cell.font = font_chi_tiet
        elif loai == 'TK Đặc thù Công ty Liên kết (BĐS & KCN)': cell.fill = fill_dac_thu; cell.font = font_dac_thu
        elif loai == 'TK Thuyết minh': cell.fill = fill_thuyet_minh; cell.font = font_thuyet_minh
        else: cell.fill = fill_tt99; cell.font = font_tt99

    # =========================================================================
    # SHEET 1: Summary (Executive Dashboard)
    # =========================================================================
    ws_sum = wb_out.create_sheet('Summary')
    ws_sum.views.sheetView[0].showGridLines = True
    
    ws_sum.merge_cells('B2:G2')
    c_title = ws_sum.cell(2, 2, 'TẬP ĐOÀN HÒA PHÁT — GROUP CoA DÀNH CHO CÔNG TY LIÊN DOANH, LIÊN KẾT (B00)')
    c_title.font = title_font; c_title.alignment = align_left
    
    ws_sum.merge_cells('B3:G3')
    c_sub = ws_sum.cell(3, 2, 'Hệ thống tài khoản 8 số chuẩn hóa theo Thông tư 99/2025/TT-BTC & CFS — Phục vụ Khối Bất động sản, Hạ tầng KCN, Xây dựng & Dịch vụ')
    c_sub.font = meta_font; c_sub.alignment = align_left
    
    # Bảng 1: Thống kê theo Loại TK
    ws_sum.cell(5, 2, '1. THỐNG KÊ CẤU TRÚC THEO LOẠI TÀI KHOẢN').font = font_bold
    
    t_headers = ['STT', 'Loại Tài Khoản', 'Số Lượng TK', 'Tỷ Lệ (%)', 'Mục Đích Sử Dụng & Phạm Vi Áp Dụng']
    for c_idx, h_text in enumerate(t_headers, 2):
        c = ws_sum.cell(6, c_idx, h_text)
        c.font = subhead_font; c.fill = subhead_fill; c.alignment = align_center; c.border = thin_border
    ws_sum.row_dimensions[6].height = 24
    
    type_order = [
        ('TK Bắt buộc phải có', 'Tài khoản trọng yếu mà tất cả 21 công ty liên kết bắt buộc phải có trên PMKT để hợp nhất'),
        ('TK Hệ thống', 'Tài khoản hệ thống CFS phục vụ hợp nhất theo Phương pháp Vốn chủ sở hữu (Equity Method: 222, 515, 635...)'),
        ('TK Phải chi tiết', 'Tài khoản công ty liên kết bắt buộc phải mở tiểu khoản con chi tiết, không hạch toán gộp lên tài khoản mẹ'),
        ('TK Thuyết minh', 'Tài khoản chuyên trách phục vụ bóc tách, lên số liệu Thuyết minh BCTC tự động cho dự án BĐS & KCN'),
        ('TK Đặc thù Công ty Liên kết (BĐS & KCN)', 'Tài khoản thiết kế riêng biệt bao quát toàn diện ngành BĐS Đô thị, Hạ tầng KCN, Xây lắp & Dịch vụ tòa nhà'),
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
        elif t_name == 'TK Đặc thù Công ty Liên kết (BĐS & KCN)': c_type.fill = fill_dac_thu; c_type.font = font_dac_thu
        elif t_name == 'TK Thuyết minh': c_type.fill = fill_thuyet_minh; c_type.font = font_thuyet_minh
        else: c_type.fill = fill_tt99; c_type.font = font_tt99
        style_loai_tk(c_type, t_name)
        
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
    ws_sum.cell(r_sum, 3, 'TỔNG CỘNG TOÀN BỘ GROUP CoA LIÊN KẾT').font = font_bold
    ws_sum.cell(r_sum, 4, total_acc_count).font = font_bold
    ws_sum.cell(r_sum, 4).alignment = align_right
    ws_sum.cell(r_sum, 4).number_format = '#,##0'
    ws_sum.cell(r_sum, 5, '100.0%').font = font_bold
    ws_sum.cell(r_sum, 5).alignment = align_right
    ws_sum.cell(r_sum, 6, 'Toàn bộ danh mục tài khoản phục vụ hợp nhất BCTC theo Phương pháp Vốn chủ sở hữu và lập báo cáo quản trị').font = font_bold
    for c_idx in range(2, 7):
        ws_sum.cell(r_sum, c_idx).border = thin_border
        ws_sum.cell(r_sum, c_idx).fill = PatternFill(start_color='EBF3FB', end_color='EBF3FB', fill_type='solid')
    ws_sum.row_dimensions[r_sum].height = 22
    r_sum += 2
    
    # Bảng 2: Phân bổ cấp 1 đến cấp 9
    ws_sum.cell(r_sum, 2, '2. PHÂN BỔ THEO NHÓM TÀI KHOẢN (CẤP 1 ĐẾN CẤP 9)').font = font_bold
    r_sum += 1
    
    acc_groups = [
        ('1xx', 'Tài sản ngắn hạn (Tiền, ĐTTC, Phải thu, BĐS dở dang, HTK...)', 'A'),
        ('2xx', 'Tài sản dài hạn (TSCĐ, BĐSĐT, XDCB dở dang dự án KCN & Đô thị...)', 'A'),
        ('3xx', 'Nợ phải trả (Phải trả người bán, Vay nợ, Thuê đất nhận trước, Quỹ bảo trì...)', 'L'),
        ('4xx', 'Vốn chủ sở hữu (Vốn góp, Thặng dư vốn, LNST chưa phân phối...)', 'E'),
        ('5xx', 'Doanh thu thuần (Chuyển nhượng BĐS, Thuê đất KCN, QLDV KCN, BĐSĐT...)', 'R'),
        ('6xx', 'Chi phí SXKD (Giá vốn BĐS, GV đất KCN, CP thi công xây lắp, Quản lý...)', 'Exp'),
        ('7xx', 'Thu nhập khác (Thanh lý tài sản, Thu phạt vi phạm hợp đồng...)', 'R'),
        ('8xx', 'Chi phí khác & Thuế TNDN (Chi phí khác, Thuế hiện hành, Hoãn lại...)', 'Exp'),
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
        
        ws_sum.cell(r_sum, 2, grp_prefix).alignment = align_center; ws_sum.cell(r_sum, 2).font = font_code
        ws_sum.cell(r_sum, 3, grp_name).alignment = align_left; ws_sum.cell(r_sum, 3).font = font_regular
        ws_sum.cell(r_sum, 4, grp_attr).alignment = align_center; ws_sum.cell(r_sum, 4).font = font_bold
        ws_sum.cell(r_sum, 5, grp_cnt).alignment = align_right; ws_sum.cell(r_sum, 5).font = font_regular
        ws_sum.cell(r_sum, 5).number_format = '#,##0'
        ws_sum.cell(r_sum, 6, f'{grp_pct:.1f}%').alignment = align_right; ws_sum.cell(r_sum, 6).font = font_regular
        
        for c_idx in range(2, 7):
            ws_sum.cell(r_sum, c_idx).border = thin_border
        ws_sum.row_dimensions[r_sum].height = 19
        r_sum += 1
        
    r_sum += 1
    # Bảng 3: Tóm tắt 21 công ty liên kết B00
    ws_sum.cell(r_sum, 2, '3. DANH MỤC 21 CÔNG TY LIÊN DOANH, LIÊN KẾT NHÓM BẤT ĐỘNG SẢN & XÂY DỰNG (B00)').font = font_bold
    r_sum += 1
    
    c_headers = ['STT', 'Tên Công Ty Liên Kết', 'Cấp Độ Hợp Nhất', 'Sheet Nguồn Trong File B00', 'Số TK Trên PMKT']
    for c_idx, h_text in enumerate(c_headers, 2):
        c = ws_sum.cell(r_sum, c_idx, h_text)
        c.font = subhead_font; c.fill = subhead_fill; c.alignment = align_center; c.border = thin_border
    ws_sum.row_dimensions[r_sum].height = 24
    r_sum += 1
    
    for comp in companies_b00:
        ws_sum.cell(r_sum, 2, comp['stt']).alignment = align_center; ws_sum.cell(r_sum, 2).font = font_regular
        ws_sum.cell(r_sum, 3, comp['name']).alignment = align_left; ws_sum.cell(r_sum, 3).font = font_bold
        ws_sum.cell(r_sum, 4, comp['cap_do']).alignment = align_center; ws_sum.cell(r_sum, 4).font = font_bold
        ws_sum.cell(r_sum, 5, comp['sheet_name']).alignment = align_center; ws_sum.cell(r_sum, 5).font = font_regular
        ws_sum.cell(r_sum, 6, comp['account_count']).alignment = align_right; ws_sum.cell(r_sum, 6).font = font_regular
        ws_sum.cell(r_sum, 6).number_format = '#,##0'
        
        for c_idx in range(2, 7):
            ws_sum.cell(r_sum, c_idx).border = thin_border
            if r_sum % 2 == 1:
                ws_sum.cell(r_sum, c_idx).fill = zebra_fill
        ws_sum.row_dimensions[r_sum].height = 19
        r_sum += 1
        
    ws_sum.column_dimensions['A'].width = 4
    ws_sum.column_dimensions['B'].width = 12
    ws_sum.column_dimensions['C'].width = 55
    ws_sum.column_dimensions['D'].width = 20
    ws_sum.column_dimensions['E'].width = 25
    ws_sum.column_dimensions['F'].width = 75
    

    # =========================================================================
    # SHEET 2: GroupCoA_LDLK (Toàn bộ tài khoản 8 số chuẩn hóa)
    # =========================================================================
    ws_main = wb_out.create_sheet('GroupCoA_LDLK')
    ws_main.views.sheetView[0].showGridLines = True
    
    main_headers = [
        'Mã số Tài khoản', 'Tên Tài khoản', 'Loại TK', 'Thuộc tính', 
        'Bên Dư', 'Ngoại Bảng', 'Hoạt động?', 'Hiệu lực Từ', 'Khối ngành / Ghi chú áp dụng LDLK'
    ]
    for c_idx, h_text in enumerate(main_headers, 1):
        c = ws_main.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = header_fill; c.alignment = align_center; c.border = thin_border
    ws_main.row_dimensions[1].height = 26
    
    r_idx = 2
    for code in sorted_codes:
        acc = all_accounts[code]
        c1 = ws_main.cell(r_idx, 1, code)
        c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        
        c2 = ws_main.cell(r_idx, 2, acc['name'])
        c2.alignment = align_left
        c2.font = font_bold if acc['type'] in ['TK Hệ thống', 'TK Bắt buộc phải có', 'TK Đặc thù Công ty Liên kết (BĐS & KCN)', 'TK Thuyết minh'] else font_regular
        
        c3 = ws_main.cell(r_idx, 3, acc['type'])
        c3.alignment = align_center
        if acc['type'] == 'TK Hệ thống': c3.fill = fill_he_thong; c3.font = font_he_thong
        elif acc['type'] == 'TK Bắt buộc phải có': c3.fill = fill_bat_buoc; c3.font = font_bat_buoc
        elif acc['type'] == 'TK Phải chi tiết': c3.fill = fill_chi_tiet; c3.font = font_chi_tiet
        elif acc['type'] == 'TK Đặc thù Công ty Liên kết (BĐS & KCN)': c3.fill = fill_dac_thu; c3.font = font_dac_thu
        elif acc['type'] == 'TK Thuyết minh': c3.fill = fill_thuyet_minh; c3.font = font_thuyet_minh
        else: c3.fill = fill_tt99; c3.font = font_tt99
        style_loai_tk(c3, acc['type'])
        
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
    ws_main.column_dimensions['C'].width = 38
    ws_main.column_dimensions['D'].width = 12
    ws_main.column_dimensions['E'].width = 12
    ws_main.column_dimensions['F'].width = 12
    ws_main.column_dimensions['G'].width = 12
    ws_main.column_dimensions['H'].width = 14
    ws_main.column_dimensions['I'].width = 75
    

    # =========================================================================
    # SHEET 3: TK_Dac_Thu_LDLK (Các tài khoản đặc thù Khối BĐS & KCN)
    # =========================================================================
    ws_dt = wb_out.create_sheet('TK_Dac_Thu_LDLK')
    ws_dt.views.sheetView[0].showGridLines = True
    
    dt_headers = ['Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Khối Ngành Áp Dụng', 'Ghi chú Nghiệp vụ']
    for c_idx, h_text in enumerate(dt_headers, 1):
        c = ws_dt.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = PatternFill(start_color='203764', end_color='203764', fill_type='solid')
        c.alignment = align_center; c.border = thin_border
    ws_dt.row_dimensions[1].height = 26
    
    dac_thu_codes = [c for c in sorted_codes if all_accounts[c]['type'] == 'TK Đặc thù Công ty Liên kết (BĐS & KCN)']
    r_dt = 2
    for code in dac_thu_codes:
        acc = all_accounts[code]
        c1 = ws_dt.cell(r_dt, 1, code); c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        c2 = ws_dt.cell(r_dt, 2, acc['name']); c2.alignment = align_left; c2.font = font_bold
        c3 = ws_dt.cell(r_dt, 3, acc['attr']); c3.alignment = align_center; c3.font = font_regular
        c4 = ws_dt.cell(r_dt, 4, acc['dr_cr']); c4.alignment = align_center; c4.font = font_regular
        c5 = ws_dt.cell(r_dt, 5, acc['note']); c5.alignment = align_left; c5.font = font_bold
        c6 = ws_dt.cell(r_dt, 6, 'Áp dụng cho 21 công ty liên kết nhóm BĐS, KCN, Xây lắp Hòa Phát'); c6.alignment = align_left; c6.font = font_regular
        
        for c_idx in range(1, 7):
            ws_dt.cell(r_dt, c_idx).border = thin_border
            if r_dt % 2 == 1: ws_dt.cell(r_dt, c_idx).fill = zebra_fill
        ws_dt.row_dimensions[r_dt].height = 20
        r_dt += 1
        
    ws_dt.freeze_panes = 'A2'
    ws_dt.auto_filter.ref = f'A1:F{r_dt-1}'
    ws_dt.column_dimensions['A'].width = 18
    ws_dt.column_dimensions['B'].width = 65
    ws_dt.column_dimensions['C'].width = 12
    ws_dt.column_dimensions['D'].width = 12
    ws_dt.column_dimensions['E'].width = 55
    ws_dt.column_dimensions['F'].width = 65
    

    # =========================================================================
    # SHEET 4: TK_Bat_Buoc
    # =========================================================================
    ws_bb = wb_out.create_sheet('TK_Bat_Buoc')
    ws_bb.views.sheetView[0].showGridLines = True
    
    bb_headers = ['Mã số Tài khoản', 'Tên Tài khoản Tập đoàn', 'Trạng thái trong GroupCoA_LDLK', 'Ghi chú Nghiệp vụ']
    for c_idx, h_text in enumerate(bb_headers, 1):
        c = ws_bb.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = PatternFill(start_color='B25900', end_color='B25900', fill_type='solid')
        c.alignment = align_center; c.border = thin_border
    ws_bb.row_dimensions[1].height = 26
    
    bat_buoc_codes = [c for c in sorted_codes if all_accounts[c]['type'] == 'TK Bắt buộc phải có']
    r_bb = 2
    for code in bat_buoc_codes:
        acc = all_accounts[code]
        c1 = ws_bb.cell(r_bb, 1, code); c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        c2 = ws_bb.cell(r_bb, 2, acc['name']); c2.alignment = align_left; c2.font = font_bold
        c3 = ws_bb.cell(r_bb, 3, 'Bắt buộc trên PMKT'); c3.alignment = align_center; c3.font = font_regular
        c4 = ws_bb.cell(r_bb, 4, acc['note']); c4.alignment = align_left; c4.font = font_regular
        
        for c_idx in range(1, 5):
            ws_bb.cell(r_bb, c_idx).border = thin_border
            if r_bb % 2 == 1: ws_bb.cell(r_bb, c_idx).fill = zebra_fill
        ws_bb.row_dimensions[r_bb].height = 20
        r_bb += 1
        
    ws_bb.freeze_panes = 'A2'
    ws_bb.auto_filter.ref = f'A1:D{r_bb-1}'
    ws_bb.column_dimensions['A'].width = 18
    ws_bb.column_dimensions['B'].width = 65
    ws_bb.column_dimensions['C'].width = 22
    ws_bb.column_dimensions['D'].width = 65
    

    # =========================================================================
    # SHEET 5: TK_Phai_Chi_Tiet
    # =========================================================================
    ws_ct = wb_out.create_sheet('TK_Phai_Chi_Tiet')
    ws_ct.views.sheetView[0].showGridLines = True
    
    ct_headers = ['Mã số Tài khoản', 'Tên Tài khoản Tập đoàn', 'Phân loại trong GroupCoA_LDLK', 'Yêu cầu Chi tiết trên PMKT Đơn vị']
    for c_idx, h_text in enumerate(ct_headers, 1):
        c = ws_ct.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = PatternFill(start_color='375623', end_color='375623', fill_type='solid')
        c.alignment = align_center; c.border = thin_border
    ws_ct.row_dimensions[1].height = 26
    
    chi_tiet_codes = [c for c in sorted_codes if all_accounts[c]['type'] == 'TK Phải chi tiết' and c not in OVERLAP_11]
    r_ct = 2
    for code in chi_tiet_codes:
        acc = all_accounts[code]
        c1 = ws_ct.cell(r_ct, 1, code); c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        c2 = ws_ct.cell(r_ct, 2, acc['name']); c2.alignment = align_left; c2.font = font_bold
        c3 = ws_ct.cell(r_ct, 3, 'TK Phải chi tiết'); c3.alignment = align_center; c3.font = font_regular
        c4 = ws_ct.cell(r_ct, 4, acc['note']); c4.alignment = align_left; c4.font = font_regular
        
        for c_idx in range(1, 5):
            ws_ct.cell(r_ct, c_idx).border = thin_border
            if r_ct % 2 == 1: ws_ct.cell(r_ct, c_idx).fill = zebra_fill
        ws_ct.row_dimensions[r_ct].height = 20
        r_ct += 1
        
    ws_ct.freeze_panes = 'A2'
    ws_ct.auto_filter.ref = f'A1:D{r_ct-1}'
    ws_ct.column_dimensions['A'].width = 18
    ws_ct.column_dimensions['B'].width = 65
    ws_ct.column_dimensions['C'].width = 24
    ws_ct.column_dimensions['D'].width = 65
    

    # =========================================================================
    # SHEET 6: TK_He_Thong (CFS & Equity Method)
    # =========================================================================
    ws_ht = wb_out.create_sheet('TK_He_Thong')
    ws_ht.views.sheetView[0].showGridLines = True
    
    ht_headers = ['Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Chức năng Nghiệp vụ Hợp nhất Vốn chủ sở hữu (Equity Method)']
    for c_idx, h_text in enumerate(ht_headers, 1):
        c = ws_ht.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = PatternFill(start_color='C65911', end_color='C65911', fill_type='solid')
        c.alignment = align_center; c.border = thin_border
    ws_ht.row_dimensions[1].height = 26
    
    he_thong_codes = [c for c in sorted_codes if all_accounts[c]['type'] == 'TK Hệ thống']
    r_ht = 2
    for code in he_thong_codes:
        acc = all_accounts[code]
        c1 = ws_ht.cell(r_ht, 1, code); c1.alignment = align_center; c1.font = font_code; c1.number_format = '@'
        c2 = ws_ht.cell(r_ht, 2, acc['name']); c2.alignment = align_left; c2.font = font_bold
        c3 = ws_ht.cell(r_ht, 3, acc['attr']); c3.alignment = align_center; c3.font = font_regular
        c4 = ws_ht.cell(r_ht, 4, acc['dr_cr']); c4.alignment = align_center; c4.font = font_regular
        c5 = ws_ht.cell(r_ht, 5, acc['note']); c5.alignment = align_left; c5.font = font_regular
        
        for c_idx in range(1, 6):
            ws_ht.cell(r_ht, c_idx).border = thin_border
            if r_ht % 2 == 1: ws_ht.cell(r_ht, c_idx).fill = zebra_fill
        ws_ht.row_dimensions[r_ht].height = 20
        r_ht += 1
        
    ws_ht.freeze_panes = 'A2'
    ws_ht.auto_filter.ref = f'A1:E{r_ht-1}'
    ws_ht.column_dimensions['A'].width = 18
    ws_ht.column_dimensions['B'].width = 65
    ws_ht.column_dimensions['C'].width = 12
    ws_ht.column_dimensions['D'].width = 12
    ws_ht.column_dimensions['E'].width = 65
    

    # =========================================================================
    # SHEET 7: TK_Thuyet_Minh
    # =========================================================================
    ws_tm = wb_out.create_sheet('TK_Thuyet_Minh')
    ws_tm.views.sheetView[0].showGridLines = True
    
    tm_headers = ['STT', 'Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Chỉ tiêu Thuyết minh BCTC HPG', 'Mục đích Sử dụng']
    for c_idx, h_text in enumerate(tm_headers, 1):
        c = ws_tm.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = PatternFill(start_color='5B1E8A', end_color='5B1E8A', fill_type='solid')
        c.alignment = align_center; c.border = thin_border
    ws_tm.row_dimensions[1].height = 26
    
    thuyet_minh_codes = [c for c in sorted_codes if all_accounts[c]['type'] == 'TK Thuyết minh']
    r_tm = 2
    for idx, code in enumerate(thuyet_minh_codes, 1):
        acc = all_accounts[code]
        ws_tm.cell(r_tm, 1, idx).alignment = align_center; ws_tm.cell(r_tm, 1).font = font_regular
        c2 = ws_tm.cell(r_tm, 2, code); c2.alignment = align_center; c2.font = font_code; c2.number_format = '@'
        c3 = ws_tm.cell(r_tm, 3, acc['name']); c3.alignment = align_left; c3.font = font_bold
        c4 = ws_tm.cell(r_tm, 4, acc['attr']); c4.alignment = align_center; c4.font = font_regular
        c5 = ws_tm.cell(r_tm, 5, acc['dr_cr']); c5.alignment = align_center; c5.font = font_regular
        c6 = ws_tm.cell(r_tm, 6, 'Thuyết minh Báo cáo tài chính'); c6.alignment = align_left; c6.font = font_regular
        c7 = ws_tm.cell(r_tm, 7, acc['note']); c7.alignment = align_left; c7.font = font_regular
        
        for c_idx in range(1, 8):
            ws_tm.cell(r_tm, c_idx).border = thin_border
            if r_tm % 2 == 1: ws_tm.cell(r_tm, c_idx).fill = zebra_fill
        ws_tm.row_dimensions[r_tm].height = 20
        r_tm += 1
        
    ws_tm.freeze_panes = 'A2'
    ws_tm.auto_filter.ref = f'A1:G{r_tm-1}'
    ws_tm.column_dimensions['A'].width = 8
    ws_tm.column_dimensions['B'].width = 18
    ws_tm.column_dimensions['C'].width = 65
    ws_tm.column_dimensions['D'].width = 12
    ws_tm.column_dimensions['E'].width = 12
    ws_tm.column_dimensions['F'].width = 30
    ws_tm.column_dimensions['G'].width = 65
    

    # =========================================================================
    # SHEET 8: Danh_Sach_21_Cty_Lien_Ket (Dữ liệu từ 'TH công ty')
    # =========================================================================
    ws_cp = wb_out.create_sheet('Danh_Sach_21_Cty_Lien_Ket')
    ws_cp.views.sheetView[0].showGridLines = True
    
    cp_headers = ['STT', 'Mã Cty', 'Tên Công ty Liên doanh, Liên kết', 'Cấp độ Hợp nhất', 'Sheet Nguồn Trong File B00', 'Số dòng trên file', 'Số Tài khoản PMKT', 'Lĩnh vực hoạt động chính']
    for c_idx, h_text in enumerate(cp_headers, 1):
        c = ws_cp.cell(1, c_idx, h_text)
        c.font = header_font; c.fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        c.alignment = align_center; c.border = thin_border
    ws_cp.row_dimensions[1].height = 26
    
    linh_vuc_map = {
        1: 'Bất động sản Đô thị & Nhà ở (Công ty mẹ Khối BĐS)',
        2: 'Bất động sản Đô thị & Nhà ở (Khu vực miền Nam)',
        3: 'Bất động sản Đô thị & Nhà ở (Khu vực miền Bắc)',
        4: 'Phát triển Đô thị mới Phú Thọ',
        5: 'Đầu tư & Phát triển Thành phố mới',
        6: 'Xây dựng & Phát triển Đô thị',
        7: 'Hạ tầng KCN Phố Nối A & Yên Mỹ (Hưng Yên)',
        8: 'Hạ tầng KCN Lý Thường Kiệt (Hưng Yên)',
        9: 'Hạ tầng KCN Số 6 (Hưng Yên)',
        10: 'Hạ tầng KCN Hoàng Diệu (Hưng Yên)',
        11: 'Hạ tầng KCN Thanh Miện (Hải Dương)',
        12: 'Đầu tư BĐS & Dịch vụ Tòa nhà Golden Gain',
        13: 'Đầu tư & Dịch vụ Quản lý Tòa nhà Hà Nội',
        14: 'Dịch vụ Bảo vệ chuyên nghiệp Tòa nhà & KCN',
        15: 'Kinh doanh Dịch vụ & Thương mại Hà Nội',
        16: 'Quản lý & Khai thác KCN Hòa Mạc (Hà Nam)',
        17: 'Hạ tầng KCN Đồng Phúc (Bắc Giang)',
        18: 'Phát triển Đô thị Hòa Phát Yên Mỹ (Hưng Yên)',
        19: 'Đầu tư Xây lắp & Thi công Hạ tầng Thăng Long',
        20: 'Xây lắp Dân dụng & Công nghiệp Hưng Long',
        21: 'Chế biến & Sản xuất Vật liệu Xây dựng'
    }
    
    r_cp = 2
    for comp in companies_b00:
        stt = comp['stt']
        ws_cp.cell(r_cp, 1, stt).alignment = align_center; ws_cp.cell(r_cp, 1).font = font_regular
        ws_cp.cell(r_cp, 2, f"LK_{stt:02d}").alignment = align_center; ws_cp.cell(r_cp, 2).font = font_code
        ws_cp.cell(r_cp, 3, comp['name']).alignment = align_left; ws_cp.cell(r_cp, 3).font = font_bold
        ws_cp.cell(r_cp, 4, comp['cap_do']).alignment = align_center; ws_cp.cell(r_cp, 4).font = font_bold
        ws_cp.cell(r_cp, 5, comp['sheet_name']).alignment = align_center; ws_cp.cell(r_cp, 5).font = font_regular
        ws_cp.cell(r_cp, 6, comp['row_count']).alignment = align_right; ws_cp.cell(r_cp, 6).font = font_regular
        ws_cp.cell(r_cp, 6).number_format = '#,##0'
        ws_cp.cell(r_cp, 7, comp['account_count']).alignment = align_right; ws_cp.cell(r_cp, 7).font = font_bold
        ws_cp.cell(r_cp, 7).number_format = '#,##0'
        ws_cp.cell(r_cp, 8, linh_vuc_map.get(stt, 'Bất động sản & Xây dựng')).alignment = align_left; ws_cp.cell(r_cp, 8).font = font_regular
        
        for c_idx in range(1, 9):
            ws_cp.cell(r_cp, c_idx).border = thin_border
            if r_cp % 2 == 1: ws_cp.cell(r_cp, c_idx).fill = zebra_fill
        ws_cp.row_dimensions[r_cp].height = 20
        r_cp += 1
        
    ws_cp.freeze_panes = 'A2'
    ws_cp.auto_filter.ref = f'A1:H{r_cp-1}'
    ws_cp.column_dimensions['A'].width = 8
    ws_cp.column_dimensions['B'].width = 12
    ws_cp.column_dimensions['C'].width = 55
    ws_cp.column_dimensions['D'].width = 18
    ws_cp.column_dimensions['E'].width = 24
    ws_cp.column_dimensions['F'].width = 18
    ws_cp.column_dimensions['G'].width = 20
    ws_cp.column_dimensions['H'].width = 50
    
    # =========================================================================
    # LƯU WORKBOOK
    # =========================================================================
    os.makedirs(os.path.dirname(OUT_FILE), exist_ok=True)
    os.makedirs(os.path.dirname(SYNC_FILE), exist_ok=True)
    
    wb_out.save(OUT_FILE)
    print(f"1. ĐÃ LƯU BẢN CHÍNH: {OUT_FILE} ({os.path.getsize(OUT_FILE):,} bytes)")
    
    wb_out.save(SYNC_FILE)
    print(f"2. ĐÃ ĐỒNG BỘ: {SYNC_FILE} ({os.path.getsize(SYNC_FILE):,} bytes)")
    print("=== TẠO GROUP CoA CÔNG TY LIÊN KẾT HPG THÀNH CÔNG ===")

    # -------------------------------------------------------------------------
    # 8. LƯU VÀ ĐỒNG BỘ TOÀN BỘ CÁC TỆP ĐẦU RA
    # -------------------------------------------------------------------------
    for p in [OUT_LATEST, OUT_ALIAS, SYNC_LATEST, SYNC_ALIAS]:
        os.makedirs(os.path.dirname(p), exist_ok=True)
        wb_out.save(p)
        print(f"  -> Đã lưu thành công: {p} ({os.path.getsize(p):,} bytes)")
        
    print("=== TẠO GROUP CoA CÔNG TY LIÊN KẾT HPG HOÀN TẤT XUẤT SẮC ===")

if __name__ == '__main__':
    run()
