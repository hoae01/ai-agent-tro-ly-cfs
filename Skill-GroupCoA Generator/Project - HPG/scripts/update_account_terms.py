# -*- coding: utf-8 -*-
"""
Script cập nhật Tên Tài khoản phân định rõ Kỳ hạn (Ngắn hạn / Dài hạn) cho Group CoA Tập đoàn Hòa Phát (HPG)
Đặc biệt giải quyết triệt để các trường hợp trùng tên gây nhầm lẫn như:
- 13880011: Phải thu ngắn hạn về cổ tức và lợi nhuận được chia
- 13880019: Phải thu dài hạn về cổ tức và lợi nhuận được chia
Và toàn bộ các tài khoản công nợ, đầu tư, dự phòng, chi phí trích trước, doanh thu chưa thực hiện, vay nợ.
"""

import os
import openpyxl

def run():
    base_dir = r'c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Skill-GroupCoA Generator'
    out_dir = os.path.join(base_dir, 'Output', 'HPG')
    v2_file = os.path.join(out_dir, 'GroupCoA_HPG_v2.xlsx')
    sync_file = os.path.join(base_dir, '..', 'Output', 'GroupCoA', 'GroupCoA_HPG.xlsx')
    updated_file = os.path.join(out_dir, 'GroupCoA_HPG_Updated.xlsx')
    original_file = os.path.join(out_dir, 'GroupCoA_HPG.xlsx')

    print(f'Nạp dữ liệu từ: {v2_file}')
    wb = openpyxl.load_workbook(v2_file)

    name_updates = {
        # --- NHÓM 128 (ĐẦU TƯ NẮM GIỮ ĐẾN NGÀY ĐÁO HẠN) ---
        '12810010': 'Tiền gửi có kỳ hạn ngắn hạn (gốc <= 3 tháng - Tương đương tiền)',
        '12810020': 'Tiền gửi có kỳ hạn ngắn hạn (gốc > 3 tháng, kỳ hạn còn lại <= 12 tháng)',
        '12810030': 'Tiền gửi có kỳ hạn dài hạn (kỳ hạn còn lại > 12 tháng)',
        '12830010': 'Phải thu về cho vay ngắn hạn (kỳ hạn còn lại <= 12 tháng)',
        '12830020': 'Phải thu về cho vay dài hạn (kỳ hạn còn lại > 12 tháng)',
        '12840010': 'Dự thu lãi tiền gửi ngắn hạn (gốc <= 3 tháng)',
        '12840011': 'Đầu tư TCNGĐH - Dự thu lãi tiền gửi ngắn hạn gốc <= 3 tháng (VND)',
        '12840012': 'Đầu tư TCNGĐH - Dự thu lãi tiền gửi ngắn hạn gốc > 3 tháng, kỳ hạn còn lại <= 12 tháng (VND)',
        '12840013': 'Đầu tư TCNGĐH - Dự thu lãi tiền gửi dài hạn kỳ hạn còn lại > 12 tháng (VND)',
        '12840014': 'Đầu tư TCNGĐH - Dự thu lãi tiền gửi ngắn hạn không kỳ hạn',
        '12840020': 'Dự thu lãi tiền gửi ngắn hạn (kỳ hạn còn lại <= 12 tháng)',
        '12840030': 'Dự thu lãi tiền gửi dài hạn (kỳ hạn còn lại > 12 tháng)',
        '12880012': 'Đầu tư ngắn hạn khác (kỳ hạn còn lại <= 12 tháng)',
        '12880013': 'Đầu tư dài hạn khác (kỳ hạn còn lại > 12 tháng)',

        # --- NHÓM 131 (PHẢI THU KHÁCH HÀNG & NGƯỜI MUA TRẢ TRƯỚC) ---
        '13110020': 'Phải thu khách hàng dài hạn (kỳ hạn còn lại > 12 tháng)',
        '13120020': 'Người mua trả tiền trước dài hạn (kỳ hạn còn lại > 12 tháng)',

        # --- NHÓM 136 (PHẢI THU NỘI BỘ) ---
        '13610010': 'Phải thu nội bộ dài hạn về vốn kinh doanh',
        '13620010': 'Phải thu nội bộ ngắn hạn về chênh lệch tỷ giá',
        '13630010': 'Phải thu nội bộ ngắn hạn về chi phí đi vay đủ điều kiện được vốn hoá',
        '13651010': 'Phải thu nội bộ ngắn hạn về lợi nhuận được chia',
        '13689011': 'Phải thu nội bộ ngắn hạn về cung cấp dịch vụ',
        '13689014': 'Phải thu nội bộ ngắn hạn về chuyển tiền',

        # --- NHÓM 1381 (TÀI SẢN THIẾU CHỜ XỬ LÝ) ---
        '13810011': 'Tài sản thiếu chờ xử lý (ngắn hạn) - Tiền',
        '13810012': 'Tài sản thiếu chờ xử lý (ngắn hạn) - Hàng tồn kho',
        '13810013': 'Tài sản thiếu chờ xử lý (ngắn hạn) - Tài sản cố định',
        '13810018': 'Tài sản thiếu chờ xử lý (ngắn hạn) - Tài sản khác',

        # --- NHÓM 1382, 1383, 1388 (PHẢI THU KHÁC) ---
        '13820012': 'Phải thu ngắn hạn - Tiền chiết khấu dịch vụ',
        '13830001': 'Phải thu ngắn hạn - Thuế TTĐB của hàng nhập khẩu',
        '13830011': 'Phải thu ngắn hạn khác - Dự thu lãi tiền gửi gốc <= 3 tháng (VND)',
        '13830012': 'Phải thu ngắn hạn khác - Dự thu lãi tiền gửi gốc > 3 tháng, kỳ hạn còn lại <= 12 tháng (VND)',
        '13830013': 'Phải thu dài hạn khác - Dự thu lãi tiền gửi kỳ hạn còn lại > 12 tháng (VND)',
        '13830014': 'Phải thu ngắn hạn khác - Dự thu lãi tiền gửi không kỳ hạn',
        '13880002': 'Phải thu ngắn hạn khác - Cho mượn tiền, vật tư',
        '13880004': 'Phải thu ngắn hạn khác - BHXH, BHYT, BHTN, KPCĐ các năm',
        '13880011': 'Phải thu ngắn hạn về cổ tức và lợi nhuận được chia', # User example!
        '13880013': 'Phải thu ngắn hạn về lãi tiền gửi, tiền cho vay',
        '13880014': 'Phải thu dài hạn về lãi tiền gửi, tiền cho vay',
        '13880016': 'Phải thu ngắn hạn khác - Thuế TNCN của CBNV',
        '13880019': 'Phải thu dài hạn về cổ tức và lợi nhuận được chia', # User example!
        '13880020': 'Phải thu dài hạn khác (kỳ hạn còn lại trên 12 tháng)',
        '13880023': 'Phải thu ngắn hạn khác - Nợ các đối tượng khó đòi',
        '13880035': 'Phải thu ngắn hạn khác - Kinh phí công đoàn',
        '13880050': 'Phải thu ngắn hạn về đền bù và giải phóng mặt bằng đất (KCN, KĐT)',
        '13880090': 'Phải thu ngắn hạn khác (chuẩn TT99)',
        '13889010': 'Phải thu ngắn hạn từ hợp đồng BCC mà doanh nghiệp đồng kiểm soát',

        # --- NHÓM 228 (ĐẦU TƯ TÀI CHÍNH DÀI HẠN) ---
        '22810090': 'Đầu tư dài hạn vào hợp đồng BCC không đồng kiểm soát',

        # --- NHÓM 2293 (DỰ PHÒNG NỢ PHẢI THU KHÓ ĐÒI) ---
        '22930310': 'Dự phòng nợ khó đòi cho vay ngắn hạn',
        '22930410': 'Dự phòng phải thu ngắn hạn khác khó đòi',
        '22930510': 'Dự phòng phải thu ngắn hạn về cổ tức khó đòi',

        # --- NHÓM 331 (PHẢI TRẢ NGƯỜI BÁN & TRẢ TRƯỚC) ---
        '33110010': 'Phải trả cho người bán ngắn hạn',
        '33120010': 'Trả trước cho người bán ngắn hạn',

        # --- NHÓM 335 (CHI PHÍ PHẢI TRẢ) ---
        '33510004': 'Chi phí phải trả ngắn hạn - Trích trước tạm tính giá vốn BĐS và hàng hóa đã bán',
        '33510006': 'Chi phí phải trả ngắn hạn - Tiền thuê đất, thuế đất phải trả',
        '33510010': 'Chi phí phải trả ngắn hạn - Tiền điện, than, khí đốt sản xuất thép',
        '33510020': 'Chi phí phải trả ngắn hạn - Chi phí nhà thầu xây dựng, lắp đặt',
        '33510030': 'Chi phí phải trả ngắn hạn - Tiền thuê đất trích trước',
        '33510060': 'Chi phí phải trả ngắn hạn - Khuyến mại, chiết khấu thương mại, hỗ trợ bán hàng',
        '33510070': 'Chi phí phải trả ngắn hạn - Phí bảo lãnh ngân hàng',
        '33510080': 'Chi phí phải trả ngắn hạn - Lương và tiền thưởng trích trước',
        '33510090': 'Chi phí phải trả ngắn hạn - Cước vận chuyển, bốc xếp hàng xuất khẩu',
        '33510097': 'Chi phí phải trả ngắn hạn - Công trình công cộng khu nhà ở cán bộ',
        '33510100': 'Chi phí phải trả ngắn hạn - Phí cấp quyền khai thác khoáng sản & hoàn nguyên MT mỏ',
        '33510110': 'Chi phí phải trả ngắn hạn - Phí sử dụng thông tin thăm dò địa chất',
        '33510120': 'Chi phí phải trả ngắn hạn - Trích trước tạm tính giá vốn đất KCN và BĐS',
        '33520010': 'Chi phí phải trả dài hạn - Chi phí lãi vay phải trả',

        # --- NHÓM 336 (PHẢI TRẢ NỘI BỘ) ---
        '33610010': 'Phải trả nội bộ dài hạn về vốn kinh doanh',
        '33681001': 'Phải trả nội bộ ngắn hạn về vốn kinh doanh',
        '33681002': 'Phải trả nội bộ ngắn hạn về chênh lệch tỷ giá',

        # --- NHÓM 338 (PHẢI TRẢ, PHẢI NỘP KHÁC) ---
        '33810010': 'Tài sản thừa chờ xử lý (ngắn hạn)',
        '33820010': 'Phải nộp ngắn hạn - Kinh phí công đoàn (KPCĐ)',
        '33830010': 'Phải nộp ngắn hạn - Bảo hiểm xã hội (BHXH)',
        '33840010': 'Phải nộp ngắn hạn - Bảo hiểm y tế (BHYT)',
        '33860010': 'Phải nộp ngắn hạn - Bảo hiểm thất nghiệp (BHTN)',
        '33880010': 'Phải trả ngắn hạn về hợp đồng hợp tác kinh doanh (BCC)',
        '33880020': 'Phải trả ngắn hạn về lãi vay',
        '33880030': 'Phải trả ngắn hạn - Chiết khấu thương mại, hỗ trợ khách hàng',
        '33880040': 'Phải trả ngắn hạn - Tiền mua nhà theo tiến độ, đặt cọc căn hộ BĐS',
        '33880050': 'Phải trả ngắn hạn - Tiền đặt cọc thuê đất khu công nghiệp',
        '33880060': 'Phải trả ngắn hạn - Công ty CP Golden Gain Enterprises',
        '33880070': 'Phải trả ngắn hạn - Thưởng giải phóng tàu nhanh và logistics cảng',
        '33880080': 'Phải trả dài hạn - Quỹ bảo trì chung cư, nhà ở (2%)',
        '33888003': 'Phải trả ngắn hạn về cổ tức, lợi nhuận được chia',
        '33888004': 'Phải trả ngắn hạn khác về lãi vay',
        '33888007': 'Phải trả ngắn hạn khác cho người lao động theo thỏa thuận',
        '33888010': 'Phải trả ngắn hạn khác về thù lao HĐQT, BKS',
        '33888011': 'Phải trả ngắn hạn khác về thu hộ, chi hộ',
        '33888015': 'Phải trả ngắn hạn khác về tiền bồi thường bảo hiểm',

        # --- NHÓM 341 (VAY VÀ NỢ THUÊ TÀI CHÍNH) ---
        '34110030': 'Nợ thuê tài chính đến hạn trả (Ngắn hạn)',
        '34110110': 'Vay dài hạn đến hạn trả (Ngắn hạn) - Vay ngân hàng',
        '34110120': 'Vay dài hạn đến hạn trả (Ngắn hạn) - Vay đối tượng khác',
        '34112010': 'Vay dài hạn đến hạn trả (Ngắn hạn) - VND',
        '34130111': 'Nợ thuê tài chính dài hạn đến hạn trả (Ngắn hạn) - VND',
        '34130112': 'Nợ thuê tài chính dài hạn đến hạn trả (Ngắn hạn) - Ngoại tệ',

        # --- NHÓM 343 (TRÁI PHIẾU PHÁT HÀNH) ---
        '34311010': 'Trái phiếu thường dài hạn - Mệnh giá',
        '34312010': 'Trái phiếu thường dài hạn - Chiết khấu trái phiếu',
        '34313010': 'Trái phiếu thường dài hạn - Phụ trội trái phiếu',
        '34320010': 'Trái phiếu chuyển đổi dài hạn',
        '34330011': 'Trái phiếu chuyển đổi dài hạn',

        # --- NHÓM 352 (DỰ PHÒNG PHẢI TRẢ) ---
        '35221005': 'Dự phòng phải trả dài hạn - Sửa chữa lớn, bảo dưỡng TSCĐ',
        '35221006': 'Dự phòng phải trả dài hạn - Quỹ tiền lương dự phòng'
    }

    print(f'Số lượng tài khoản cần cập nhật tên để phân định kỳ hạn: {len(name_updates)} TK')

    # Cập nhật Sheet GroupCoA_HPG
    ws_main = wb['GroupCoA_HPG']
    count_main = 0
    for r in range(2, ws_main.max_row + 1):
        code = str(ws_main.cell(r, 1).value or '').strip()
        if code in name_updates:
            ws_main.cell(r, 2, name_updates[code])
            count_main += 1
    print(f'- Đã cập nhật {count_main} tài khoản trong sheet GroupCoA_HPG')

    # Cập nhật Sheet TK_Thuyet_Minh
    ws_tm = wb['TK_Thuyet_Minh']
    count_tm = 0
    for r in range(2, ws_tm.max_row + 1):
        code = str(ws_tm.cell(r, 2).value or '').strip()
        if code in name_updates:
            ws_tm.cell(r, 3, name_updates[code])
            count_tm += 1
    print(f'- Đã cập nhật {count_tm} tài khoản trong sheet TK_Thuyet_Minh')

    # Cập nhật Sheet TK_Bat_Buoc
    ws_bb = wb['TK_Bat_Buoc']
    count_bb = 0
    for r in range(2, ws_bb.max_row + 1):
        code = str(ws_bb.cell(r, 1).value or '').strip()
        if code in name_updates:
            ws_bb.cell(r, 2, name_updates[code])
            count_bb += 1
    print(f'- Đã cập nhật {count_bb} tài khoản trong sheet TK_Bat_Buoc')

    # Cập nhật Sheet TK_Phai_Chi_Tiet
    ws_ct = wb['TK_Phai_Chi_Tiet']
    count_ct = 0
    for r in range(2, ws_ct.max_row + 1):
        code = str(ws_ct.cell(r, 1).value or '').strip()
        if code in name_updates:
            ws_ct.cell(r, 2, name_updates[code])
            count_ct += 1
    print(f'- Đã cập nhật {count_ct} tài khoản trong sheet TK_Phai_Chi_Tiet')

    # Cập nhật Sheet TK_Dac_Thu_HPG
    ws_dt = wb['TK_Dac_Thu_HPG']
    count_dt = 0
    for r in range(2, ws_dt.max_row + 1):
        code = str(ws_dt.cell(r, 1).value or '').strip()
        if code in name_updates:
            ws_dt.cell(r, 2, name_updates[code])
            count_dt += 1
    print(f'- Đã cập nhật {count_dt} tài khoản trong sheet TK_Dac_Thu_HPG')

    # Lưu kết quả
    wb.save(v2_file)
    print(f'1. Đã lưu {v2_file} (Kích thước: {os.path.getsize(v2_file)} bytes)')

    wb.save(updated_file)
    print(f'2. Đã lưu {updated_file} (Kích thước: {os.path.getsize(updated_file)} bytes)')

    wb.save(sync_file)
    print(f'3. Đã lưu bản đồng bộ: {sync_file} (Kích thước: {os.path.getsize(sync_file)} bytes)')

    try:
        wb.save(original_file)
        print(f'4. Đã ghi đè thành công {original_file} (Kích thước: {os.path.getsize(original_file)} bytes)')
    except PermissionError:
        print(f'4. {original_file} đang mở bởi Excel. Bản cập nhật mới nhất đã lưu tại {v2_file}.')

if __name__ == '__main__':
    run()

