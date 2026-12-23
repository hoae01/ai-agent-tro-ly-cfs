# -*- coding: utf-8 -*-
"""
Script cập nhật tệp GroupCoA_HPG.xlsx bổ sung Sheet TK Thuyết minh và Loại TK 'TK Thuyết minh'
Dự án: Chuẩn hóa Group CoA Tập đoàn Hòa Phát (HPG) theo TT99/2025/TT-BTC & CFS
Căn cứ: 
- Checklist_GroupCoA_Ref.xlsx & Dữ liệu nguồn Danh muc TKKT
- Phụ lục HPG: CFS_HPG_Reports_Notes_Template V2.xlsx
"""

import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def run():
    base_dir = r'c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Skill-GroupCoA Generator'
    input_file = os.path.join(base_dir, '..', 'Output', 'GroupCoA', 'GroupCoA_HPG.xlsx')
    out_dir = os.path.join(base_dir, 'Output', 'HPG')
    os.makedirs(out_dir, exist_ok=True)
    out_file = os.path.join(out_dir, 'GroupCoA_HPG.xlsx')
    out_file_v2 = os.path.join(out_dir, 'GroupCoA_HPG_v2.xlsx')
    sync_file = os.path.join(base_dir, '..', 'Output', 'GroupCoA', 'GroupCoA_HPG.xlsx')

    print(f'Nạp dữ liệu hiện có từ: {input_file}')
    wb_in = openpyxl.load_workbook(input_file, data_only=True)

    # 1. Đọc sheet GroupCoA_HPG (735 TK hiện tại)
    ws_in = wb_in['GroupCoA_HPG']
    all_accounts = {}
    for r in range(2, ws_in.max_row + 1):
        c = str(ws_in.cell(r, 1).value or '').strip()
        if c:
            all_accounts[c] = {
                'code': c,
                'name': str(ws_in.cell(r, 2).value or '').strip(),
                'type': str(ws_in.cell(r, 3).value or '').strip(),
                'attr': str(ws_in.cell(r, 4).value or '').strip(),
                'dr_cr': str(ws_in.cell(r, 5).value or '').strip(),
                'off_bs': str(ws_in.cell(r, 6).value or 'False').strip(),
                'active': str(ws_in.cell(r, 7).value or 'True').strip(),
                'valid_from': str(ws_in.cell(r, 8).value or '01/01/2025').strip(),
                'note': str(ws_in.cell(r, 9).value or '').strip()
            }
    print(f'Đã đọc {len(all_accounts)} tài khoản từ GroupCoA_HPG')

    # 2. Danh mục 26 Tài khoản Bổ sung Mới phục vụ Thuyết minh tự động cho HPG
    # Căn cứ theo CFS_HPG_Reports_Notes_Template V2.xlsx
    tm_new_accounts = [
        {
            'code': '13880050',
            'name': 'Phải thu về đền bù và giải phóng mặt bằng đất (KCN, KĐT)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Khối BĐS & KCN: Phải thu đền bù đất dự án phục vụ Thuyết minh BS-TM03',
            'tm_code': 'BS-TM03', 'tm_item': 'Phải thu về đền bù và GPMB đất (KCN, KĐT)'
        },
        {
            'code': '13880090',
            'name': 'Phải thu ngắn hạn khác',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Phải thu khác ngắn hạn theo chuẩn TT99 phục vụ Thuyết minh BS-TM03',
            'tm_code': 'BS-TM03', 'tm_item': 'Phải thu khác'
        },
        {
            'code': '13889010',
            'name': 'Phải thu từ hợp đồng BCC mà doanh nghiệp đồng kiểm soát',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Hợp đồng BCC hợp tác đầu tư phục vụ Thuyết minh BS-TM03',
            'tm_code': 'BS-TM03', 'tm_item': 'Phải thu từ hợp đồng BCC mà doanh nghiệp đồng kiểm soát'
        },
        {
            'code': '22940010',
            'name': 'Dự phòng giảm giá hàng tồn kho',
            'attr': 'A', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Dự phòng giảm giá nguyên vật liệu, phôi, thép phục vụ Thuyết minh BS-TM07 & PL-TM02',
            'tm_code': 'BS-TM07 / PL-TM02', 'tm_item': 'Dự phòng giảm giá hàng tồn kho'
        },
        {
            'code': '24310020',
            'name': 'Tài sản thuế thu nhập hoãn lại - Khoản lỗ tính thuế chưa sử dụng',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Tài sản thuế hoãn lại chuyển lỗ các công ty con phục vụ Thuyết minh BS-TM22 & PL-TM11',
            'tm_code': 'BS-TM22 / PL-TM11', 'tm_item': 'Tài sản thuế hoãn lại liên quan đến khoản lỗ tính thuế chưa sử dụng'
        },
        {
            'code': '24310030',
            'name': 'Tài sản thuế thu nhập hoãn lại - Khoản ưu đãi tính thuế chưa sử dụng',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Ưu đãi thuế dự án KLH Gang thép Dung Quất phục vụ Thuyết minh BS-TM22 & PL-TM11',
            'tm_code': 'BS-TM22 / PL-TM11', 'tm_item': 'Tài sản thuế hoãn lại liên quan đến khoản ưu đãi tính thuế chưa sử dụng'
        },
        {
            'code': '33510010',
            'name': 'Chi phí trích trước tiền điện, than, khí đốt sản xuất thép',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Khối Thép: Điện, than, oxy chưa có hóa đơn cuối kỳ phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Tiền điện'
        },
        {
            'code': '33510020',
            'name': 'Chi phí phải trả cho nhà thầu xây dựng, lắp đặt',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'XDCB dự án Dung Quất, hạ tầng KCN phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Chi phí phải trả cho nhà thầu'
        },
        {
            'code': '33510030',
            'name': 'Chi phí tiền thuê đất trích trước',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Trích trước tiền thuê đất sản xuất phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Tiền thuê đất'
        },
        {
            'code': '33510060',
            'name': 'Chi phí khuyến mại, chiết khấu thương mại, hỗ trợ bán hàng',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Trích trước hỗ trợ đại lý, nhà phân phối thép phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Chi phí khuyến mại'
        },
        {
            'code': '33510070',
            'name': 'Chi phí bảo lãnh ngân hàng',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Phí bảo lãnh vay vốn, LC thương mại phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Chi phí bảo lãnh'
        },
        {
            'code': '33510080',
            'name': 'Chi phí lương và tiền thưởng trích trước',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Trích trước lương tháng 13, thưởng sản xuất phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Lương và thưởng'
        },
        {
            'code': '33510090',
            'name': 'Chi phí cước vận chuyển, bốc xếp hàng xuất khẩu',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Logistics cảng biển, tàu hàng phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Phí vận chuyển'
        },
        {
            'code': '33510100',
            'name': 'Phí cấp quyền khai thác khoáng sản và hoàn nguyên môi trường mỏ',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Mỏ An Thông, Mitraco phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Phí cấp quyền khai thác khoáng sản'
        },
        {
            'code': '33510110',
            'name': 'Phí sử dụng thông tin thăm dò địa chất',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Mỏ quặng sắt, đá vôi phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Phí sử dụng thông tin thăm dò địa chất'
        },
        {
            'code': '33510120',
            'name': 'Chi phí trích trước tạm tính giá vốn đất KCN và BĐS',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Trích trước giá vốn hạ tầng KCN tương ứng doanh thu ghi nhận phục vụ Thuyết minh BS-TM18',
            'tm_code': 'BS-TM18', 'tm_item': 'Chi phí trích trước tạm tính giá vốn đất khu công nghiệp'
        },
        {
            'code': '33870012',
            'name': 'Doanh thu chưa thực hiện ngắn hạn - Chương trình khách hàng truyền thống',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Tích điểm đại lý thép, tôn ngắn hạn phục vụ Thuyết minh BS-TM20',
            'tm_code': 'BS-TM20', 'tm_item': '- Doanh thu từ chương trình khách hàng truyền thống'
        },
        {
            'code': '33870022',
            'name': 'Doanh thu chưa thực hiện dài hạn - Chương trình khách hàng truyền thống',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Chương trình đối tác chiến lược dài hạn phục vụ Thuyết minh BS-TM20',
            'tm_code': 'BS-TM20', 'tm_item': '- Doanh thu từ chương trình khách hàng truyền thống'
        },
        {
            'code': '33880040',
            'name': 'Khách hàng thanh toán tiền mua nhà theo tiến độ, đặt cọc hoàn thiện căn hộ',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Khối BĐS: Dự án chung cư, KĐT Hòa Phát phục vụ Thuyết minh BS-TM19',
            'tm_code': 'BS-TM19', 'tm_item': 'Khách hàng thanh toán tiền mua nhà theo tiến độ, đặt cọc hoàn thiện căn hộ'
        },
        {
            'code': '33880050',
            'name': 'Phải trả đặt cọc thực hiện hợp đồng thuê đất khu công nghiệp',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Khối BĐS KCN: Tiền cọc thuê đất KCN Phố Nối A, Yên Mỹ II... phục vụ Thuyết minh BS-TM19',
            'tm_code': 'BS-TM19', 'tm_item': 'Phải trả đặt cọc thực hiện hợp đồng thuê đất khu công nghiệp'
        },
        {
            'code': '33880060',
            'name': 'Phải trả Công ty CP Golden Gain Enterprises',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Cổ đông sáng lập / Đối tác liên doanh phục vụ Thuyết minh BS-TM19',
            'tm_code': 'BS-TM19', 'tm_item': 'Phải trả công ty CP Golden Gain Enterprises'
        },
        {
            'code': '33880070',
            'name': 'Thưởng giải phóng tàu nhanh và logistics cảng',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Cảng Hòa Phát Dung Quất phục vụ Thuyết minh BS-TM19',
            'tm_code': 'BS-TM19', 'tm_item': 'Thưởng giải phóng tàu nhanh'
        },
        {
            'code': '33880080',
            'name': 'Quỹ bảo trì chung cư, nhà ở',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': '2% quỹ bảo trì bàn giao cư dân phục vụ Thuyết minh BS-TM19',
            'tm_code': 'BS-TM19', 'tm_item': 'Quỹ bảo trì căn hộ'
        },
        {
            'code': '34710020',
            'name': 'Thuế thu nhập hoãn lại phải trả - Chênh lệch thời gian khấu hao TSCĐ',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Khấu hao nhanh thiết bị lò cao, cán thép phục vụ Thuyết minh BS-TM22 & PL-TM11',
            'tm_code': 'BS-TM22 / PL-TM11', 'tm_item': 'Thuế thu nhập hoãn lại phải trả phát sinh từ các khoản chênh lệch tạm thời chịu thuế'
        },
        {
            'code': '63290030',
            'name': 'Chi phí sản xuất vượt công suất bình thường tính vào giá vốn',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Chi phí ngừng lò, vận hành dưới công suất phục vụ Thuyết minh PL-TM02',
            'tm_code': 'PL-TM02', 'tm_item': 'Các khoản chi phí sản xuất vượt mức bình thường được tính trực tiếp vào giá vốn'
        },
        {
            'code': '64180020',
            'name': 'Chi phí khuyến mại, hỗ trợ bán hàng',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Thuyết minh',
            'note': 'Chính sách hỗ trợ đại lý tiêu thụ thép phục vụ Thuyết minh PL-TM07',
            'tm_code': 'PL-TM07', 'tm_item': 'Chi phí khuyến mại, hoa hồng'
        }
    ]

    # Nạp 26 TK mới vào all_accounts
    for it in tm_new_accounts:
        code = it['code']
        all_accounts[code] = {
            'code': code,
            'name': it['name'],
            'type': 'TK Thuyết minh',
            'attr': it['attr'],
            'dr_cr': it['dr_cr'],
            'off_bs': it['off_bs'],
            'active': it['active'],
            'valid_from': it['valid_from'],
            'note': it['note']
        }

    # 3. Chuyển đổi các TK TT99 chuyên biệt phục vụ Thuyết minh sang Loại TK 'TK Thuyết minh'
    specific_tm_prefixes = [
        '242100', '242200', '138100', '352110', '352210', '338701', '338702', 
        '641100', '641200', '641300', '641400', '641500', '641700', '641800', '641900', 
        '642100', '642200', '642300', '642400', '642500', '642600', '642700', '642800', '642900', 
        '811600', '811700', '229100', '229200'
    ]

    for code, data in all_accounts.items():
        if data['type'] == 'TK Chuẩn TT99':
            for pref in specific_tm_prefixes:
                if code.startswith(pref):
                    data['type'] = 'TK Thuyết minh'
                    data['note'] = 'TK phục vụ lập Thuyết minh BCTC tự động theo biểu mẫu CFS'
                    break

    sorted_codes = sorted(all_accounts.keys())
    print(f'TỔNG SỐ TÀI KHOẢN SAU KHI CẬP NHẬT: {len(sorted_codes)} TK')

    from collections import Counter
    type_counts = Counter(all_accounts[c]['type'] for c in sorted_codes)
    for t_name, cnt in type_counts.most_common():
        print(f'  - {t_name}: {cnt} TK ({cnt/len(sorted_codes)*100:.1f}%)')

    # 4. Danh sách các tài khoản hiện có phục vụ Thuyết minh (Mapping Matrix vào Sheet TK_Thuyet_Minh)
    existing_tm_mappings = [
        # BS-TM01: Tiền và tương đương tiền
        ('11110010', 'BS-TM01', 'Tiền mặt', 'Tiền mặt VND'),
        ('11120010', 'BS-TM01', 'Tiền mặt ngoại tệ', 'Tiền mặt ngoại tệ (USD, EUR...)'),
        ('11210010', 'BS-TM01', 'Tiền gửi ngân hàng không kỳ hạn', 'Tiền gửi ngân hàng VND không kỳ hạn'),
        ('11220010', 'BS-TM01', 'Tiền gửi ngân hàng ngoại tệ', 'Tiền gửi ngân hàng ngoại tệ'),
        ('11310010', 'BS-TM01', 'Tiền đang chuyển', 'Tiền đang chuyển VND'),
        ('11320010', 'BS-TM01', 'Tiền đang chuyển ngoại tệ', 'Tiền đang chuyển ngoại tệ'),
        ('12810010', 'BS-TM01', 'Các khoản tương đương tiền', 'Tiền gửi ngân hàng có kỳ hạn gốc không quá 3 tháng'),
        ('13880013', 'BS-TM01', 'Lãi các khoản tương đương tiền', 'Lãi tiền gửi ngắn hạn dự thu'),

        # BS-TM02: Đầu tư tài chính
        ('12110010', 'BS-TM02', '2.3 Đầu tư ngắn hạn vào cổ phiếu', 'Chứng khoán kinh doanh - Cổ phiếu'),
        ('12120010', 'BS-TM02', '2.3 Đầu tư ngắn hạn vào trái phiếu', 'Chứng khoán kinh doanh - Trái phiếu'),
        ('12210010', 'BS-TM02', 'Dự phòng giảm giá chứng khoán kinh doanh (*)', 'Dự phòng giảm giá CKKD ngắn hạn'),
        ('12810020', 'BS-TM02', '2.1a Tiền gửi có kỳ hạn', 'Tiền gửi ngân hàng có kỳ hạn từ 3 đến 12 tháng'),
        ('12830010', 'BS-TM02', '2.1a Các khoản cho vay', 'Cho vay ngắn hạn bên liên quan & đối tác'),
        ('22210010', 'BS-TM02', '2.2 Đầu tư vào các công ty LDLK', 'Đầu tư vào công ty liên doanh, liên kết'),
        ('22810010', 'BS-TM02', '2.2 Đầu tư vào đơn vị khác', 'Đầu tư góp vốn vào đơn vị khác'),
        ('22830010', 'BS-TM02', '2.1b Các khoản cho vay', 'Cho vay dài hạn'),
        ('22880010', 'BS-TM02', '2.1b Tiền gửi có kỳ hạn', 'Tiền gửi ngân hàng có kỳ hạn trên 12 tháng'),
        ('22910011', 'BS-TM02', 'Dự phòng giảm giá chứng khoán kinh doanh (*)', 'Dự phòng giảm giá CKKD dài hạn'),
        ('22920010', 'BS-TM02', 'Dự phòng đầu tư vào Công ty con', 'Dự phòng tổn thất đầu tư vào công ty con'),
        ('22920020', 'BS-TM02', 'Dự phòng đầu tư vào Công ty LDLK', 'Dự phòng tổn thất đầu tư vào công ty LDLK'),
        ('22920090', 'BS-TM02', 'Dự phòng tổn thất đầu tư vào đơn vị khác', 'Dự phòng tổn thất đầu tư vào đơn vị khác'),

        # BS-TM03: Phải thu khác
        ('13880001', 'BS-TM03', 'Phải thu khác', 'Phải thu ngắn hạn khác từ thu hộ/chi hộ'),
        ('13880002', 'BS-TM03', 'Cho mượn', 'Cho các đơn vị mượn tiền/vật tư ngắn hạn'),
        ('13880004', 'BS-TM03', 'Phải thu người lao động', 'Phải thu BHXH, BHYT, BHTN, KPCĐ các năm'),
        ('13880011', 'BS-TM03', 'Phải thu về cổ tức', 'Phải thu về cổ tức và lợi nhuận được chia'),
        ('13880014', 'BS-TM03', 'Lãi cho vay dài hạn', 'Phải thu về lãi cho vay - dài hạn'),
        ('13880016', 'BS-TM03', 'Phải thu người lao động', 'Phải thu thuế TNCN quyết toán của CBNV'),
        ('13880019', 'BS-TM03', 'Phải thu về cổ tức', 'Cổ tức, lợi nhuận được chia phải thu'),
        ('13880020', 'BS-TM03', 'Phải thu khác', 'Phải thu khác có kỳ hạn còn lại trên 12 tháng'),
        ('13880023', 'BS-TM03', 'Phải thu khác', 'Phải thu nợ các đối tượng khó đòi'),

        # BS-TM04: Nợ xấu & Dự phòng phải thu
        ('22930010', 'BS-TM04', 'Dự phòng phải thu ngắn hạn khó đòi (*)', 'Dự phòng nợ khó đòi khách hàng ngắn hạn'),
        ('22930020', 'BS-TM04', 'Dự phòng phải thu dài hạn khó đòi (*)', 'Dự phòng nợ khó đòi khách hàng dài hạn'),
        ('22930110', 'BS-TM04', 'Dự phòng phải thu ngắn hạn khó đòi (*)', 'Dự phòng phải thu khách hàng ngắn hạn (bắt buộc)'),
        ('22930210', 'BS-TM04', 'Dự phòng phải thu dài hạn khó đòi (*)', 'Dự phòng phải thu khách hàng dài hạn (bắt buộc)'),
        ('22930310', 'BS-TM04', 'Dự phòng cho các khoản về cho vay', 'Dự phòng cho vay khó đòi'),
        ('22930410', 'BS-TM04', 'Dự phòng cho các khoản phải thu khác - ngắn hạn', 'Dự phòng phải thu khác ngắn hạn khó đòi'),

        # BS-TM05: Tài sản thiếu chờ xử lý
        ('13810011', 'BS-TM05', 'Tiền', 'Tài sản thiếu chờ xử lý: tiền'),
        ('13810012', 'BS-TM05', 'Hàng tồn kho', 'Tài sản thiếu chờ xử lý: hàng tồn kho'),
        ('13810013', 'BS-TM05', 'Tài sản cố định', 'Tài sản thiếu chờ xử lý: tài sản cố định'),
        ('13810018', 'BS-TM05', 'Tài sản khác', 'Tài sản thiếu chờ xử lý: tài sản khác'),

        # BS-TM07: Hàng tồn kho
        ('15110010', 'BS-TM07', 'Hàng mua đang đi trên đường', 'Hàng mua đang đi đường nhập kho'),
        ('15210010', 'BS-TM07', 'Nguyên vật liệu', 'Nguyên liệu, vật liệu chính'),
        ('15310010', 'BS-TM07', 'Công cụ và dụng cụ', 'Công cụ, dụng cụ trong kho'),
        ('15410010', 'BS-TM07', 'Sản phẩm dở dang', 'Chi phí sản xuất kinh doanh dở dang'),
        ('15510010', 'BS-TM07', 'Thành phẩm', 'Thành phẩm nhập kho'),
        ('15610010', 'BS-TM07', 'Hàng hóa', 'Hàng hóa thương mại'),
        ('15710010', 'BS-TM07', 'Hàng gửi đi bán', 'Hàng gửi đi bán tại các chi nhánh/đại lý'),
        ('15810010', 'BS-TM07', 'Hàng hóa kho bảo thuế', 'Hàng hóa lưu giữ kho bảo thuế'),

        # BS-TM08: Chi phí XDCB dở dang dài hạn
        ('24110010', 'BS-TM08', 'Mua sắm tài sản cố định', 'Mua sắm thiết bị máy móc dở dang'),
        ('24120010', 'BS-TM08', 'Xây dựng cơ bản dở dang', 'Dự án Dung Quất 1, 2, nhà xưởng dở dang'),
        ('24130010', 'BS-TM08', 'Sửa chữa lớn tài sản cố định', 'Sửa chữa lớn lò cao, dây chuyền dở dang'),

        # BS-TM13: Chi phí trả trước
        ('24210010', 'BS-TM13', 'a. Ngắn hạn - Công cụ dụng cụ', 'Chi phí trả trước ngắn hạn - Công cụ dụng cụ'),
        ('24210020', 'BS-TM13', 'a. Ngắn hạn - Khác', 'Chi phí trả trước ngắn hạn - Phí bảo hiểm'),
        ('24210030', 'BS-TM13', 'a. Ngắn hạn - Sửa chữa văn phòng và nhà xưởng', 'Chi phí trả trước ngắn hạn - Chi phí sửa chữa'),
        ('24210040', 'BS-TM13', 'a. Ngắn hạn - Khác', 'Chi phí trả trước ngắn hạn - thuê hoạt động TSCĐ'),
        ('24210050', 'BS-TM13', 'a. Ngắn hạn - Chi phí hỗ trợ đền bù đất và GPMB', 'Chi phí trả trước ngắn hạn - Đền bù GPMB'),
        ('24210099', 'BS-TM13', 'a. Ngắn hạn - Khác', 'Chi phí trả trước ngắn hạn khác'),
        ('24220010', 'BS-TM13', 'b. Dài hạn - Công cụ dụng cụ', 'Chi phí trả trước dài hạn - Công cụ dụng cụ'),
        ('24220020', 'BS-TM13', 'b. Dài hạn - Sửa chữa văn phòng và nhà xưởng', 'Chi phí trả trước dài hạn - Sửa chữa lớn nhà xưởng'),
        ('24220040', 'BS-TM13', 'b. Dài hạn - Tiền thuê đất', 'Chi phí trả trước dài hạn - Thuê đất sản xuất'),
        ('24220050', 'BS-TM13', 'b. Dài hạn - Chi phí hỗ trợ đền bù đất và GPMB', 'Chi phí trả trước dài hạn - Đền bù GPMB dự án KCN'),
        ('24220099', 'BS-TM13', 'b. Dài hạn - Khác', 'Chi phí trả trước dài hạn khác'),

        # BS-TM14: Vay và nợ thuê tài chính
        ('34111010', 'BS-TM14', 'Vay ngắn hạn ngân hàng', 'Vay ngắn hạn ngân hàng VND'),
        ('34111020', 'BS-TM14', 'Vay ngắn hạn ngân hàng ngoại tệ', 'Vay ngắn hạn ngân hàng Ngoại tệ (USD)'),
        ('34112010', 'BS-TM14', 'Vay dài hạn đến hạn trả', 'Vay dài hạn ngân hàng đến hạn trả trong 12 tháng'),
        ('34121010', 'BS-TM14', 'Vay dài hạn ngân hàng', 'Vay dài hạn ngân hàng VND tài trợ dự án'),
        ('34121020', 'BS-TM14', 'Vay dài hạn ngoại tệ', 'Vay dài hạn ngân hàng Ngoại tệ (USD)'),
        ('34122010', 'BS-TM14', 'Nợ thuê tài chính', 'Nợ thuê tài chính dài hạn máy móc thiết bị'),

        # BS-TM16: Trái phiếu phát hành
        ('34311010', 'BS-TM16', 'Trái phiếu thường - Mệnh giá', 'Mệnh giá trái phiếu thường phát hành'),
        ('34312010', 'BS-TM16', 'Chiết khấu trái phiếu', 'Chiết khấu trái phiếu thường'),
        ('34313010', 'BS-TM16', 'Phụ trội trái phiếu', 'Phụ trội trái phiếu thường'),
        ('34320010', 'BS-TM16', 'Trái phiếu chuyển đổi', 'Trái phiếu chuyển đổi thành cổ phiếu'),

        # BS-TM17: Thuế và các khoản phải nộp nhà nước
        ('33311010', 'BS-TM17', 'Thuế giá trị gia tăng', 'Thuế GTGT đầu ra phải nộp'),
        ('33312010', 'BS-TM17', 'Thuế GTGT hàng nhập khẩu', 'Thuế GTGT hàng nhập khẩu nguyên liệu'),
        ('33320010', 'BS-TM17', 'Thuế tiêu thụ đặc biệt', 'Thuế TTĐB phải nộp'),
        ('33330010', 'BS-TM17', 'Thuế xuất, nhập khẩu', 'Thuế xuất khẩu thép, thuế nhập khẩu quặng'),
        ('33340010', 'BS-TM17', 'Thuế thu nhập doanh nghiệp', 'Thuế TNDN phải nộp ngân sách'),
        ('33350010', 'BS-TM17', 'Thuế thu nhập cá nhân', 'Thuế TNCN khấu trừ của người lao động'),
        ('33360010', 'BS-TM17', 'Thuế tài nguyên', 'Thuế tài nguyên khai thác mỏ quặng sắt, đá vôi'),
        ('33370010', 'BS-TM17', 'Thuế nhà đất và tiền thuê đất', 'Thuế đất và tiền thuê đất các KCN, nhà máy'),
        ('33380010', 'BS-TM17', 'Phụ phí giao thông, phí BVMT', 'Phí bảo vệ môi trường, phí hạ tầng cảng'),
        ('33390010', 'BS-TM17', '- Thuế khác', 'Các loại thuế, phí và lệ phí khác'),

        # BS-TM18: Chi phí phải trả
        ('33510001', 'BS-TM18', 'Chi phí lãi vay', 'Chi phí phải trả lãi vay ngắn hạn'),
        ('33510002', 'BS-TM18', 'Lương và thưởng', 'Trích trước CP tiền lương nghỉ phép ngắn hạn'),
        ('33510004', 'BS-TM18', 'Trích trước giá vốn BĐS', 'Chi phí trích trước tạm tính giá vốn hàng bán'),
        ('33510099', 'BS-TM18', 'Chi phí phải trả khác', 'Chi phí phải trả ngắn hạn khác'),

        # BS-TM19: Phải trả khác
        ('33810010', 'BS-TM19', 'Tài sản thừa chờ xử lý', 'Tài sản thừa chờ giải quyết'),
        ('33820010', 'BS-TM19', 'Bảo hiểm và KPCĐ', 'Kinh phí công đoàn phải nộp'),
        ('33830010', 'BS-TM19', 'Bảo hiểm và KPCĐ', 'Bảo hiểm xã hội phải nộp'),
        ('33840010', 'BS-TM19', 'Bảo hiểm và KPCĐ', 'Bảo hiểm y tế phải nộp'),
        ('33860010', 'BS-TM19', 'Bảo hiểm và KPCĐ', 'Bảo hiểm thất nghiệp phải nộp'),
        ('33880010', 'BS-TM19', 'Phải trả về hợp đồng hợp tác kinh doanh BCC', 'Phải trả hợp đồng BCC ngắn hạn'),
        ('33880020', 'BS-TM19', 'Lãi vay phải trả', 'Lãi vay phải trả các đối tác'),
        ('33880030', 'BS-TM19', 'Chiết khấu thương mại, hỗ trợ khách hàng', 'Chiết khấu thương mại phải trả đại lý'),
        ('33880099', 'BS-TM19', 'Các khoản phải trả khác', 'Phải trả, phải nộp ngắn hạn khác'),

        # BS-TM20: Doanh thu chưa thực hiện
        ('33870010', 'BS-TM20', 'a) - Doanh thu nhận trước;', 'Doanh thu cho thuê hạ tầng KCN phân bổ <= 12 tháng'),
        ('33870020', 'BS-TM20', 'b) - Doanh thu nhận trước;', 'Tiền thuê đất, hạ tầng KCN nhận trước 30-50 năm'),
        ('33870110', 'BS-TM20', 'a) - Doanh thu nhận trước;', 'Doanh thu nhận trước cho thuê kho bãi ngắn hạn'),
        ('33870199', 'BS-TM20', 'a) - Các khoản doanh thu chưa thực hiện khác.', 'Doanh thu chưa thực hiện ngắn hạn khác'),
        ('33870210', 'BS-TM20', 'b) - Doanh thu nhận trước;', 'Doanh thu nhận trước cho thuê kho bãi dài hạn'),
        ('33870299', 'BS-TM20', 'b) - Các khoản doanh thu chưa thực hiện khác.', 'Doanh thu chưa thực hiện dài hạn khác'),

        # BS-TM21: Dự phòng phải trả
        ('35210020', 'BS-TM21', 'a) Dự phòng bảo hành sản phẩm hàng hóa;', 'Dự phòng bảo hành SP điện máy gia dụng ngắn hạn'),
        ('35211001', 'BS-TM21', 'a) Dự phòng bảo hành sản phẩm hàng hóa;', 'Dự phòng bảo hành sản phẩm hàng hoá ngắn hạn'),
        ('35211002', 'BS-TM21', 'a) Dự phòng bảo hành công trình xây dựng;', 'Dự phòng bảo hành công trình xây dựng ngắn hạn'),
        ('35211003', 'BS-TM21', 'a) Dự phòng tái cơ cấu;', 'Dự phòng tái cơ cấu doanh nghiệp ngắn hạn'),
        ('35211004', 'BS-TM21', 'a) Dự phòng phải trả khác', 'Dự phòng phải trả ngắn hạn khác'),
        ('35220020', 'BS-TM21', 'b) Dự phòng bảo hành sản phẩm hàng hóa;', 'Dự phòng bảo hành SP điện máy gia dụng dài hạn'),
        ('35221001', 'BS-TM21', 'b) Dự phòng bảo hành sản phẩm hàng hóa;', 'Dự phòng bảo hành sản phẩm hàng hoá dài hạn'),
        ('35221002', 'BS-TM21', 'b) Dự phòng bảo hành công trình xây dựng;', 'Dự phòng bảo hành công trình xây dựng dài hạn'),
        ('35221003', 'BS-TM21', 'b) Dự phòng tái cơ cấu;', 'Dự phòng tái cơ cấu doanh nghiệp dài hạn'),
        ('35221004', 'BS-TM21', 'b) Dự phòng phải trả khác', 'Dự phòng phải trả dài hạn khác'),

        # BS-TM22: Tài sản thuế thu nhập hoãn lại và Thuế hoãn lại phải trả
        ('24310010', 'BS-TM22', 'Tài sản thuế hoãn lại liên quan chênh lệch tạm thời được khấu trừ', 'Tài sản thuế TN hoãn lại phát sinh từ chi phí trích trước, dự phòng'),
        ('34710010', 'BS-TM22', 'Thuế thu nhập hoãn lại phải trả phát sinh từ chênh lệch tạm thời chịu thuế', 'Thuế TN hoãn lại phải trả phát sinh từ đánh giá lại tài sản'),

        # PL-TM01: Doanh thu và giảm trừ
        ('51110010', 'PL-TM01', 'Doanh thu bán hàng', 'Doanh thu bán hàng hóa thương mại'),
        ('51120010', 'PL-TM01', 'Doanh thu bán hàng', 'Doanh thu bán thành phẩm công nghiệp'),
        ('51130010', 'PL-TM01', 'Doanh thu cung cấp dịch vụ', 'Doanh thu cung cấp dịch vụ'),
        ('51170010', 'PL-TM01', 'Doanh thu cho thuê đất', 'Doanh thu cho thuê đất và hạ tầng KCN'),
        ('51170020', 'PL-TM01', 'Doanh thu cho thuê bất động sản đầu tư', 'Doanh thu cho thuê BĐSĐT'),
        ('51180010', 'PL-TM01', 'Doanh thu bán bất động sản', 'Doanh thu bán căn hộ, biệt thự, nhà ở'),
        ('52110010', 'PL-TM01', 'Chiết khấu thương mại;', 'Chiết khấu thương mại giảm trừ doanh thu'),
        ('52120010', 'PL-TM01', 'Giảm giá hàng bán;', 'Giảm giá hàng bán do kém phẩm chất'),
        ('52130010', 'PL-TM01', 'Hàng bán bị trả lại;', 'Doanh thu hàng bán bị trả lại'),

        # PL-TM02: Giá vốn hàng bán
        ('63210010', 'PL-TM02', 'Giá vốn của thành phẩm, hàng hóa đã bán', 'Giá vốn bán hàng hóa thương mại'),
        ('63220010', 'PL-TM02', 'Giá vốn dịch vụ đã cung ứng', 'Giá vốn dịch vụ đã cung ứng'),
        ('63230010', 'PL-TM02', 'Giá vốn cho thuê đất', 'Giá vốn cho thuê đất và hạ tầng KCN'),
        ('63240010', 'PL-TM02', 'Giá vốn bất động sản đã bán', 'Giá vốn bất động sản đã bàn giao'),
        ('63260010', 'PL-TM02', 'Giá vốn bất động sản đầu tư cho thuê', 'Giá vốn khấu hao BĐSĐT cho thuê'),
        ('63270010', 'PL-TM02', 'Giá trị hàng tồn kho mất mát trong kỳ', 'Hao hụt mất mát HTK ngoài định mức'),
        ('63280010', 'PL-TM02', 'Dự phòng giảm giá hàng tồn kho;', 'Trích lập dự phòng giảm giá hàng tồn kho vào giá vốn'),

        # PL-TM03 & 04: Tài chính
        ('51510010', 'PL-TM03', '- Lãi tiền gửi, tiền cho vay;', 'Lãi tiền gửi ngân hàng, lãi tiền cho vay'),
        ('51520010', 'PL-TM03', '- Cổ tức, lợi nhuận được chia;', 'Cổ tức và lợi nhuận được chia'),
        ('51530010', 'PL-TM03', '- Lãi chênh lệch tỷ giá;', 'Lãi chênh lệch tỷ giá đã thực hiện'),
        ('51540010', 'PL-TM03', '- Lãi chênh lệch tỷ giá;', 'Lãi chênh lệch tỷ giá chưa thực hiện cuối kỳ'),
        ('51550010', 'PL-TM03', '- Chiết khấu thanh toán, lãi bán hàng trả chậm;', 'Chiết khấu thanh toán được hưởng'),
        ('51560010', 'PL-TM03', '- Lãi thanh lý các khoản đầu tư tài chính;', 'Lãi thanh lý cổ phiếu, chuyển nhượng vốn'),
        ('51590010', 'PL-TM03', '- Doanh thu hoạt động tài chính khác', 'Doanh thu tài chính khác'),
        ('63510010', 'PL-TM04', 'Chi phí đi vay', 'Chi phí lãi vay vốn sản xuất kinh doanh'),
        ('63520010', 'PL-TM04', 'Chiết khấu thanh toán', 'Chiết khấu thanh toán cho khách hàng'),
        ('63530011', 'PL-TM04', 'Lỗ chênh lệch tỷ giá chưa thực hiện', 'Lỗ CLTG đánh giá lại cuối kỳ - Phải thu'),
        ('63530012', 'PL-TM04', 'Lỗ chênh lệch tỷ giá chưa thực hiện', 'Lỗ CLTG đánh giá lại cuối kỳ - Phải trả'),
        ('63531010', 'PL-TM04', 'Lỗ chênh lệch tỷ giá đã thực hiện', 'Chênh lệch tỷ giá lỗ đã thực hiện trong kỳ'),
        ('63540010', 'PL-TM04', '- Lỗ do thanh lý các khoản đầu tư tài chính;', 'Lỗ thanh lý đầu tư tài chính'),
        ('63590010', 'PL-TM04', '- Chi phí tài chính khác.', 'Chi phí tài chính khác'),

        # PL-TM05 & 06: Khác
        ('71110010', 'PL-TM05', 'Thu nhập từ thanh lý tài sản cố định, bất động sản đầu tư', 'Thu nhập nhượng bán, thanh lý TSCĐ'),
        ('71120010', 'PL-TM05', 'Tiền bồi thường nhận được từ các đơn vị khác', 'Thu tiền phạt vi phạm HĐ, tiền bồi thường'),
        ('71120020', 'PL-TM05', 'Tiền bồi thường nhận được từ các đơn vị khác', 'Thu bồi hoàn bảo hiểm tài sản'),
        ('71140010', 'PL-TM05', 'Thu nhập khác', 'Các khoản thuế được giảm, được hoàn'),
        ('71180010', 'PL-TM05', 'Thu nhập khác', 'Thu nhập khác phát sinh'),
        ('81110010', 'PL-TM06', 'Giá trị còn lại của tài sản cố định, bất động sản đầu tư đã thanh lý và xóa sổ', 'Chi phí thanh lý, giá trị còn lại TSCĐ'),
        ('81120010', 'PL-TM06', 'Chi phí khác', 'Chi phí khấu hao TSCĐ ko phục vụ SXKD'),
        ('81130010', 'PL-TM06', 'Phí bồi thường cho các đơn vị khác', 'Chi phí phạt vi phạm hợp đồng kinh tế'),
        ('81160010', 'PL-TM06', 'Phí cấp quyền khai thác', 'Phí cấp quyền khai thác khoáng sản mỏ quặng'),
        ('81170010', 'PL-TM06', 'Phí sử dụng thông tin thăm dò địa chất', 'Phí thăm dò địa chất khoáng sản'),
        ('81180010', 'PL-TM06', 'Chi phí khác', 'Các khoản chi phí khác'),

        # PL-TM07 & 08: Bán hàng & Quản lý
        ('64110010', 'PL-TM07', 'Chi phí nhân viên', 'Chi phí nhân viên bán hàng'),
        ('64120010', 'PL-TM07', 'Chi phí vật liệu, bao bì', 'Chi phí vật liệu, bao bì đóng gói'),
        ('64130010', 'PL-TM07', 'Chi phí dụng cụ, đồ dùng', 'Chi phí dụng cụ đồ dùng bán hàng'),
        ('64140010', 'PL-TM07', 'Chi phí khấu hao', 'Khấu hao TSCĐ bộ phận bán hàng'),
        ('64150010', 'PL-TM07', 'Chi phí bảo hành', 'Chi phí bảo hành sản phẩm thép, tôn, gia dụng'),
        ('64170010', 'PL-TM07', 'Chi phí vận chuyển', 'Chi phí vận chuyển hàng bán, cước tàu xuất khẩu'),
        ('64180010', 'PL-TM07', 'Chi phí dịch vụ mua ngoài', 'Chi phí quảng cáo, hội chợ, truyền thông'),
        ('64190010', 'PL-TM07', 'Chi phí khác bằng tiền', 'Chi phí dịch vụ mua ngoài và chi phí bằng tiền khác'),
        ('64210010', 'PL-TM08', 'Chi phí nhân viên', 'Chi phí nhân viên quản lý doanh nghiệp'),
        ('64220010', 'PL-TM08', 'Chi phí vật liệu quản lý', 'Chi phí vật liệu văn phòng'),
        ('64230010', 'PL-TM08', 'Chi phí đồ dùng văn phòng', 'Chi phí dụng cụ, trang thiết bị văn phòng'),
        ('64240010', 'PL-TM08', 'Chi phí khấu hao', 'Khấu hao TSCĐ khối văn phòng quản lý'),
        ('64250010', 'PL-TM08', 'Thuế, phí và lệ phí', 'Thuế môn bài, phí và lệ phí quản lý'),
        ('64260010', 'PL-TM08', 'Chi phí dự phòng', 'Chi phí trích lập dự phòng phải thu khó đòi'),
        ('64270010', 'PL-TM08', 'Chi phí dịch vụ mua ngoài', 'Dịch vụ kiểm toán, tư vấn, an ninh'),
        ('64280010', 'PL-TM08', 'Chi phí bằng tiền khác', 'Chi phí tiếp khách, hội nghị, công tác phí'),
        ('64290010', 'PL-TM08', 'Chi phí bằng tiền khác', 'Chi phí quản lý khác bằng tiền'),

        # PL-TM10 & 11: Thuế TNDN
        ('82110010', 'PL-TM10', '10. Chi phí thuế TNDN hiện hành', 'Chi phí thuế TNDN hiện hành trong năm'),
        ('82110020', 'PL-TM10', '10. Chi phí thuế TNDN điều chỉnh các năm trước', 'Chi phí thuế TNDN bổ sung các năm trước'),
        ('82120010', 'PL-TM11', '11. Chi phí thuế TNDN hoãn lại', 'Chi phí thuế TNDN hoãn lại phát sinh'),

        # TSCD-TM09..12: Tài sản cố định & BĐSĐT
        ('21110010', 'TSCD-TM09', 'Nhà cửa, vật kiến trúc', 'TSCĐ hữu hình - Nhà cửa, vật kiến trúc'),
        ('21120010', 'TSCD-TM09', 'Máy móc, thiết bị', 'TSCĐ hữu hình - Máy móc, thiết bị'),
        ('21130010', 'TSCD-TM09', 'Phương tiện vận tải, truyền dẫn', 'TSCĐ hữu hình - Phương tiện vận tải'),
        ('21140010', 'TSCD-TM09', 'Thiết bị, dụng cụ quản lý', 'TSCĐ hữu hình - Thiết bị, dụng cụ quản lý'),
        ('21150010', 'TSCD-TM09', 'Cây lâu năm, súc vật làm việc', 'TSCĐ hữu hình - Cây lâu năm, súc vật'),
        ('21180010', 'TSCD-TM09', 'TSCĐ khác', 'TSCĐ hữu hình - TSCĐ khác'),
        ('21411010', 'TSCD-TM09', 'Hao mòn Nhà cửa, vật kiến trúc', 'Khấu hao lũy kế - Nhà cửa vật kiến trúc'),
        ('21412010', 'TSCD-TM09', 'Hao mòn Máy móc, thiết bị', 'Khấu hao lũy kế - Máy móc thiết bị'),
        ('21413010', 'TSCD-TM09', 'Hao mòn Phương tiện vận tải', 'Khấu hao lũy kế - Phương tiện vận tải'),
        ('21414010', 'TSCD-TM09', 'Hao mòn Thiết bị, dụng cụ QL', 'Khấu hao lũy kế - Thiết bị dụng cụ QL'),
        ('21418010', 'TSCD-TM09', 'Hao mòn TSCĐ khác', 'Khấu hao lũy kế - TSCĐ khác'),
        ('21210010', 'TSCD-TM11', 'Thuê tài chính - Nhà cửa, vật kiến trúc', 'TSCĐ thuê tài chính - Nhà cửa'),
        ('21220010', 'TSCD-TM11', 'Thuê tài chính - Máy móc, thiết bị', 'TSCĐ thuê tài chính - Máy móc thiết bị'),
        ('21420010', 'TSCD-TM11', 'Hao mòn TSCĐ thuê tài chính', 'Khấu hao lũy kế TSCĐ thuê tài chính'),
        ('21310010', 'TSCD-TM10', 'Quyền sử dụng đất', 'TSCĐ vô hình - Quyền sử dụng đất'),
        ('21320010', 'TSCD-TM10', 'Quyền phát hành', 'TSCĐ vô hình - Quyền phát hành'),
        ('21330010', 'TSCD-TM10', 'Bản quyền, bằng sáng chế', 'TSCĐ vô hình - Bản quyền, phát minh'),
        ('21340010', 'TSCD-TM10', 'Nhãn hiệu, tên thương mại', 'TSCĐ vô hình - Nhãn hiệu hàng hóa'),
        ('21350010', 'TSCD-TM10', 'Chương trình phần mềm', 'TSCĐ vô hình - Bản quyền phần mềm ERP SAP'),
        ('21360010', 'TSCD-TM10', 'Giấy phép và giấy phép nhượng quyền', 'TSCĐ vô hình - Giấy phép khai thác mỏ'),
        ('21380010', 'TSCD-TM10', 'TSCĐ vô hình khác', 'TSCĐ vô hình - TSCĐ khác'),
        ('21431010', 'TSCD-TM10', 'Hao mòn Quyền sử dụng đất', 'Khấu hao lũy kế Quyền sử dụng đất'),
        ('21435010', 'TSCD-TM10', 'Hao mòn Phần mềm', 'Khấu hao lũy kế phần mềm máy tính'),
        ('21438010', 'TSCD-TM10', 'Hao mòn TSCĐ vô hình khác', 'Khấu hao lũy kế TSCĐ vô hình khác'),
        ('21710010', 'TSCD-TM12', 'Quyền sử dụng đất BĐSĐT', 'BĐS đầu tư - Quyền sử dụng đất'),
        ('21720010', 'TSCD-TM12', 'Nhà và vật kiến trúc BĐSĐT', 'BĐS đầu tư - Nhà xưởng, tòa nhà cho thuê'),
        ('21471010', 'TSCD-TM12', 'Hao mòn BĐSĐT - Nhà cửa', 'Khấu hao lũy kế BĐS đầu tư')
    ]

    # =========================================================================
    # TẠO WORKBOOK EXCEL MỚI VỚI STYLE CHUYÊN NGHIỆP
    # =========================================================================
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    font_name = 'Arial'
    title_font = Font(name=font_name, size=15, bold=True, color='1F4E79')
    subhead_font = Font(name=font_name, size=11, bold=True, color='FFFFFF')
    header_font = Font(name=font_name, size=10, bold=True, color='FFFFFF')
    font_bold = Font(name=font_name, size=10, bold=True, color='000000')
    font_regular = Font(name=font_name, size=10, bold=False, color='000000')
    font_code = Font(name='Consolas', size=10, bold=True, color='1F4E79')
    meta_font = Font(name=font_name, size=9, italic=True, color='595959')

    # Fills cho các loại TK
    fill_he_thong = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')      # Cam nhạt
    font_he_thong = Font(name=font_name, size=10, bold=True, color='C65911')

    fill_bat_buoc = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')      # Vàng nhạt
    font_bat_buoc = Font(name=font_name, size=10, bold=True, color='B25900')

    fill_chi_tiet = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')      # Xanh lá nhạt
    font_chi_tiet = Font(name=font_name, size=10, bold=True, color='375623')

    fill_dac_thu = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')       # Xanh dương nhạt
    font_dac_thu = Font(name=font_name, size=10, bold=True, color='203764')

    fill_thuyet_minh = PatternFill(start_color='E1D5E7', end_color='E1D5E7', fill_type='solid')   # Tím nhạt
    font_thuyet_minh = Font(name=font_name, size=10, bold=True, color='5B2C6F')

    fill_tt99 = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')          # Xám nhạt
    font_tt99 = Font(name=font_name, size=10, bold=False, color='595959')

    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')        # Xanh Navy
    subhead_fill = PatternFill(start_color='2F5597', end_color='2F5597', fill_type='solid')       # Xanh Navy vừa
    tm_header_fill = PatternFill(start_color='4A235A', end_color='4A235A', fill_type='solid')     # Tím than sang trọng cho Thuyết minh
    zebra_fill = PatternFill(start_color='F9FAFB', end_color='F9FAFB', fill_type='solid')         # Kẻ dòng xen kẽ

    align_center = Alignment(horizontal='center', vertical='center', wrap_text=False)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=False)
    align_right = Alignment(horizontal='right', vertical='center', wrap_text=False)

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # =========================================================================
    # SHEET 1: Summary (Dashboard Tổng quan & Ma trận Phân loại)
    # =========================================================================
    ws_sum = wb_out.create_sheet('Summary')
    ws_sum.views.sheetView[0].showGridLines = True

    # Title block
    ws_sum.merge_cells('B2:G2')
    title_cell = ws_sum.cell(2, 2, 'TẬP ĐOÀN HÒA PHÁT (HPG) — HỆ THỐNG TÀI KHOẢN HỢP NHẤT (GROUP CoA)')
    title_cell.font = title_font
    title_cell.alignment = align_left

    ws_sum.merge_cells('B3:G3')
    sub_cell = ws_sum.cell(3, 2, 'Chuẩn hóa danh mục tài khoản 8 số theo Thông tư 99/2025/TT-BTC & Giải pháp Hợp nhất BCTC (CFS) — Bổ sung TK Thuyết minh tự động')
    sub_cell.font = meta_font
    sub_cell.alignment = align_left

    # Bảng 1: Thống kê số lượng theo Loại TK
    ws_sum.cell(5, 2, '1. THỐNG KÊ CẤU TRÚC THEO LOẠI TÀI KHOẢN').font = font_bold
    
    t_headers = ['STT', 'Loại Tài Khoản', 'Số Lượng TK', 'Tỷ Lệ (%)', 'Mục Đích Sử Dụng & Phạm Vi Áp Dụng']
    for c_idx, h_text in enumerate(t_headers, 2):
        c = ws_sum.cell(6, c_idx, h_text)
        c.font = subhead_font
        c.fill = subhead_fill
        c.alignment = align_center
        c.border = thin_border
    ws_sum.row_dimensions[6].height = 24

    type_order = [
        ('TK Hệ thống', 'Tài khoản chuyên biệt phục vụ các bút toán hợp nhất tự động trên hệ thống CFS (Goodwill, NCI, Khử trùng vốn)'),
        ('TK Bắt buộc phải có', 'Tài khoản trọng yếu mà tất cả các công ty con/đơn vị thành viên HPG bắt buộc phải có trên PMKT'),
        ('TK Phải chi tiết', 'Tài khoản đơn vị bắt buộc phải mở tiểu khoản con chi tiết, không được hạch toán gộp lên tài khoản mẹ'),
        ('TK Đặc thù của HPG', 'Tài khoản thiết kế riêng biệt bao phủ 4 khối ngành của HPG (Thép & Khai khoáng, Nông nghiệp, Gia dụng, BĐS & KCN)'),
        ('TK Thuyết minh', 'Tài khoản chuyên trách phục vụ bóc tách, lên số liệu Thuyết minh BCTC tự động cho Tập đoàn Hòa Phát'),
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
        if t_name == 'TK Hệ thống':
            c_type.fill = fill_he_thong; c_type.font = font_he_thong
        elif t_name == 'TK Bắt buộc phải có':
            c_type.fill = fill_bat_buoc; c_type.font = font_bat_buoc
        elif t_name == 'TK Phải chi tiết':
            c_type.fill = fill_chi_tiet; c_type.font = font_chi_tiet
        elif t_name == 'TK Đặc thù của HPG':
            c_type.fill = fill_dac_thu; c_type.font = font_dac_thu
        elif t_name == 'TK Thuyết minh':
            c_type.fill = fill_thuyet_minh; c_type.font = font_thuyet_minh
        else:
            c_type.fill = fill_tt99; c_type.font = font_tt99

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

    # Dòng tổng cộng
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

    # Bảng 2: Phân bổ theo Nhóm Loại tài khoản (Cấp 1xx đến 9xx)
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
        c.font = subhead_font
        c.fill = subhead_fill
        c.alignment = align_center
        c.border = thin_border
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

    # =========================================================================
    # SHEET 2: GroupCoA_HPG (Toàn bộ 761 TK)
    # =========================================================================
    ws_main = wb_out.create_sheet('GroupCoA_HPG')
    ws_main.views.sheetView[0].showGridLines = True

    main_headers = [
        'Mã số Tài khoản', 'Tên Tài khoản', 'Loại TK', 'Thuộc tính', 
        'Bên Dư', 'Ngoại Bảng', 'Hoạt động?', 'Hiệu lực Từ', 'Khối ngành / Ghi chú áp dụng HPG'
    ]

    for c_idx, h_text in enumerate(main_headers, 1):
        c = ws_main.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = align_center
        c.border = thin_border
    ws_main.row_dimensions[1].height = 26

    r_idx = 2
    for code in sorted_codes:
        acc = all_accounts[code]
        c1 = ws_main.cell(r_idx, 1, code)
        c1.alignment = align_center
        c1.font = font_code
        c1.number_format = '@'

        c2 = ws_main.cell(r_idx, 2, acc['name'])
        c2.alignment = align_left
        c2.font = font_bold if acc['type'] in ['TK Hệ thống', 'TK Bắt buộc phải có', 'TK Đặc thù của HPG', 'TK Thuyết minh'] else font_regular

        c3 = ws_main.cell(r_idx, 3, acc['type'])
        c3.alignment = align_center
        if acc['type'] == 'TK Hệ thống':
            c3.fill = fill_he_thong; c3.font = font_he_thong
        elif acc['type'] == 'TK Bắt buộc phải có':
            c3.fill = fill_bat_buoc; c3.font = font_bat_buoc
        elif acc['type'] == 'TK Phải chi tiết':
            c3.fill = fill_chi_tiet; c3.font = font_chi_tiet
        elif acc['type'] == 'TK Đặc thù của HPG':
            c3.fill = fill_dac_thu; c3.font = font_dac_thu
        elif acc['type'] == 'TK Thuyết minh':
            c3.fill = fill_thuyet_minh; c3.font = font_thuyet_minh
        else:
            c3.fill = fill_tt99; c3.font = font_tt99

        c4 = ws_main.cell(r_idx, 4, acc['attr'])
        c4.alignment = align_center
        c4.font = font_regular

        c5 = ws_main.cell(r_idx, 5, acc['dr_cr'])
        c5.alignment = align_center
        c5.font = font_regular

        c6 = ws_main.cell(r_idx, 6, acc['off_bs'])
        c6.alignment = align_center
        c6.font = font_regular

        c7 = ws_main.cell(r_idx, 7, acc['active'])
        c7.alignment = align_center
        c7.font = font_regular

        c8 = ws_main.cell(r_idx, 8, acc['valid_from'])
        c8.alignment = align_center
        c8.font = font_regular

        c9 = ws_main.cell(r_idx, 9, acc['note'])
        c9.alignment = align_left
        c9.font = font_regular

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

    # =========================================================================
    # SHEET 3: TK_Thuyet_Minh (Tài khoản Phục vụ Lập Thuyết Minh BCTC Tự Động)
    # =========================================================================
    ws_tm = wb_out.create_sheet('TK_Thuyet_Minh')
    ws_tm.views.sheetView[0].showGridLines = True

    tm_headers = [
        'STT', 'Mã số Tài khoản', 'Tên Tài khoản', 'Loại TK', 'Thuộc tính', 
        'Bên Dư', 'Mã Biểu mẫu Thuyết minh', 'Chỉ tiêu Thuyết minh HPG', 'Ghi chú Hạch toán / Mục đích lên Thuyết minh tự động'
    ]

    for c_idx, h_text in enumerate(tm_headers, 1):
        c = ws_tm.cell(1, c_idx, h_text)
        c.font = header_font
        c.fill = tm_header_fill
        c.alignment = align_center
        c.border = thin_border
    ws_tm.row_dimensions[1].height = 26

    # Xây dựng danh sách tổng hợp cho Sheet TK_Thuyet_Minh
    full_tm_rows = []
    
    # 26 TK mới bổ sung
    for it in tm_new_accounts:
        full_tm_rows.append({
            'code': it['code'],
            'name': it['name'],
            'type': it['type'],
            'attr': it['attr'],
            'dr_cr': it['dr_cr'],
            'tm_code': it['tm_code'],
            'tm_item': it['tm_item'],
            'note': it['note']
        })

    # Các TK có sẵn đã được ánh xạ
    for code, tm_c, tm_i, note_str in existing_tm_mappings:
        acc_info = all_accounts.get(code)
        if acc_info:
            full_tm_rows.append({
                'code': code,
                'name': acc_info['name'],
                'type': acc_info['type'],
                'attr': acc_info['attr'],
                'dr_cr': acc_info['dr_cr'],
                'tm_code': tm_c,
                'tm_item': tm_i,
                'note': note_str
            })

    # Sắp xếp theo Mã Biểu mẫu Thuyết minh rồi đến Mã TK
    full_tm_rows.sort(key=lambda x: (x['tm_code'], x['code']))

    r_tm = 2
    for idx, row in enumerate(full_tm_rows, 1):
        c1 = ws_tm.cell(r_tm, 1, idx)
        c1.alignment = align_center
        c1.font = font_regular

        c2 = ws_tm.cell(r_tm, 2, row['code'])
        c2.alignment = align_center
        c2.font = font_code
        c2.number_format = '@'

        c3 = ws_tm.cell(r_tm, 3, row['name'])
        c3.alignment = align_left
        c3.font = font_bold if row['type'] == 'TK Thuyết minh' else font_regular

        c4 = ws_tm.cell(r_tm, 4, row['type'])
        c4.alignment = align_center
        if row['type'] == 'TK Thuyết minh':
            c4.fill = fill_thuyet_minh; c4.font = font_thuyet_minh
        elif row['type'] == 'TK Hệ thống':
            c4.fill = fill_he_thong; c4.font = font_he_thong
        elif row['type'] == 'TK Bắt buộc phải có':
            c4.fill = fill_bat_buoc; c4.font = font_bat_buoc
        elif row['type'] == 'TK Phải chi tiết':
            c4.fill = fill_chi_tiet; c4.font = font_chi_tiet
        elif row['type'] == 'TK Đặc thù của HPG':
            c4.fill = fill_dac_thu; c4.font = font_dac_thu
        else:
            c4.fill = fill_tt99; c4.font = font_tt99

        c5 = ws_tm.cell(r_tm, 5, row['attr'])
        c5.alignment = align_center
        c5.font = font_regular

        c6 = ws_tm.cell(r_tm, 6, row['dr_cr'])
        c6.alignment = align_center
        c6.font = font_regular

        c7 = ws_tm.cell(r_tm, 7, row['tm_code'])
        c7.alignment = align_center
        c7.font = font_bold

        c8 = ws_tm.cell(r_tm, 8, row['tm_item'])
        c8.alignment = align_left
        c8.font = font_regular

        c9 = ws_tm.cell(r_tm, 9, row['note'])
        c9.alignment = align_left
        c9.font = font_regular

        for c_idx in range(1, 10):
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

    # =========================================================================
    # SHEET 4: TK_Dac_Thu_HPG (Sao chép nguyên vẹn từ sheet gốc)
    # =========================================================================
    ws_dt_in = wb_in['TK_Dac_Thu_HPG']
    ws_dt = wb_out.create_sheet('TK_Dac_Thu_HPG')
    ws_dt.views.sheetView[0].showGridLines = True

    for c in range(1, ws_dt_in.max_column + 1):
        cell_val = ws_dt_in.cell(1, c).value
        cell_out = ws_dt.cell(1, c, cell_val)
        cell_out.font = header_font
        cell_out.fill = PatternFill(start_color='203764', end_color='203764', fill_type='solid')
        cell_out.alignment = align_center
        cell_out.border = thin_border
    ws_dt.row_dimensions[1].height = 26

    for r in range(2, ws_dt_in.max_row + 1):
        for c in range(1, ws_dt_in.max_column + 1):
            val = ws_dt_in.cell(r, c).value
            cell_out = ws_dt.cell(r, c, val)
            cell_out.border = thin_border
            if c == 1:
                cell_out.font = font_code
                cell_out.alignment = align_center
                cell_out.number_format = '@'
            elif c == 2:
                cell_out.font = font_bold
                cell_out.alignment = align_left
            elif c in [3, 4]:
                cell_out.font = font_regular
                cell_out.alignment = align_center
            elif c == 5:
                cell_out.font = font_bold
                cell_out.alignment = align_left
            else:
                cell_out.font = font_regular
                cell_out.alignment = align_left
            
            if r % 2 == 1:
                cell_out.fill = zebra_fill
        ws_dt.row_dimensions[r].height = 20

    ws_dt.freeze_panes = 'A2'
    ws_dt.auto_filter.ref = f'A1:F{ws_dt_in.max_row}'
    ws_dt.column_dimensions['A'].width = 18
    ws_dt.column_dimensions['B'].width = 65
    ws_dt.column_dimensions['C'].width = 12
    ws_dt.column_dimensions['D'].width = 12
    ws_dt.column_dimensions['E'].width = 25
    ws_dt.column_dimensions['F'].width = 65

    # =========================================================================
    # SHEET 5: TK_Bat_Buoc (Sao chép nguyên vẹn từ sheet gốc)
    # =========================================================================
    ws_bb_in = wb_in['TK_Bat_Buoc']
    ws_bb_out = wb_out.create_sheet('TK_Bat_Buoc')
    ws_bb_out.views.sheetView[0].showGridLines = True

    for c in range(1, ws_bb_in.max_column + 1):
        cell_val = ws_bb_in.cell(1, c).value
        cell_out = ws_bb_out.cell(1, c, cell_val)
        cell_out.font = header_font
        cell_out.fill = PatternFill(start_color='B25900', end_color='B25900', fill_type='solid')
        cell_out.alignment = align_center
        cell_out.border = thin_border
    ws_bb_out.row_dimensions[1].height = 26

    for r in range(2, ws_bb_in.max_row + 1):
        for c in range(1, ws_bb_in.max_column + 1):
            val = ws_bb_in.cell(r, c).value
            cell_out = ws_bb_out.cell(r, c, val)
            cell_out.border = thin_border
            if c == 1:
                cell_out.font = font_code
                cell_out.alignment = align_center
                cell_out.number_format = '@'
            elif c == 2:
                cell_out.font = font_bold
                cell_out.alignment = align_left
            elif c in [3, 4]:
                cell_out.font = font_regular
                cell_out.alignment = align_center
            else:
                cell_out.font = font_regular
                cell_out.alignment = align_left
            
            if r % 2 == 1:
                cell_out.fill = zebra_fill
        ws_bb_out.row_dimensions[r].height = 20

    ws_bb_out.freeze_panes = 'A2'
    ws_bb_out.auto_filter.ref = f'A1:E{ws_bb_in.max_row}'
    ws_bb_out.column_dimensions['A'].width = 18
    ws_bb_out.column_dimensions['B'].width = 65
    ws_bb_out.column_dimensions['C'].width = 12
    ws_bb_out.column_dimensions['D'].width = 12
    ws_bb_out.column_dimensions['E'].width = 65

    # =========================================================================
    # SHEET 6: TK_Phai_Chi_Tiet (Sao chép nguyên vẹn từ sheet gốc)
    # =========================================================================
    ws_ct_in = wb_in['TK_Phai_Chi_Tiet']
    ws_ct_out = wb_out.create_sheet('TK_Phai_Chi_Tiet')
    ws_ct_out.views.sheetView[0].showGridLines = True

    for c in range(1, ws_ct_in.max_column + 1):
        cell_val = ws_ct_in.cell(1, c).value
        cell_out = ws_ct_out.cell(1, c, cell_val)
        cell_out.font = header_font
        cell_out.fill = PatternFill(start_color='375623', end_color='375623', fill_type='solid')
        cell_out.alignment = align_center
        cell_out.border = thin_border
    ws_ct_out.row_dimensions[1].height = 26

    for r in range(2, ws_ct_in.max_row + 1):
        for c in range(1, ws_ct_in.max_column + 1):
            val = ws_ct_in.cell(r, c).value
            cell_out = ws_ct_out.cell(r, c, val)
            cell_out.border = thin_border
            if c == 1:
                cell_out.font = font_code
                cell_out.alignment = align_center
                cell_out.number_format = '@'
            elif c == 2:
                cell_out.font = font_bold
                cell_out.alignment = align_left
            elif c in [3, 4]:
                cell_out.font = font_regular
                cell_out.alignment = align_center
            else:
                cell_out.font = font_regular
                cell_out.alignment = align_left
            
            if r % 2 == 1:
                cell_out.fill = zebra_fill
        ws_ct_out.row_dimensions[r].height = 20

    ws_ct_out.freeze_panes = 'A2'
    ws_ct_out.auto_filter.ref = f'A1:E{ws_ct_in.max_row}'
    ws_ct_out.column_dimensions['A'].width = 18
    ws_ct_out.column_dimensions['B'].width = 65
    ws_ct_out.column_dimensions['C'].width = 12
    ws_ct_out.column_dimensions['D'].width = 12
    ws_ct_out.column_dimensions['E'].width = 65

    # =========================================================================
    # SHEET 7: TK_He_Thong (Sao chép nguyên vẹn từ sheet gốc)
    # =========================================================================
    ws_ht_in = wb_in['TK_He_Thong']
    ws_ht_out = wb_out.create_sheet('TK_He_Thong')
    ws_ht_out.views.sheetView[0].showGridLines = True

    for c in range(1, ws_ht_in.max_column + 1):
        cell_val = ws_ht_in.cell(1, c).value
        cell_out = ws_ht_out.cell(1, c, cell_val)
        cell_out.font = header_font
        cell_out.fill = PatternFill(start_color='C65911', end_color='C65911', fill_type='solid')
        cell_out.alignment = align_center
        cell_out.border = thin_border
    ws_ht_out.row_dimensions[1].height = 26

    for r in range(2, ws_ht_in.max_row + 1):
        for c in range(1, ws_ht_in.max_column + 1):
            val = ws_ht_in.cell(r, c).value
            cell_out = ws_ht_out.cell(r, c, val)
            cell_out.border = thin_border
            if c == 1:
                cell_out.font = font_code
                cell_out.alignment = align_center
                cell_out.number_format = '@'
            elif c == 2:
                cell_out.font = font_bold
                cell_out.alignment = align_left
            elif c in [3, 4]:
                cell_out.font = font_regular
                cell_out.alignment = align_center
            else:
                cell_out.font = font_regular
                cell_out.alignment = align_left
            
            if r % 2 == 1:
                cell_out.fill = zebra_fill
        ws_ht_out.row_dimensions[r].height = 20

    ws_ht_out.freeze_panes = 'A2'
    ws_ht_out.auto_filter.ref = f'A1:E{ws_ht_in.max_row}'
    ws_ht_out.column_dimensions['A'].width = 18
    ws_ht_out.column_dimensions['B'].width = 65
    ws_ht_out.column_dimensions['C'].width = 12
    ws_ht_out.column_dimensions['D'].width = 12
    ws_ht_out.column_dimensions['E'].width = 60

    # =========================================================================
    # LƯU WORKBOOK
    # =========================================================================
    wb_out.save(sync_file)
    print(f'1. ĐÃ LƯU BẢN ĐỒNG BỘ: {sync_file} (Kích thước: {os.path.getsize(sync_file)} bytes)')

    wb_out.save(out_file_v2)
    print(f'2. ĐÃ LƯU BẢN V2: {out_file_v2} (Kích thước: {os.path.getsize(out_file_v2)} bytes)')

    try:
        wb_out.save(out_file)
        print(f'3. ĐÃ GHI ĐÈ THÀNH CÔNG: {out_file} (Kích thước: {os.path.getsize(out_file)} bytes)')
    except PermissionError:
        print(f'3. CẢNH BÁO: {out_file} đang bị mở bởi Excel. Bản cập nhật mới nhất đã sẵn sàng tại {out_file_v2} và {sync_file}.')

if __name__ == '__main__':
    run()
