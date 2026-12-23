# -*- coding: utf-8 -*-
"""
Script tạo tệp Excel GroupCoA_HPG.xlsx
Dự án: Chuẩn hóa Group CoA Tập đoàn Hòa Phát (HPG) theo TT99/2025/TT-BTC & CFS
Căn cứ: Checklist_GroupCoA_Ref.xlsx & Dữ liệu nguồn Danh muc TKKT
"""

import os
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def build_group_coa_hpg():
    base_dir = r'c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Skill-GroupCoA Generator'
    ref_file = os.path.join(base_dir, 'Checklist_GroupCoA_Ref.xlsx')
    out_dir = os.path.join(base_dir, 'Output', 'HPG')
    os.makedirs(out_dir, exist_ok=True)
    out_file = os.path.join(out_dir, 'GroupCoA_HPG.xlsx')

    print(f'Nạp dữ liệu từ: {ref_file}')
    wb_ref = openpyxl.load_workbook(ref_file, data_only=True)

    # 1. Đọc danh sách TK Hệ thống (18 TK)
    ws_ht = wb_ref['TK Hệ thống']
    ht_dict = {}
    for r in range(2, ws_ht.max_row + 1):
        c = str(ws_ht.cell(r, 1).value or '').strip()
        if c:
            ht_dict[c] = {
                'code': c,
                'name': str(ws_ht.cell(r, 2).value or '').strip(),
                'attr': str(ws_ht.cell(r, 3).value or '').strip(),
                'dr_cr': str(ws_ht.cell(r, 4).value or '').strip().replace('\u200b', ''),
                'off_bs': str(ws_ht.cell(r, 5).value or 'False').strip(),
                'active': str(ws_ht.cell(r, 6).value or 'True').strip(),
                'valid_from': str(ws_ht.cell(r, 7).value or '01/01/2025').strip(),
                'type': 'TK Hệ thống',
                'note': 'TK Hệ thống CFS - Phục vụ tự động hóa bút toán hợp nhất BCTC'
            }
    print(f'TK Hệ thống: {len(ht_dict)} TK')

    # 2. Đọc danh sách TK Bắt buộc phải có (48 TK)
    ws_bb = wb_ref['TK Bắt buộc phải có']
    bb_dict = {}
    for r in range(2, ws_bb.max_row + 1):
        c = str(ws_bb.cell(r, 1).value or '').strip()
        n = str(ws_bb.cell(r, 2).value or '').strip()
        if c:
            bb_dict[c] = n
    print(f'TK Bắt buộc phải có: {len(bb_dict)} TK')

    # 3. Đọc danh sách TK Phải chi tiết (34 TK)
    ws_ct = wb_ref['TK Phải chi tiết']
    ct_dict = {}
    for r in range(2, ws_ct.max_row + 1):
        c = str(ws_ct.cell(r, 1).value or '').strip()
        n = str(ws_ct.cell(r, 2).value or '').strip()
        if c:
            ct_dict[c] = n
    print(f'TK Phải chi tiết: {len(ct_dict)} TK')

    # 4. Đọc danh sách chuẩn từ GroupCoA_Ref (605 TK)
    ws_ref = wb_ref['GroupCoA_Ref']
    ref_dict = {}
    for r in range(2, ws_ref.max_row + 1):
        c = str(ws_ref.cell(r, 1).value or '').strip()
        if c:
            ref_dict[c] = {
                'code': c,
                'name': str(ws_ref.cell(r, 2).value or '').strip(),
                'attr': str(ws_ref.cell(r, 3).value or '').strip(),
                'dr_cr': str(ws_ref.cell(r, 4).value or '').strip().replace('\u200b', ''),
                'off_bs': str(ws_ref.cell(r, 5).value or 'False').strip(),
                'active': str(ws_ref.cell(r, 6).value or 'True').strip(),
                'valid_from': str(ws_ref.cell(r, 7).value or '01/01/2025').strip(),
            }
    print(f'GroupCoA_Ref: {len(ref_dict)} TK')

    # Hàm xác định thuộc tính & bên dư chuẩn theo mã TK
    def infer_attr_and_drcr(code):
        p1 = code[0]
        p2 = code[:2]
        p3 = code[:3]
        p4 = code[:4]

        # Mặc định theo chữ số đầu
        if p1 == '1':
            attr = 'A'
            dr_cr = 'Dr'
        elif p1 == '2':
            attr = 'A'
            # Hao mòn 214, Dự phòng 229 mang số dư Có
            if p3 in ['214', '229']:
                dr_cr = 'Cr'
            else:
                dr_cr = 'Dr'
        elif p1 == '3':
            attr = 'L'
            # Trả trước cho người bán 3312 mang số dư Nợ
            if p4 == '3312':
                dr_cr = 'Dr'
            else:
                dr_cr = 'Cr'
        elif p1 == '4':
            attr = 'E'
            # Cổ phiếu quỹ 419 mang số dư Nợ
            if p3 == '419':
                dr_cr = 'Dr'
            else:
                dr_cr = 'Cr'
        elif p1 == '5':
            attr = 'R'
            # Giảm trừ doanh thu 521 mang số dư Nợ
            if p3 == '521':
                dr_cr = 'Dr'
            else:
                dr_cr = 'Cr'
        elif p1 == '6':
            attr = 'Exp'
            dr_cr = 'Dr'
        elif p1 == '7':
            attr = 'R'
            dr_cr = 'Cr'
        elif p1 == '8':
            attr = 'Exp'
            dr_cr = 'Dr'
        elif p1 == '9':
            attr = 'Exp'
            dr_cr = 'Dr'
        else:
            attr = 'A'
            dr_cr = 'Dr'
        return attr, dr_cr

    # 5. Danh mục các Tài khoản Đặc thù của HPG (TK Đặc thù của HPG)
    # Được xây dựng chuyên sâu từ khảo sát 34 bộ sổ công ty con thuộc 4 khối ngành của HPG
    hpg_specific_accounts = [
        # --- KHỐI GANG THÉP & KHAI KHOÁNG ---
        {
            'code': '15210110',
            'name': 'Nguyên liệu quặng sắt (Quặng vê viên, quặng tinh, quặng cục)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép & Khai khoáng: Quặng mỏ An Thông, Mitraco, nhập khẩu cho lò cao Hải Dương, Dung Quất'
        },
        {
            'code': '15210120',
            'name': 'Nguyên liệu than mỡ luyện cốc và than PCI',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Phục vụ nhà máy luyện than cốc và luyện gang Hải Dương, Dung Quất'
        },
        {
            'code': '15210130',
            'name': 'Phụ gia luyện kim (Đá vôi, đôlômit, hợp kim sắt Ferro)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Hợp kim sắt Dung Quất (G3C) và các mỏ phụ trợ'
        },
        {
            'code': '15210140',
            'name': 'Phế liệu sắt thép thu hồi và mua ngoài',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Nguyên liệu lò cao và lò thổi luyện thép'
        },
        {
            'code': '15410110',
            'name': 'Chi phí SXKD dở dang - Luyện gang và Luyện thép (Phôi thép)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Chi phí dở dang chu trình luyện kim sản xuất phôi'
        },
        {
            'code': '15410120',
            'name': 'Chi phí SXKD dở dang - Cán thép xây dựng và thép cuộn HRC',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Dở dang phân xưởng cán nóng HRC Dung Quất và cán thép XD'
        },
        {
            'code': '15410130',
            'name': 'Chi phí SXKD dở dang - Ray và thép đặc biệt (Ray đường sắt, PC Strand)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Ray và Thép đặc biệt Hòa Phát Dung Quất (G3L)'
        },
        {
            'code': '15510110',
            'name': 'Thành phẩm phôi thép (Phôi vuông, Phôi dẹt)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Bán thương phẩm hoặc chuyển cán thép'
        },
        {
            'code': '15510120',
            'name': 'Thành phẩm thép xây dựng (Thép thanh vằn, thép cuộn xây dựng)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Thép Hòa Phát Hải Dương, Hưng Yên, Dung Quất'
        },
        {
            'code': '15510130',
            'name': 'Thành phẩm thép cuộn cán nóng (HRC)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Thép cuộn cán nóng Dung Quất (G3A)'
        },
        {
            'code': '15510140',
            'name': 'Thành phẩm Ray đường sắt và thép đặc biệt (PC Strand, rút dây)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Công ty CP Ray và Thép đặc biệt HPDQ (G3L)'
        },
        {
            'code': '15510150',
            'name': 'Thành phẩm phụ phẩm luyện kim (Than cốc, xỉ lò S95, nhiệt điện dư)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Năng lượng Hòa Phát (G2B), xỉ hạt lò cao nghiền mịn S95'
        },
        {
            'code': '15510160',
            'name': 'Thành phẩm kết cấu thép và phụ kiện cơ khí chế tạo',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Cơ khí: Chế tạo thiết bị HPDQ (G3K-CTTB) & Phụ kiện cơ khí (G3K-PKCK)'
        },
        {
            'code': '51110110',
            'name': 'Doanh thu bán phôi thép',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Doanh thu thương phẩm phôi'
        },
        {
            'code': '51110120',
            'name': 'Doanh thu bán thép xây dựng',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Doanh thu thép cây, thép cuộn'
        },
        {
            'code': '51110130',
            'name': 'Doanh thu bán thép cuộn cán nóng (HRC)',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Doanh thu thép cuộn cán nóng Dung Quất'
        },
        {
            'code': '51110140',
            'name': 'Doanh thu bán Ray và thép đặc biệt',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Ray tàu hỏa, thép ứng suất trước'
        },
        {
            'code': '51110150',
            'name': 'Doanh thu bán than cốc, xỉ hạt lò cao và nhiệt điện',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Năng lượng & Phụ phẩm luyện kim'
        },
        {
            'code': '63210110',
            'name': 'Giá vốn bán phôi thép',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Giá vốn thương mại phôi thép'
        },
        {
            'code': '63210120',
            'name': 'Giá vốn bán thép xây dựng',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Giá vốn thép xây dựng'
        },
        {
            'code': '63210130',
            'name': 'Giá vốn bán thép cuộn cán nóng (HRC)',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Giá vốn HRC Dung Quất'
        },
        {
            'code': '63210140',
            'name': 'Giá vốn bán Ray và thép đặc biệt',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Thép: Giá vốn Ray và thép kỹ thuật cao'
        },
        {
            'code': '63210150',
            'name': 'Giá vốn bán than cốc, xỉ hạt lò cao và nhiệt điện',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Năng lượng & Phụ phẩm'
        },
        {
            'code': '51130030',
            'name': 'Doanh thu dịch vụ cảng biển (Bốc dỡ hàng hóa, hoa tiêu, lai dắt, lưu bãi)',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Cảng: Cảng tổng hợp Hòa Phát Dung Quất (G3F)'
        },
        {
            'code': '51130035',
            'name': 'Doanh thu dịch vụ logistics và Cảng cạn ICD',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Logistics: Công ty CP Đầu tư ICD Dung Quất (G3L-ICD)'
        },
        {
            'code': '51130038',
            'name': 'Doanh thu dịch vụ lưu trú, ăn uống khách sạn Harmonia',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Dịch vụ: Công ty TNHH Harmonia (G3G)'
        },
        {
            'code': '63230030',
            'name': 'Giá vốn dịch vụ cảng biển, bốc dỡ và lưu bãi',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Cảng: Giá vốn dịch vụ khai thác cảng Dung Quất'
        },
        {
            'code': '63230035',
            'name': 'Giá vốn dịch vụ logistics và Cảng cạn ICD',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Logistics: Giá vốn ICD Dung Quất'
        },

        # --- KHỐI NÔNG NGHIỆP ---
        {
            'code': '21510010',
            'name': 'Tài sản sinh học chịu sự tác động/chi phối - Đàn heo giống, heo nái sinh sản',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Chuẩn hóa theo Thông tư 99/2025/TT-BTC'
        },
        {
            'code': '21510020',
            'name': 'Tài sản sinh học chịu sự tác động/chi phối - Đàn bò giống, bò sinh sản',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Chuẩn hóa theo Thông tư 99/2025/TT-BTC'
        },
        {
            'code': '21510030',
            'name': 'Tài sản sinh học chịu sự tác động/chi phối - Vườn cây lâu năm',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Vườn cây ăn trái, cây công nghiệp'
        },
        {
            'code': '21520010',
            'name': 'Tài sản sinh học không chịu sự tác động/chi phối',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: TT99/2025/TT-BTC'
        },
        {
            'code': '21450010',
            'name': 'Hao mòn tài sản sinh học (Mô hình giá gốc)',
            'attr': 'A', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Khấu hao đàn giống theo TT99'
        },
        {
            'code': '15410210',
            'name': 'Chi phí SXKD dở dang - Chăn nuôi heo thịt, heo giống',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Công ty TNHH MTV Chăn nuôi heo Hòa Phát'
        },
        {
            'code': '15410220',
            'name': 'Chi phí SXKD dở dang - Vỗ béo và chăn nuôi bò thịt (Bò Úc)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Trại bò Hòa Phát Thái Bình, Quảng Bình, Đồng Nai'
        },
        {
            'code': '15410230',
            'name': 'Chi phí SXKD dở dang - Chăn nuôi gia cầm, gà đẻ trứng',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Công ty TNHH MTV Gia cầm Hòa Phát (N20)'
        },
        {
            'code': '15410240',
            'name': 'Chi phí SXKD dở dang - Chế biến thức ăn chăn nuôi',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Các nhà máy TĂCN Hưng Yên, Đồng Nai, Long An'
        },
        {
            'code': '15510210',
            'name': 'Thành phẩm heo thịt và heo giống',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Thành phẩm xuất bán trại heo'
        },
        {
            'code': '15510220',
            'name': 'Thành phẩm bò thịt thương phẩm (Bò Úc)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Thành phẩm xuất chuồng bò thịt'
        },
        {
            'code': '15510230',
            'name': 'Thành phẩm trứng gà thương phẩm',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Trứng gà tươi Hòa Phát'
        },
        {
            'code': '15510240',
            'name': 'Thành phẩm thức ăn chăn nuôi',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Cám chăn nuôi thương hiệu Hòa Phát'
        },
        {
            'code': '51110210',
            'name': 'Doanh thu bán heo thịt và heo giống',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Doanh thu chăn nuôi heo'
        },
        {
            'code': '51110220',
            'name': 'Doanh thu bán bò thịt thương phẩm',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Doanh thu chăn nuôi bò Úc'
        },
        {
            'code': '51110230',
            'name': 'Doanh thu bán trứng gia cầm',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Doanh thu trứng gà'
        },
        {
            'code': '51110240',
            'name': 'Doanh thu bán thức ăn chăn nuôi',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Doanh thu thức ăn gia súc gia cầm'
        },
        {
            'code': '63210210',
            'name': 'Giá vốn bán heo thịt và heo giống',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Giá vốn heo'
        },
        {
            'code': '63210220',
            'name': 'Giá vốn bán bò thịt thương phẩm',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Giá vốn bò Úc'
        },
        {
            'code': '63210230',
            'name': 'Giá vốn bán trứng gia cầm',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Giá vốn trứng'
        },
        {
            'code': '63210240',
            'name': 'Giá vốn bán thức ăn chăn nuôi',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Nông nghiệp: Giá vốn cám'
        },

        # --- KHỐI ĐIỆN MÁY GIA DỤNG, ỐNG THÉP, TÔN MẠ, CONTAINER ---
        {
            'code': '15510310',
            'name': 'Thành phẩm ống thép đen, ống thép mạ kẽm, ống nhúng nóng',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Ống thép: Công ty TNHH Ống thép Hòa Phát (O10, O2A...)'
        },
        {
            'code': '15510320',
            'name': 'Thành phẩm tôn cuộn mạ kẽm, tôn lạnh, tôn mạ màu',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Tôn mạ: Công ty TNHH Tôn Hòa Phát'
        },
        {
            'code': '15510330',
            'name': 'Thành phẩm vỏ container tiêu chuẩn và container chuyên dụng',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Container: Công ty CP Sản xuất Container Hòa Phát (GAA)'
        },
        {
            'code': '15510340',
            'name': 'Thành phẩm điện máy gia dụng (Điều hòa, tủ đông, tủ mát, máy lọc nước)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Gia dụng: CP Điện máy gia dụng Hòa Phát Hà Nam (D2A, D10)'
        },
        {
            'code': '51110310',
            'name': 'Doanh thu bán ống thép các loại',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Ống thép'
        },
        {
            'code': '51110320',
            'name': 'Doanh thu bán tôn cuộn mạ kẽm, tôn mạ màu',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Tôn mạ'
        },
        {
            'code': '51110330',
            'name': 'Doanh thu bán vỏ container',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Container Hòa Phát'
        },
        {
            'code': '51110340',
            'name': 'Doanh thu bán sản phẩm điện máy gia dụng',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Điện máy gia dụng'
        },
        {
            'code': '63210310',
            'name': 'Giá vốn bán ống thép các loại',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Ống thép'
        },
        {
            'code': '63210320',
            'name': 'Giá vốn bán tôn mạ các loại',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Tôn mạ'
        },
        {
            'code': '63210330',
            'name': 'Giá vốn bán vỏ container',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Container'
        },
        {
            'code': '63210340',
            'name': 'Giá vốn bán sản phẩm điện máy gia dụng',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Điện máy gia dụng'
        },
        {
            'code': '35210020',
            'name': 'Dự phòng bảo hành sản phẩm điện máy gia dụng - Ngắn hạn',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Gia dụng: Trích lập bảo hành điều hòa, tủ đông, máy lọc nước (D2A)'
        },
        {
            'code': '35220020',
            'name': 'Dự phòng bảo hành sản phẩm điện máy gia dụng - Dài hạn',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Gia dụng: Cam kết bảo hành trên 12 tháng'
        },
        {
            'code': '52110020',
            'name': 'Chiết khấu thương mại đại lý phân phối (Gia dụng, Ống thép, Tôn mạ)',
            'attr': 'R', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Chiết khấu doanh số kênh bán hàng đại lý'
        },
        {
            'code': '64150020',
            'name': 'Chi phí bảo hành sản phẩm gia dụng thực tế phát sinh',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối Gia dụng: Chi phí linh kiện thay thế, công bảo hành'
        },

        # --- KHỐI BẤT ĐỘNG SẢN & HẠ TẦNG KHU CÔNG NGHIỆP ---
        {
            'code': '21710010',
            'name': 'Bất động sản đầu tư cho thuê - Nhà và công trình kiến trúc',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối BĐS: Cho thuê văn phòng, mặt bằng thương mại T0A, B00, Golden Gain'
        },
        {
            'code': '21710020',
            'name': 'Bất động sản đầu tư cho thuê - Cơ sở hạ tầng Khu công nghiệp',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Hạ tầng KCN Phố Nối A, Hòa Mạc, KCN số 6, Đồng Phúc...'
        },
        {
            'code': '21720010',
            'name': 'Bất động sản đầu tư nắm giữ chờ tăng giá',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối BĐS: Quỹ đất dự án'
        },
        {
            'code': '21470010',
            'name': 'Hao mòn BĐS đầu tư - Nhà và công trình kiến trúc',
            'attr': 'A', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối BĐS: Khấu hao nhà cho thuê'
        },
        {
            'code': '21470020',
            'name': 'Hao mòn BĐS đầu tư - Cơ sở hạ tầng Khu công nghiệp',
            'attr': 'A', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Khấu hao cơ sở hạ tầng KCN'
        },
        {
            'code': '24120020',
            'name': 'Chi phí XDCB dở dang - Dự án đầu tư xây dựng hạ tầng KCN',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Thi công san nền, giao thông, cấp thoát nước KCN'
        },
        {
            'code': '33870010',
            'name': 'Doanh thu chưa thực hiện ngắn hạn (Thuê hạ tầng KCN phân bổ <= 12 tháng)',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Phân bổ định kỳ trong niên độ tài chính'
        },
        {
            'code': '33870020',
            'name': 'Doanh thu chưa thực hiện dài hạn (Tiền thuê đất, hạ tầng KCN nhận trước 30-50 năm)',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Phân định triệt để dài hạn theo TT99/2025/TT-BTC'
        },
        {
            'code': '51120010',
            'name': 'Doanh thu kinh doanh hạ tầng Khu công nghiệp và cho thuê đất KCN',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Doanh thu cho thuê đất và hạ tầng KCN'
        },
        {
            'code': '51130040',
            'name': 'Doanh thu dịch vụ xử lý nước thải và quản lý vận hành KCN',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Dịch vụ bảo dưỡng, điện nước, trạm xử lý nước thải'
        },
        {
            'code': '63220010',
            'name': 'Giá vốn kinh doanh hạ tầng Khu công nghiệp và cho thuê đất KCN',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Giá vốn chuyển nhượng/thuê đất KCN'
        },
        {
            'code': '63230040',
            'name': 'Giá vốn dịch vụ xử lý nước thải và quản lý vận hành KCN',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Khối KCN: Chi phí vận hành nhà máy xử lý nước thải KCN'
        },

        # --- GIAO DỊCH & CÔNG NỢ NỘI BỘ TẬP ĐOÀN HPG (PHỤC VỤ CFS) ---
        {
            'code': '13610010',
            'name': 'Phải thu nội bộ về vốn kinh doanh',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Cấp vốn lưu động cho đơn vị trực thuộc'
        },
        {
            'code': '13620010',
            'name': 'Phải thu nội bộ về chênh lệch tỷ giá',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Điều chuyển CLTG phát sinh'
        },
        {
            'code': '13630010',
            'name': 'Phải thu nội bộ về chi phí đi vay đủ điều kiện được vốn hoá',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Chi phí lãi vay vốn hóa dự án Dung Quất, KCN'
        },
        {
            'code': '13680010',
            'name': 'Phải thu nội bộ về mua bán hàng hóa, dịch vụ - Ngắn hạn',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Phải thu mua bán phôi, thép, quặng, than cốc, dịch vụ cảng'
        },
        {
            'code': '13680020',
            'name': 'Phải thu nội bộ dài hạn (Kỳ hạn còn lại > 12 tháng)',
            'attr': 'A', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Cho vay và công nợ nội bộ dài hạn'
        },
        {
            'code': '33610010',
            'name': 'Phải trả nội bộ về vốn kinh doanh',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Nhận vốn điều chuyển từ Công ty Mẹ T0A'
        },
        {
            'code': '33680010',
            'name': 'Phải trả nội bộ về mua bán hàng hóa, dịch vụ - Ngắn hạn',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Phải trả mua hàng hóa nội bộ chuỗi giá trị'
        },
        {
            'code': '33680020',
            'name': 'Phải trả nội bộ dài hạn (Kỳ hạn còn lại > 12 tháng)',
            'attr': 'L', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Nợ vay nội bộ dài hạn'
        },
        {
            'code': '51110020',
            'name': 'Doanh thu bán hàng và cung cấp dịch vụ nội bộ Tập đoàn',
            'attr': 'R', 'dr_cr': 'Cr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Bắt buộc để tự động hóa bút toán khử trùng doanh thu CFS'
        },
        {
            'code': '63210020',
            'name': 'Giá vốn hàng bán và cung cấp dịch vụ nội bộ Tập đoàn',
            'attr': 'Exp', 'dr_cr': 'Dr', 'off_bs': 'False', 'active': 'True', 'valid_from': '01/01/2025',
            'type': 'TK Đặc thù của HPG',
            'note': 'Giao dịch nội bộ HPG: Bắt buộc để tự động hóa bút toán khử trùng giá vốn CFS'
        }
    ]
    print(f'TK Đặc thù của HPG thiết kế: {len(hpg_specific_accounts)} TK')

    # 6. Tổng hợp toàn bộ danh mục tài khoản GroupCoA_HPG
    # Thứ tự ưu tiên phân loại Loại TK nghiêm ngặt:
    # 1. TK Hệ thống (HT)
    # 2. TK Bắt buộc phải có (BB)
    # 3. TK Phải chi tiết (CT)
    # 4. TK Đặc thù của HPG (HPG)
    # 5. TK Chuẩn TT99 (REF)

    master_coa = {}

    # Bước A: Nạp toàn bộ tài khoản từ GroupCoA_Ref làm nền tảng
    for code, info in ref_dict.items():
        master_coa[code] = {
            'code': code,
            'name': info['name'],
            'type': 'TK Chuẩn TT99',
            'attr': info['attr'],
            'dr_cr': info['dr_cr'],
            'off_bs': info['off_bs'],
            'active': info['active'],
            'valid_from': info['valid_from'],
            'note': 'Chuẩn mực kế toán TT99/2025/TT-BTC'
        }

    # Bước B: Nạp & Ghi đè TK Phải chi tiết
    for code, name in ct_dict.items():
        attr, dr_cr = infer_attr_and_drcr(code)
        if code in master_coa:
            master_coa[code]['type'] = 'TK Phải chi tiết'
            master_coa[code]['name'] = name # Cập nhật tên chuẩn theo sheet TK Phải chi tiết
            master_coa[code]['note'] = 'TK Phải chi tiết trên PMKT đơn vị thành viên'
        else:
            master_coa[code] = {
                'code': code,
                'name': name,
                'type': 'TK Phải chi tiết',
                'attr': attr,
                'dr_cr': dr_cr,
                'off_bs': 'False',
                'active': 'True',
                'valid_from': '01/01/2025',
                'note': 'TK Phải chi tiết trên PMKT đơn vị thành viên (Bổ sung từ Sheet Phải chi tiết)'
            }

    # Bước C: Nạp & Ghi đè TK Bắt buộc phải có (ưu tiên cao hơn Phải chi tiết)
    for code, name in bb_dict.items():
        attr, dr_cr = infer_attr_and_drcr(code)
        if code in master_coa:
            master_coa[code]['type'] = 'TK Bắt buộc phải có'
            master_coa[code]['name'] = name
            master_coa[code]['note'] = 'TK Bắt buộc phải có của Tập đoàn Hòa Phát'
        else:
            master_coa[code] = {
                'code': code,
                'name': name,
                'type': 'TK Bắt buộc phải có',
                'attr': attr,
                'dr_cr': dr_cr,
                'off_bs': 'False',
                'active': 'True',
                'valid_from': '01/01/2025',
                'note': 'TK Bắt buộc phải có của Tập đoàn Hòa Phát (Bổ sung từ Sheet Bắt buộc)'
            }

    # Bước D: Nạp & Ghi đè TK Hệ thống (ưu tiên cao nhất trong các nhóm chuẩn)
    for code, info in ht_dict.items():
        master_coa[code] = {
            'code': code,
            'name': info['name'],
            'type': 'TK Hệ thống',
            'attr': info['attr'],
            'dr_cr': info['dr_cr'],
            'off_bs': info['off_bs'],
            'active': info['active'],
            'valid_from': info['valid_from'],
            'note': info['note']
        }

    # Bước E: Nạp các TK Đặc thù của HPG
    for item in hpg_specific_accounts:
        code = item['code']
        # Nếu tài khoản đã có, cập nhật hoặc giữ loại đặc thù nếu không phải hệ thống
        if code in master_coa:
            if master_coa[code]['type'] not in ['TK Hệ thống', 'TK Bắt buộc phải có']:
                master_coa[code]['type'] = 'TK Đặc thù của HPG'
                master_coa[code]['name'] = item['name']
                master_coa[code]['note'] = item['note']
        else:
            master_coa[code] = {
                'code': code,
                'name': item['name'],
                'type': 'TK Đặc thù của HPG',
                'attr': item['attr'],
                'dr_cr': item['dr_cr'],
                'off_bs': item['off_bs'],
                'active': item['active'],
                'valid_from': item['valid_from'],
                'note': item['note']
            }

    # Sắp xếp toàn bộ tài khoản tăng dần theo mã 8 chữ số
    sorted_codes = sorted(master_coa.keys())
    print(f'TỔNG SỐ TÀI KHOẢN TRONG GROUP CoA HPG: {len(sorted_codes)} TK')

    # Thống kê theo Loại TK
    type_counts = {}
    for c in sorted_codes:
        t = master_coa[c]['type']
        type_counts[t] = type_counts.get(t, 0) + 1

    print('Phân bổ theo Loại TK:')
    for t, cnt in type_counts.items():
        print(f'  - {t}: {cnt} TK')

    # 7. Tạo Workbook Excel chuyên nghiệp GroupCoA_HPG.xlsx
    wb_out = openpyxl.Workbook()

    # Định dạng Style chuẩn mực
    header_fill = PatternFill(start_color='0A3871', end_color='0A3871', fill_type='solid')
    header_font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    
    subhead_fill = PatternFill(start_color='1E5084', end_color='1E5084', fill_type='solid')
    subhead_font = Font(name='Arial', size=9.5, bold=True, color='FFFFFF')

    title_font = Font(name='Arial', size=14, bold=True, color='0A3871')
    meta_font = Font(name='Arial', size=9, italic=True, color='555555')

    font_regular = Font(name='Arial', size=9, color='222222')
    font_bold = Font(name='Arial', size=9, bold=True, color='0A3871')
    font_code = Font(name='Arial', size=9.5, bold=True, color='0A3871')

    # Color badges for Loại TK
    fill_he_thong = PatternFill(start_color='E8F0FE', end_color='E8F0FE', fill_type='solid') # Blue tint
    font_he_thong = Font(name='Arial', size=8.5, bold=True, color='0A3871')

    fill_bat_buoc = PatternFill(start_color='FCE8E6', end_color='FCE8E6', fill_type='solid') # Red tint
    font_bat_buoc = Font(name='Arial', size=8.5, bold=True, color='C5221F')

    fill_chi_tiet = PatternFill(start_color='FEF7E0', end_color='FEF7E0', fill_type='solid') # Yellow tint
    font_chi_tiet = Font(name='Arial', size=8.5, bold=True, color='B06000')

    fill_dac_thu = PatternFill(start_color='E6F4EA', end_color='E6F4EA', fill_type='solid') # Green tint
    font_dac_thu = Font(name='Arial', size=8.5, bold=True, color='137333')

    fill_tt99 = PatternFill(start_color='F8F9FA', end_color='F8F9FA', fill_type='solid')
    font_tt99 = Font(name='Arial', size=8.5, color='555555')

    thin_border = Border(
        left=Side(style='thin', color='D0D7DE'),
        right=Side(style='thin', color='D0D7DE'),
        top=Side(style='thin', color='D0D7DE'),
        bottom=Side(style='thin', color='D0D7DE')
    )

    zebra_fill = PatternFill(start_color='FAFBFC', end_color='FAFBFC', fill_type='solid')

    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    align_right = Alignment(horizontal='right', vertical='center')

    # =========================================================================
    # SHEET 1: Group_CoA (Toàn bộ danh mục Group CoA Tập đoàn Hòa Phát)
    # =========================================================================
    ws_main = wb_out.active
    ws_main.title = 'GroupCoA_HPG'
    ws_main.views.sheetView[0].showGridLines = True

    # Tiêu đề bảng
    headers = [
        'Mã số Tài khoản',
        'Tên Tài khoản',
        'Loại TK',
        'Thuộc tính',
        'Bên Dư',
        'Ngoại Bảng',
        'Hoạt động?',
        'Hiệu lực Từ',
        'Khối ngành / Ghi chú áp dụng HPG'
    ]

    for col_idx, h_text in enumerate(headers, 1):
        cell = ws_main.cell(1, col_idx, h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border
    ws_main.row_dimensions[1].height = 28

    row_idx = 2
    for code in sorted_codes:
        acc = master_coa[code]
        ws_main.cell(row_idx, 1, acc['code']).number_format = '@' # Force Text format
        ws_main.cell(row_idx, 2, acc['name'])
        ws_main.cell(row_idx, 3, acc['type'])
        ws_main.cell(row_idx, 4, acc['attr'])
        ws_main.cell(row_idx, 5, acc['dr_cr'])
        ws_main.cell(row_idx, 6, acc['off_bs'])
        ws_main.cell(row_idx, 7, acc['active'])
        ws_main.cell(row_idx, 8, acc['valid_from'])
        ws_main.cell(row_idx, 9, acc['note'])

        # Căn lề & Font
        ws_main.cell(row_idx, 1).alignment = align_center
        ws_main.cell(row_idx, 1).font = font_code

        ws_main.cell(row_idx, 2).alignment = align_left
        ws_main.cell(row_idx, 2).font = font_regular

        ws_main.cell(row_idx, 3).alignment = align_center
        # Định dạng màu cho Loại TK
        t_val = acc['type']
        if t_val == 'TK Hệ thống':
            ws_main.cell(row_idx, 3).fill = fill_he_thong
            ws_main.cell(row_idx, 3).font = font_he_thong
        elif t_val == 'TK Bắt buộc phải có':
            ws_main.cell(row_idx, 3).fill = fill_bat_buoc
            ws_main.cell(row_idx, 3).font = font_bat_buoc
        elif t_val == 'TK Phải chi tiết':
            ws_main.cell(row_idx, 3).fill = fill_chi_tiet
            ws_main.cell(row_idx, 3).font = font_chi_tiet
        elif t_val == 'TK Đặc thù của HPG':
            ws_main.cell(row_idx, 3).fill = fill_dac_thu
            ws_main.cell(row_idx, 3).font = font_dac_thu
        else:
            ws_main.cell(row_idx, 3).fill = fill_tt99
            ws_main.cell(row_idx, 3).font = font_tt99

        for c_idx in range(4, 9):
            ws_main.cell(row_idx, c_idx).alignment = align_center if c_idx < 9 else align_left
            ws_main.cell(row_idx, c_idx).font = font_regular

        for c_idx in range(1, 10):
            ws_main.cell(row_idx, c_idx).border = thin_border
            if row_idx % 2 == 1 and c_idx != 3:
                ws_main.cell(row_idx, c_idx).fill = zebra_fill

        ws_main.row_dimensions[row_idx].height = 20
        row_idx += 1

    # Freeze header & Auto filter
    ws_main.freeze_panes = 'A2'
    ws_main.auto_filter.ref = f'A1:I{row_idx-1}'

    # Auto column widths
    col_widths = {
        1: 18,  # Mã TK
        2: 56,  # Tên TK
        3: 24,  # Loại TK
        4: 12,  # Thuộc tính
        5: 12,  # Bên Dư
        6: 14,  # Ngoại Bảng
        7: 14,  # Hoạt động?
        8: 15,  # Hiệu lực Từ
        9: 58   # Ghi chú / Khối ngành
    }
    for col_idx, width in col_widths.items():
        ws_main.column_dimensions[get_column_letter(col_idx)].width = width

    # =========================================================================
    # SHEET 2: TK_Dac_Thu_HPG (Chi tiết các tài khoản đặc thù HPG)
    # =========================================================================
    ws_dac_thu = wb_out.create_sheet('TK_Dac_Thu_HPG')
    ws_dac_thu.views.sheetView[0].showGridLines = True

    dt_headers = ['Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Khối Ngành Áp Dụng', 'Mô tả Nghiệp vụ & Đơn vị Thành viên Đại diện']
    for col_idx, h_text in enumerate(dt_headers, 1):
        cell = ws_dac_thu.cell(1, col_idx, h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border
    ws_dac_thu.row_dimensions[1].height = 28

    r_dt = 2
    for item in hpg_specific_accounts:
        ws_dac_thu.cell(r_dt, 1, item['code']).number_format = '@'
        ws_dac_thu.cell(r_dt, 1).alignment = align_center
        ws_dac_thu.cell(r_dt, 1).font = font_code

        ws_dac_thu.cell(r_dt, 2, item['name'])
        ws_dac_thu.cell(r_dt, 2).alignment = align_left
        ws_dac_thu.cell(r_dt, 2).font = font_regular

        ws_dac_thu.cell(r_dt, 3, item['attr']).alignment = align_center
        ws_dac_thu.cell(r_dt, 3).font = font_regular

        ws_dac_thu.cell(r_dt, 4, item['dr_cr']).alignment = align_center
        ws_dac_thu.cell(r_dt, 4).font = font_regular

        # Tách khối ngành từ note
        note_text = item['note']
        khoi = note_text.split(':')[0] if ':' in note_text else 'Toàn Tập đoàn'
        mo_ta = note_text.split(':')[1].strip() if ':' in note_text else note_text

        ws_dac_thu.cell(r_dt, 5, khoi).alignment = align_center
        ws_dac_thu.cell(r_dt, 5).font = font_bold

        ws_dac_thu.cell(r_dt, 6, mo_ta).alignment = align_left
        ws_dac_thu.cell(r_dt, 6).font = font_regular

        for c_idx in range(1, 7):
            ws_dac_thu.cell(r_dt, c_idx).border = thin_border
            if r_dt % 2 == 1:
                ws_dac_thu.cell(r_dt, c_idx).fill = zebra_fill

        ws_dac_thu.row_dimensions[r_dt].height = 20
        r_dt += 1

    ws_dac_thu.freeze_panes = 'A2'
    ws_dac_thu.auto_filter.ref = f'A1:F{r_dt-1}'
    ws_dac_thu.column_dimensions['A'].width = 18
    ws_dac_thu.column_dimensions['B'].width = 56
    ws_dac_thu.column_dimensions['C'].width = 12
    ws_dac_thu.column_dimensions['D'].width = 12
    ws_dac_thu.column_dimensions['E'].width = 30
    ws_dac_thu.column_dimensions['F'].width = 65

    # =========================================================================
    # SHEET 3: TK_Bat_Buoc (48 tài khoản bắt buộc phải có)
    # =========================================================================
    ws_bb_out = wb_out.create_sheet('TK_Bat_Buoc')
    ws_bb_out.views.sheetView[0].showGridLines = True
    bb_headers = ['Mã số Tài khoản', 'Tên Tài khoản Tập đoàn', 'Trạng thái trong GroupCoA_HPG', 'Ghi chú Nghiệp vụ']
    for col_idx, h_text in enumerate(bb_headers, 1):
        cell = ws_bb_out.cell(1, col_idx, h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border
    ws_bb_out.row_dimensions[1].height = 28

    r_bb = 2
    for code, name in bb_dict.items():
        ws_bb_out.cell(r_bb, 1, code).number_format = '@'
        ws_bb_out.cell(r_bb, 1).alignment = align_center
        ws_bb_out.cell(r_bb, 1).font = font_code

        ws_bb_out.cell(r_bb, 2, name).alignment = align_left
        ws_bb_out.cell(r_bb, 2).font = font_regular

        ws_bb_out.cell(r_bb, 3, '✔ Đã nạp đầy đủ 100%').alignment = align_center
        ws_bb_out.cell(r_bb, 3).font = font_dac_thu
        ws_bb_out.cell(r_bb, 3).fill = fill_dac_thu

        ws_bb_out.cell(r_bb, 4, 'Bắt buộc các đơn vị thành viên HPG phải mở trên PMKT').alignment = align_left
        ws_bb_out.cell(r_bb, 4).font = font_regular

        for c_idx in range(1, 5):
            ws_bb_out.cell(r_bb, c_idx).border = thin_border

        ws_bb_out.row_dimensions[r_bb].height = 20
        r_bb += 1

    ws_bb_out.freeze_panes = 'A2'
    ws_bb_out.auto_filter.ref = f'A1:D{r_bb-1}'
    ws_bb_out.column_dimensions['A'].width = 18
    ws_bb_out.column_dimensions['B'].width = 60
    ws_bb_out.column_dimensions['C'].width = 28
    ws_bb_out.column_dimensions['D'].width = 50

    # =========================================================================
    # SHEET 4: TK_Phai_Chi_Tiet (34 tài khoản phải chi tiết)
    # =========================================================================
    ws_ct_out = wb_out.create_sheet('TK_Phai_Chi_Tiet')
    ws_ct_out.views.sheetView[0].showGridLines = True
    ct_headers = ['Mã số Tài khoản', 'Tên Tài khoản Tập đoàn', 'Phân loại trong GroupCoA_HPG', 'Yêu cầu Chi tiết trên PMKT Đơn vị']
    for col_idx, h_text in enumerate(ct_headers, 1):
        cell = ws_ct_out.cell(1, col_idx, h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border
    ws_ct_out.row_dimensions[1].height = 28

    r_ct = 2
    for code, name in ct_dict.items():
        ws_ct_out.cell(r_ct, 1, code).number_format = '@'
        ws_ct_out.cell(r_ct, 1).alignment = align_center
        ws_ct_out.cell(r_ct, 1).font = font_code

        ws_ct_out.cell(r_ct, 2, name).alignment = align_left
        ws_ct_out.cell(r_ct, 2).font = font_regular

        # Kiểm tra xem tài khoản này trong GroupCoA thuộc loại nào
        actual_type = master_coa[code]['type']
        ws_ct_out.cell(r_ct, 3, actual_type).alignment = align_center
        if actual_type == 'TK Bắt buộc phải có':
            ws_ct_out.cell(r_ct, 3).font = font_bat_buoc
            ws_ct_out.cell(r_ct, 3).fill = fill_bat_buoc
        else:
            ws_ct_out.cell(r_ct, 3).font = font_chi_tiet
            ws_ct_out.cell(r_ct, 3).fill = fill_chi_tiet

        ws_ct_out.cell(r_ct, 4, 'Bắt buộc mở tiểu khoản chi tiết, không được hạch toán gộp lên TK mẹ').alignment = align_left
        ws_ct_out.cell(r_ct, 4).font = font_regular

        for c_idx in range(1, 5):
            ws_ct_out.cell(r_ct, c_idx).border = thin_border

        ws_ct_out.row_dimensions[r_ct].height = 20
        r_ct += 1

    ws_ct_out.freeze_panes = 'A2'
    ws_ct_out.auto_filter.ref = f'A1:D{r_ct-1}'
    ws_ct_out.column_dimensions['A'].width = 18
    ws_ct_out.column_dimensions['B'].width = 60
    ws_ct_out.column_dimensions['C'].width = 28
    ws_ct_out.column_dimensions['D'].width = 55

    # =========================================================================
    # SHEET 5: TK_He_Thong (18 tài khoản hệ thống CFS)
    # =========================================================================
    ws_ht_out = wb_out.create_sheet('TK_He_Thong')
    ws_ht_out.views.sheetView[0].showGridLines = True
    ht_headers = ['Mã số Tài khoản', 'Tên Tài khoản', 'Thuộc tính', 'Bên Dư', 'Chức năng Nghiệp vụ Hợp nhất CFS']
    for col_idx, h_text in enumerate(ht_headers, 1):
        cell = ws_ht_out.cell(1, col_idx, h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border
    ws_ht_out.row_dimensions[1].height = 28

    r_ht = 2
    for code, info in ht_dict.items():
        ws_ht_out.cell(r_ht, 1, code).number_format = '@'
        ws_ht_out.cell(r_ht, 1).alignment = align_center
        ws_ht_out.cell(r_ht, 1).font = font_code

        ws_ht_out.cell(r_ht, 2, info['name']).alignment = align_left
        ws_ht_out.cell(r_ht, 2).font = font_regular

        ws_ht_out.cell(r_ht, 3, info['attr']).alignment = align_center
        ws_ht_out.cell(r_ht, 3).font = font_regular

        ws_ht_out.cell(r_ht, 4, info['dr_cr']).alignment = align_center
        ws_ht_out.cell(r_ht, 4).font = font_regular

        ws_ht_out.cell(r_ht, 5, info['note']).alignment = align_left
        ws_ht_out.cell(r_ht, 5).font = font_regular

        for c_idx in range(1, 6):
            ws_ht_out.cell(r_ht, c_idx).border = thin_border
            if r_ht % 2 == 1:
                ws_ht_out.cell(r_ht, c_idx).fill = zebra_fill

        ws_ht_out.row_dimensions[r_ht].height = 20
        r_ht += 1

    ws_ht_out.freeze_panes = 'A2'
    ws_ht_out.auto_filter.ref = f'A1:E{r_ht-1}'
    ws_ht_out.column_dimensions['A'].width = 18
    ws_ht_out.column_dimensions['B'].width = 65
    ws_ht_out.column_dimensions['C'].width = 12
    ws_ht_out.column_dimensions['D'].width = 12
    ws_ht_out.column_dimensions['E'].width = 60

    # =========================================================================
    # SHEET 6: Summary (Dashboard Tổng quan & Ma trận Phân loại)
    # =========================================================================
    ws_sum = wb_out.create_sheet('Summary', 0) # Đặt làm sheet đầu tiên
    ws_sum.views.sheetView[0].showGridLines = True

    # Title block
    ws_sum.merge_cells('B2:G2')
    title_cell = ws_sum.cell(2, 2, 'TẬP ĐOÀN HÒA PHÁT (HPG) — HỆ THỐNG TÀI KHOẢN HỢP NHẤT (GROUP CoA)')
    title_cell.font = title_font
    title_cell.alignment = align_left

    ws_sum.merge_cells('B3:G3')
    sub_cell = ws_sum.cell(3, 2, 'Chuẩn hóa danh mục tài khoản 8 số theo Thông tư 99/2025/TT-BTC & Giải pháp Hợp nhất BCTC (CFS)')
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
    ws_sum.cell(r_sum, 6, 'Toàn bộ danh mục tài khoản phục vụ công tác hợp nhất BCTC của Hòa Phát').font = font_bold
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
    ws_sum.column_dimensions['F'].width = 70

    # Lưu workbook
    wb_out.save(out_file)
    print(f'XUẤT THÀNH CÔNG: {out_file} (Kích thước: {os.path.getsize(out_file)} bytes)')

    # Đồng bộ sang thư mục gốc Output/GroupCoA/GroupCoA_HPG.xlsx nếu cần
    sync_dir = os.path.join(base_dir, '..', 'Output', 'GroupCoA')
    if os.path.exists(sync_dir):
        sync_file = os.path.join(sync_dir, 'GroupCoA_HPG.xlsx')
        wb_out.save(sync_file)
        print(f'ĐÃ ĐỒNG BỘ SANG: {sync_file}')

if __name__ == '__main__':
    build_group_coa_hpg()

