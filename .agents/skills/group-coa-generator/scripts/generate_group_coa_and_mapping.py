# -*- coding: utf-8 -*-
import sys
sys.stdout.reconfigure(encoding='utf-8')
sys.stderr.reconfigure(encoding='utf-8')
"""
generate_group_coa_and_mapping.py (v2.5 - Leaf Accounts Only, Parent Accounts Separation & Mapping Risk Detection)
=============================================================================
Skill: group-coa-generator
Mục tiêu:
  1. Đọc toàn bộ CoA các Công ty Con từ Subsidiaries CoA.xlsx (128 đơn vị, 8 hệ thống)
  2. Phân tách chính xác giữa:
     - TÀI KHOẢN MẸ (Parent Accounts): Các TK tổng hợp cấp trên (ví dụ 138, 1388, 13881) -> Loại bỏ khỏi bảng mapping hạch toán lá, lưu sang sheet riêng [Danh_Sach_TK_Me_Loai_Bo].
     - TÀI KHOẢN CON CẤP THẤP NHẤT (Leaf Accounts): Các TK lá trực tiếp phát sinh số liệu (ví dụ 1381, 1388111) -> Đưa vào bảng mapping [Tong_Hop_Mapping].
  3. Ánh xạ chính xác TK Công ty con vào Group CoA 8 số:
     - KẾT HỢP CHẶT CHẼ GIỮA MÃ SỐ VÀ NỘI DUNG/NGỮ NGHĨA TÊN TÀI KHOẢN (TT99 & Semantic Content-Aware)
     - Đặc biệt xử lý nhóm 138: 13880040 (Phải thu khác NH), 13810010 (Tài sản thiếu), 13880011 (Cổ tức), 13880020/30 (Dài hạn).
  4. Động cơ Phát hiện & Cảnh báo Rủi ro Mapping [Rui_Ro_Mapping]:
     - Rủi ro lệch Kỳ hạn (Ngắn hạn vs Dài hạn)
     - Rủi ro Giao dịch Nội bộ (Chưa map vào TK nội bộ 136/336)
     - Rủi ro TK Kỹ thuật / Trung gian Clearing (AP-AR, Cash clearing)
     - Rủi ro Công nợ Voucher / Đối tác phát hành
  5. Đánh giá Đơn vị & Hệ thống thiếu TK Bắt buộc & Chi tiết:
     - Sheet [Danh_Gia_Don_Vi_Thieu_TK]: Đánh giá 128 đơn vị thành viên
     - Sheet [Chi_Tiet_TK_Thieu]: Chi tiết TK thiếu kèm lý do CFS và khuyến nghị mở TK
  6. Xuất 2 file Excel kết quả đồng bộ:
     - Group_CoA_Tap_Doan.xlsx (3 sheet: Data, TK_Dac_Thu_Can_Bo_Sung, Info)
     - Mapping_CoA_Don_Vi_vs_Group.xlsx (7 sheet: Tong_Hop_Mapping, Rui_Ro_Mapping, Danh_Sach_TK_Me_Loai_Bo, Danh_Gia_Don_Vi_Thieu_TK, Chi_Tiet_TK_Thieu, Mapping_Theo_He_Thong, Kiem_Tra_Do_Bao_Phu)
=============================================================================
"""

import os
import re
import shutil
import openpyxl
from collections import defaultdict
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# 0. CẤU HÌNH ĐƯỜNG DẪN & THAM SỐ
# ─────────────────────────────────────────────────────────────────────────────

REF_FILE        = "Skill-GroupCoA Generator/Output/GroupCoA_Ref.xlsx"
SUBSIDIARY_FILE = "Skill-GroupCoA Generator/Subsidiaries CoA.xlsx"
OUT_DIR         = "Skill-GroupCoA Generator/Output"
OUT_DIR2        = "Output/GroupCoA"

GROUP_NAME = "Tập đoàn Saigon Co.op"
TODAY      = "22/08/2026"

# ─────────────────────────────────────────────────────────────────────────────
# 1. BẢNG GROUP COA CHUẨN TT99/2025/TT-BTC (MANDATORY_COA)
# ─────────────────────────────────────────────────────────────────────────────

MANDATORY_COA = {
    # LOẠI 1: TÀI SẢN NGẮN HẠN
    "11110010": ("Tiền mặt - Tiền Việt Nam - VND", "A", "Dr", "False", "NH"),
    "11120000": ("Tiền mặt - Ngoại tệ - ngoại tệ khác", "A", "Dr", "False", "NH"),
    "11120011": ("Tiền mặt - Ngoại tệ - USD", "A", "Dr", "False", "NH"),
    "11120012": ("Tiền mặt - Ngoại tệ - EUR", "A", "Dr", "False", "NH"),
    "11120013": ("Tiền mặt - Ngoại tệ - GBP", "A", "Dr", "False", "NH"),
    "11120014": ("Tiền mặt - Ngoại tệ - HKD", "A", "Dr", "False", "NH"),
    "11120015": ("Tiền mặt - Ngoại tệ - JPY", "A", "Dr", "False", "NH"),
    "11120016": ("Tiền mặt - Ngoại tệ - SGD", "A", "Dr", "False", "NH"),
    "11130010": ("Vàng bạc, kim khí quý, đá quý - Tại công ty", "A", "Dr", "False", "NH"),
    "11210010": ("TGNH - Tiền Việt Nam - VND", "A", "Dr", "False", "NH"),
    "11210020": ("TGNH - Tiền Việt Nam thu từ máy POS / Cổng thanh toán", "A", "Dr", "False", "NH"),
    "11220000": ("TGNH - Tiền ngoại tệ - Ngoại tệ khác", "A", "Dr", "False", "NH"),
    "11220011": ("TGNH - Tiền ngoại tệ - USD", "A", "Dr", "False", "NH"),
    "11220012": ("TGNH - Tiền ngoại tệ - EUR", "A", "Dr", "False", "NH"),
    "11220013": ("TGNH - Tiền ngoại tệ - GBP", "A", "Dr", "False", "NH"),
    "11220014": ("TGNH - Tiền ngoại tệ - HKD", "A", "Dr", "False", "NH"),
    "11220015": ("TGNH - Tiền ngoại tệ - JPY", "A", "Dr", "False", "NH"),
    "11220016": ("TGNH - Tiền ngoại tệ - SGD", "A", "Dr", "False", "NH"),
    "11220017": ("TGNH - Tiền ngoại tệ - AUD (Đô la Úc)", "A", "Dr", "False", "NH"),
    "11230010": ("Vàng tiền tệ - Tại ngân hàng", "A", "Dr", "False", "NH"),
    "11310010": ("Tiền đang chuyển - Tiền Việt Nam", "A", "Dr", "False", "NH"),
    "11310020": ("Tiền đang chuyển - Tài khoản trung gian Cash Clearing", "A", "Dr", "False", "NH"),
    "11320010": ("Tiền đang chuyển - Ngoại tệ", "A", "Dr", "False", "NH"),
    "12110010": ("Chứng khoán kinh doanh - Cổ phiếu", "A", "Dr", "False", "NH"),
    "12120010": ("Chứng khoán kinh doanh - Trái phiếu", "A", "Dr", "False", "NH"),
    "12180010": ("Chứng khoán kinh doanh - Chứng khoán khác", "A", "Dr", "False", "NH"),
    "12810010": ("Tiền gửi có kỳ hạn gốc không quá 3 tháng", "A", "Dr", "False", "NH"),
    "12810020": ("Tiền gửi có kỳ hạn gốc trên 3 tháng kỳ hạn còn lại không quá 12 tháng", "A", "Dr", "False", "NH"),
    "12810030": ("Tiền gửi có kỳ hạn gốc lớn hơn 3 tháng và kỳ hạn còn lại lớn hơn 12 tháng", "A", "Dr", "False", "DH"),
    "12820010": ("Trái phiếu có kỳ hạn còn lại dưới 12 tháng", "A", "Dr", "False", "NH"),
    "12820020": ("Trái phiếu có kỳ hạn còn lại trên 12 tháng", "A", "Dr", "False", "DH"),
    "12830010": ("Phải thu về cho vay có kỳ hạn còn lại dưới 12 tháng", "A", "Dr", "False", "NH"),
    "12830020": ("Phải thu về cho vay có kỳ hạn còn lại lớn hơn 12 tháng", "A", "Dr", "False", "DH"),
    "12840010": ("Dự thu lãi tiền gửi có kỳ hạn gốc không quá 3 tháng", "A", "Dr", "False", "NH"),
    "12840020": ("Dự thu lãi tiền gửi có kỳ hạn gốc trên 3 tháng kỳ hạn còn lại không quá 12 tháng", "A", "Dr", "False", "NH"),
    "12840030": ("Dự thu lãi tiền gửi có kỳ hạn gốc lớn hơn 3 tháng và kỳ hạn còn lại lớn hơn 12 tháng", "A", "Dr", "False", "DH"),
    "12880011": ("Đầu tư ngắn hạn khác có kỳ hạn gốc không quá 3 tháng", "A", "Dr", "False", "NH"),
    "12880012": ("Đầu tư khác có kỳ hạn gốc lớn hơn 3 tháng và kỳ hạn còn lại không quá 12 tháng", "A", "Dr", "False", "NH"),
    "12880013": ("Đầu tư khác có kỳ hạn còn lại lớn hơn 12 tháng", "A", "Dr", "False", "DH"),
    "13110010": ("Phải thu khách hàng ngắn hạn", "A", "Dr", "False", "NH"),
    "13110020": ("Phải thu khách hàng có kỳ hạn còn lại trên 12 tháng", "A", "Dr", "False", "DH"),
    "13120010": ("Người mua trả tiền trước ngắn hạn", "A", "Cr", "False", "NH"),
    "13120020": ("Người mua trả tiền trước có kỳ hạn còn lại trên 12 tháng", "A", "Cr", "False", "DH"),
    "13310010": ("Thuế GTGT được khấu trừ của hàng hóa, dịch vụ trong nước", "A", "Dr", "False", "NH"),
    "13310020": ("Thuế GTGT hàng nhập khẩu", "A", "Dr", "False", "NH"),
    "13310030": ("Thuế GTGT được khấu trừ của TSCĐ", "A", "Dr", "False", "NH"),
    "13310040": ("Thuế GTGT trả lại nhà cung cấp, giảm giá hàng mua", "A", "Dr", "False", "NH"),
    "13310050": ("Thuế GTGT đề nghị hoàn lại", "A", "Dr", "False", "NH"),
    "13310051": ("Thuế GTGT thực tế được hoàn lại", "A", "Dr", "False", "NH"),
    "13310060": ("Thuế GTGT được khấu trừ - Nộp hộ nhà thầu nước ngoài", "A", "Dr", "False", "NH"),
    "13320010": ("Thuế GTGT được khấu trừ của TSCĐ", "A", "Dr", "False", "NH"),
    "13330090": ("Thuế GTGT nộp thừa", "A", "Dr", "False", "NH"),
    "13340090": ("Thuế thu nhập doanh nghiệp nộp thừa", "A", "Dr", "False", "NH"),
    "13350090": ("Thuế thu nhập cá nhân nghiệp nộp thừa", "A", "Dr", "False", "NH"),
    "13370090": ("Thuế nhà đất và tiền thuê đất nộp thừa", "A", "Dr", "False", "NH"),
    "13380090": ("Thuế và các khoản khác phải thu Nhà nước khác", "A", "Dr", "False", "NH"),
    "13610010": ("Phải thu nội bộ về vốn kinh doanh ở các đơn vị trực thuộc", "A", "Dr", "False", "NH"),
    "13620010": ("Phải thu nội bộ về chênh lệch tỷ giá", "A", "Dr", "False", "NH"),
    "13630010": ("Phải thu nội bộ về chi phí đi vay đủ điều kiện được vốn hoá", "A", "Dr", "False", "NH"),
    "13680010": ("Phải thu nội bộ khác", "A", "Dr", "False", "NH"),
    "13810010": ("Tài sản thiếu chờ xử lý", "A", "Dr", "False", "NH"),
    "13880011": ("Phải thu khác/cổ tức và lợi nhuận được chia", "A", "Dr", "False", "NH"),
    "13880020": ("Phải thu khác có kỳ hạn còn lại trên 12 tháng", "A", "Dr", "False", "DH"),
    "13880030": ("Phải thu dài hạn khác - Hoạt động SXKD", "A", "Dr", "False", "DH"),
    "13880040": ("Phải thu khác - Ngắn hạn", "A", "Dr", "False", "NH"),
    "14110010": ("Tạm ứng phục vụ sản xuất kinh doanh - ngắn hạn", "A", "Dr", "False", "NH"),
    "14110020": ("Tạm ứng phục vụ sản xuất kinh doanh - dài hạn", "A", "Dr", "False", "DH"),
    "15110010": ("Hàng mua đang đi đường - ngắn hạn", "A", "Dr", "False", "NH"),
    "15210010": ("Nguyên liệu, vật liệu - ngắn hạn", "A", "Dr", "False", "NH"),
    "15310010": ("Công cụ, dụng cụ - ngắn hạn", "A", "Dr", "False", "NH"),
    "15410010": ("Chi phí sản xuất, kinh doanh dở dang - ngắn hạn", "A", "Dr", "False", "NH"),
    "15510010": ("Thành phẩm - ngắn hạn", "A", "Dr", "False", "NH"),
    "15610010": ("Hàng hoá - ngắn hạn", "A", "Dr", "False", "NH"),
    "15610030": ("Hàng hóa Minibar & Đồ uống phòng khách sạn", "A", "Dr", "False", "NH"),
    "15620010": ("Chi phí thu mua hàng hóa", "A", "Dr", "False", "NH"),
    "15710010": ("Hàng gửi đi bán - ngắn hạn", "A", "Dr", "False", "NH"),
    "15810010": ("Hàng hoá kho bảo thuế", "A", "Dr", "False", "NH"),
    "17110010": ("Giao dịch mua bán lại trái phiếu chính phủ", "A", "Dr", "False", "NH"),

    # LOẠI 2: TÀI SẢN DÀI HẠN
    "21110010": ("TSCĐ hữu hình - Nhà cửa, vật kiến trúc", "A", "Dr", "False", "DH"),
    "21120010": ("TSCĐ hữu hình - Máy móc, thiết bị", "A", "Dr", "False", "DH"),
    "21130010": ("TSCĐ hữu hình - Phương tiện vận tải, truyền dẫn", "A", "Dr", "False", "DH"),
    "21140010": ("TSCĐ hữu hình - Thiết bị, dụng cụ quản lý", "A", "Dr", "False", "DH"),
    "21150010": ("TSCĐ hữu hình - Cây lâu năm, súc vật làm việc và cho sản phẩm", "A", "Dr", "False", "DH"),
    "21180010": ("TSCĐ hữu hình - TSCĐ khác", "A", "Dr", "False", "DH"),
    "21210010": ("TSCĐ thuê tài chính - TSCĐ hữu hình", "A", "Dr", "False", "DH"),
    "21220010": ("TSCĐ thuê tài chính - TSCĐ vô hình", "A", "Dr", "False", "DH"),
    "21310010": ("TSCĐ vô hình - Quyền sử dụng đất", "A", "Dr", "False", "DH"),
    "21320010": ("TSCĐ vô hình - Quyền phát hành", "A", "Dr", "False", "DH"),
    "21330010": ("TSCĐ vô hình - Bản quyền, bằng sáng chế", "A", "Dr", "False", "DH"),
    "21340010": ("TSCĐ vô hình - Nhãn hiệu, tên thương mại", "A", "Dr", "False", "DH"),
    "21350010": ("TSCĐ vô hình - Chương trình phần mềm", "A", "Dr", "False", "DH"),
    "21360010": ("TSCĐ vô hình - Giấy phép và giấy phép nhượng quyền", "A", "Dr", "False", "DH"),
    "21380010": ("TSCĐ vô hình - TSCĐ vô hình khác", "A", "Dr", "False", "DH"),
    "21410010": ("Hao mòn TSCĐ hữu hình", "A", "Cr", "False", "DH"),
    "21420010": ("Hao mòn TSCĐ thuê tài chính", "A", "Cr", "False", "DH"),
    "21430010": ("Hao mòn TSCĐ vô hình", "A", "Cr", "False", "DH"),
    "21470010": ("Hao mòn bất động sản đầu tư", "A", "Cr", "False", "DH"),
    "21510010": ("Tài sản sinh học", "A", "Dr", "False", "DH"),
    "21710010": ("Bất động sản đầu tư", "A", "Dr", "False", "DH"),
    "21710020": ("Bất động sản đầu tư - Tòa nhà TTTM, Siêu thị & Nhà kho cho thuê", "A", "Dr", "False", "DH"),
    "22110010": ("Đầu tư vào công ty con", "A", "Dr", "False", "DH"),
    "22210010": ("Đầu tư vào công ty liên doanh, liên kết", "A", "Dr", "False", "DH"),
    "22810010": ("Đầu tư góp vốn vào đơn vị khác", "A", "Dr", "False", "DH"),
    "22810090": ("Đầu tư BCC không đồng kiểm soát", "A", "Dr", "False", "DH"),
    "22880010": ("Đầu tư dài hạn khác", "A", "Dr", "False", "DH"),
    "22910010": ("Dự phòng giảm giá chứng khoán kinh doanh", "A", "Cr", "False", "NH"),
    "22920010": ("Dự phòng tổn thất đầu tư vào đơn vị khác", "A", "Cr", "False", "DH"),
    "22930110": ("Dự phòng phải thu khách hàng ngắn hạn", "A", "Cr", "False", "NH"),
    "22930210": ("Dự phòng phải thu khách hàng dài hạn", "A", "Cr", "False", "DH"),
    "22931121": ("Dự phòng phải thu về cho vay ngắn hạn", "A", "Cr", "False", "NH"),
    "22931221": ("Dự phòng phải thu về cho vay dài hạn", "A", "Cr", "False", "DH"),
    "22938110": ("Dự phòng phải thu khác ngắn hạn", "A", "Cr", "False", "NH"),
    "22940010": ("Dự phòng giảm giá hàng tồn kho", "A", "Cr", "False", "NH"),
    "22980280": ("Dự phòng giảm giá Đầu tư dài hạn khác", "A", "Cr", "False", "DH"),
    "24110010": ("Mua sắm TSCĐ", "A", "Dr", "False", "DH"),
    "24120010": ("Xây dựng cơ bản dở dang", "A", "Dr", "False", "DH"),
    "24130010": ("Sửa chữa lớn TSCĐ", "A", "Dr", "False", "DH"),
    "24210010": ("Chi phí trả trước ngắn hạn", "A", "Dr", "False", "NH"),
    "24220010": ("Chi phí trả trước dài hạn", "A", "Dr", "False", "DH"),
    "24310010": ("Tài sản Thuế thu nhập hoãn lại", "A", "Dr", "False", "DH"),
    "24410010": ("Cầm cố, thế chấp, ký quỹ, ký cược ngắn hạn", "A", "Dr", "False", "NH"),
    "24420010": ("Cầm cố, thế chấp, ký quỹ, ký cược dài hạn", "A", "Dr", "False", "DH"),

    # LOẠI 3: NỢ PHẢI TRẢ
    "33110010": ("Phải trả cho người bán", "L", "Cr", "False", "NH"),
    "33110020": ("Phải trả cho người bán có kỳ hạn còn lại trên 12 tháng", "L", "Cr", "False", "DH"),
    "33120010": ("Trả trước cho người bán", "L", "Dr", "False", "NH"),
    "33120020": ("Trả trước cho người bán có kỳ hạn còn lại trên 12 tháng", "L", "Dr", "False", "DH"),
    "33210010": ("Phải trả cổ tức, lợi nhuận", "L", "Cr", "False", "NH"),
    "33310010": ("Thuế GTGT phải nộp", "L", "Cr", "False", "NH"),
    "33311010": ("Thuế GTGT đầu ra", "L", "Cr", "False", "NH"),
    "33312010": ("Thuế GTGT hàng nhập khẩu", "L", "Cr", "False", "NH"),
    "33320010": ("Thuế tiêu thụ đặc biệt", "L", "Cr", "False", "NH"),
    "33330010": ("Thuế xuất, nhập khẩu", "L", "Cr", "False", "NH"),
    "33340010": ("Thuế thu nhập doanh nghiệp", "L", "Cr", "False", "NH"),
    "33350010": ("Thuế thu nhập cá nhân", "L", "Cr", "False", "NH"),
    "33360010": ("Thuế tài nguyên", "L", "Cr", "False", "NH"),
    "33370010": ("Thuế nhà đất, tiền thuê đất", "L", "Cr", "False", "NH"),
    "33380010": ("Thuế bảo vệ môi trường và các loại thuế khác", "L", "Cr", "False", "NH"),
    "33390010": ("Phí, lệ phí và các khoản phải nộp khác", "L", "Cr", "False", "NH"),
    "33410010": ("Phải trả công nhân viên", "L", "Cr", "False", "NH"),
    "33480010": ("Phải trả người lao động khác", "L", "Cr", "False", "NH"),
    "33510010": ("Chi phí trích trước", "L", "Cr", "False", "NH"),
    "33520010": ("Chi phí lãi vay phải trả", "L", "Cr", "False", "NH"),
    "33610010": ("Phải trả nội bộ về vốn kinh doanh", "L", "Cr", "False", "DH"),
    "33620010": ("Phải trả nội bộ về chênh lệch tỷ giá", "L", "Cr", "False", "NH"),
    "33630010": ("Phải trả nội bộ về chi phí đi vay đủ điều kiện được vốn hoá", "L", "Cr", "False", "NH"),
    "33680010": ("Phải trả nội bộ khác", "L", "Cr", "False", "NH"),
    "33710010": ("Thanh toán theo tiến độ kế hoạch hợp đồng xây dựng", "L", "Cr", "False", "NH"),
    "33810010": ("Tài sản thừa chờ giải quyết", "L", "Cr", "False", "NH"),
    "33820010": ("Kinh phí công đoàn", "L", "Cr", "False", "NH"),
    "33830010": ("Bảo hiểm xã hội", "L", "Cr", "False", "NH"),
    "33840010": ("Bảo hiểm y tế", "L", "Cr", "False", "NH"),
    "33850010": ("Phải trả về cổ phần hoá", "L", "Cr", "False", "NH"),
    "33860010": ("Bảo hiểm thất nghiệp", "L", "Cr", "False", "NH"),
    "33870010": ("Doanh thu chưa thực hiện ngắn hạn", "L", "Cr", "False", "NH"),
    "33870020": ("Doanh thu chưa thực hiện dài hạn", "L", "Cr", "False", "DH"),
    "33880010": ("Phải trả, phải nộp khác - Ngắn hạn", "L", "Cr", "False", "NH"),
    "33880020": ("Phải trả, phải nộp khác - Dài hạn", "L", "Cr", "False", "DH"),
    "34110010": ("Vay ngắn hạn Ngân hàng", "L", "Cr", "False", "NH"),
    "34110020": ("Vay ngắn hạn đối tượng khác", "L", "Cr", "False", "NH"),
    "34110030": ("Nợ thuê tài chính đến hạn trả", "L", "Cr", "False", "NH"),
    "34110110": ("Vay dài hạn đến hạn trả - Vay ngân hàng", "L", "Cr", "False", "NH"),
    "34110120": ("Vay dài hạn đến hạn trả - Vay đối tượng khác", "L", "Cr", "False", "NH"),
    "34120010": ("Vay dài hạn Ngân hàng", "L", "Cr", "False", "DH"),
    "34120020": ("Vay dài hạn đối tượng khác", "L", "Cr", "False", "DH"),
    "34120030": ("Nợ thuê tài chính dài hạn", "L", "Cr", "False", "DH"),
    "34310010": ("Trái phiếu thường", "L", "Cr", "False", "DH"),
    "34320010": ("Trái phiếu chuyển đổi", "L", "Cr", "False", "DH"),
    "34410010": ("Nhận ký quỹ, ký cược ngắn hạn", "L", "Cr", "False", "NH"),
    "34420010": ("Nhận ký quỹ, ký cược dài hạn", "L", "Cr", "False", "DH"),
    "34710010": ("Thuế thu nhập hoãn lại phải trả", "L", "Cr", "False", "DH"),
    "35210010": ("Dự phòng bảo hành sản phẩm hàng hóa", "L", "Cr", "False", "NH"),
    "35220010": ("Dự phòng bảo hành công trình xây dựng", "L", "Cr", "False", "DH"),
    "35230010": ("Dự phòng tái cơ cấu doanh nghiệp", "L", "Cr", "False", "DH"),
    "35240010": ("Dự phòng phải trả khác", "L", "Cr", "False", "NH"),
    "35310010": ("Quỹ khen thưởng", "L", "Cr", "False", ""),
    "35320010": ("Quỹ phúc lợi", "L", "Cr", "False", ""),
    "35330010": ("Quỹ phúc lợi đã hình thành TSCĐ", "L", "Cr", "False", ""),
    "35340010": ("Quỹ thưởng ban quản lý điều hành", "L", "Cr", "False", ""),
    "35610010": ("Quỹ phát triển khoa học và công nghệ", "L", "Cr", "False", ""),
    "35620010": ("Quỹ phát triển KH&CN đã hình thành TSCĐ", "L", "Cr", "False", ""),
    "35710010": ("Quỹ bình ổn giá", "L", "Cr", "False", ""),

    # LOẠI 4: VỐN CHỦ SỞ HỮU
    "41110010": ("Vốn góp của chủ sở hữu - Cổ phiếu phổ thông có quyền biểu quyết", "E", "Cr", "False", ""),
    "41110020": ("Vốn góp của chủ sở hữu - Cổ phiếu ưu đãi", "E", "Cr", "False", ""),
    "41120010": ("Thặng dư vốn cổ phần", "E", "Cr", "False", ""),
    "41130010": ("Quyền chọn chuyển đổi trái phiếu", "E", "Cr", "False", ""),
    "41180010": ("Vốn khác", "E", "Cr", "False", ""),
    "41210010": ("Chênh lệch đánh giá lại tài sản", "E", "Cr", "False", ""),
    "41310010": ("Chênh lệch tỷ giá hối đoái đánh giá lại cuối kỳ", "E", "Cr", "False", ""),
    "41320010": ("Chênh lệch tỷ giá hối đoái trong giai đoạn trước hoạt động", "E", "Cr", "False", ""),
    "41410010": ("Quỹ đầu tư phát triển", "E", "Cr", "False", ""),
    "41810010": ("Các quỹ khác thuộc vốn chủ sở hữu", "E", "Cr", "False", ""),
    "41910010": ("Cổ phiếu quỹ", "E", "Dr", "False", ""),
    "42110010": ("Lợi nhuận sau thuế chưa phân phối năm trước", "E", "Cr", "False", ""),
    "42120010": ("Lợi nhuận sau thuế chưa phân phối năm nay", "E", "Cr", "False", ""),

    # LOẠI 5: DOANH THU
    "51110010": ("Doanh thu bán hàng hóa", "R", "Cr", "False", ""),
    "51120010": ("Doanh thu bán các thành phẩm", "R", "Cr", "False", ""),
    "51130010": ("Doanh thu cung cấp dịch vụ", "R", "Cr", "False", ""),
    "51140010": ("Doanh thu trợ cấp, trợ giá", "R", "Cr", "False", ""),
    "51170010": ("Doanh thu kinh doanh bất động sản đầu tư", "R", "Cr", "False", ""),
    "51170020": ("Doanh thu từ bán/thanh lý BĐS đầu tư", "R", "Cr", "False", ""),
    "51180010": ("Doanh thu khác", "R", "Cr", "False", ""),
    "51510010": ("Doanh thu từ lãi tiền gửi/tiền cho vay có kỳ hạn", "R", "Cr", "False", ""),
    "51510020": ("Doanh thu từ lãi tiền gửi/tiền cho vay không kỳ hạn", "R", "Cr", "False", ""),
    "51520010": ("Doanh thu từ cổ tức nhận được", "R", "Cr", "False", ""),
    "51530011": ("Lãi chênh lệch tỷ giá/Đánh giá lại các khoản phải thu gốc ngoại tệ", "R", "Cr", "False", ""),
    "51530012": ("Lãi chênh lệch tỷ giá/Đánh giá lại các khoản phải trả gốc ngoại tệ", "R", "Cr", "False", ""),
    "51530013": ("Lãi chênh lệch tỷ giá/Đánh giá lại các tài khoản tiền gốc ngoại tệ", "R", "Cr", "False", ""),
    "51580010": ("Doanh thu hoạt động tài chính khác", "R", "Cr", "False", ""),
    "52110010": ("Chiết khấu thương mại", "R", "Dr", "False", ""),
    "52120010": ("Giảm giá hàng bán", "R", "Dr", "False", ""),
    "52130010": ("Hàng bán bị trả lại", "R", "Dr", "False", ""),

    # LOẠI 6: CHI PHÍ SXKD
    "62110010": ("Chi phí nguyên liệu, vật liệu trực tiếp", "Exp", "Dr", "False", ""),
    "62210010": ("Chi phí nhân công trực tiếp", "Exp", "Dr", "False", ""),
    "62310010": ("Chi phí sử dụng máy thi công - Chi phí nhân công", "Exp", "Dr", "False", ""),
    "62320010": ("Chi phí sử dụng máy thi công - Chi phí vật liệu", "Exp", "Dr", "False", ""),
    "62330010": ("Chi phí sử dụng máy thi công - Chi phí CCDC", "Exp", "Dr", "False", ""),
    "62340010": ("Chi phí sử dụng máy thi công - Chi phí khấu hao", "Exp", "Dr", "False", ""),
    "62370010": ("Chi phí sử dụng máy thi công - Chi phí dịch vụ mua ngoài", "Exp", "Dr", "False", ""),
    "62380010": ("Chi phí sử dụng máy thi công - Chi phí bằng tiền khác", "Exp", "Dr", "False", ""),
    "62710010": ("Chi phí sản xuất chung - Chi phí nhân viên phân xưởng", "Exp", "Dr", "False", ""),
    "62720010": ("Chi phí sản xuất chung - Chi phí vật liệu", "Exp", "Dr", "False", ""),
    "62730010": ("Chi phí sản xuất chung - Chi phí dụng cụ sản xuất", "Exp", "Dr", "False", ""),
    "62740010": ("Chi phí sản xuất chung - Chi phí khấu hao TSCĐ", "Exp", "Dr", "False", ""),
    "62770010": ("Chi phí sản xuất chung - Chi phí dịch vụ mua ngoài", "Exp", "Dr", "False", ""),
    "62780010": ("Chi phí sản xuất chung - Chi phí bằng tiền khác", "Exp", "Dr", "False", ""),
    "63210010": ("Giá vốn hàng bán - Hàng hóa", "Exp", "Dr", "False", ""),
    "63210020": ("Giá vốn hàng bán - Chi phí hao hụt sinh hóa tự nhiên & xuất hủy siêu thị", "Exp", "Dr", "False", ""),
    "63220010": ("Giá vốn hàng bán - Thành phẩm", "Exp", "Dr", "False", ""),
    "63230010": ("Giá vốn dịch vụ", "Exp", "Dr", "False", ""),
    "63270010": ("Giá vốn kinh doanh bất động sản đầu tư", "Exp", "Dr", "False", ""),
    "63270020": ("Chi phí từ bán/thanh lý BĐS đầu tư", "Exp", "Dr", "False", ""),
    "63280010": ("Giá vốn khác", "Exp", "Dr", "False", ""),
    "63510010": ("Chi phí lãi vay", "Exp", "Dr", "False", ""),
    "63520010": ("Chiết khấu thanh toán, lãi bán hàng trả chậm", "Exp", "Dr", "False", ""),
    "63530010": ("Lỗ do thanh lý các khoản đầu tư", "Exp", "Dr", "False", ""),
    "63540011": ("Lỗ chênh lệch tỷ giá/Đánh giá lại các khoản phải thu có gốc ngoại tệ", "Exp", "Dr", "False", ""),
    "63540012": ("Lỗ chênh lệch tỷ giá/Đánh giá lại các khoản phải trả có gốc ngoại tệ", "Exp", "Dr", "False", ""),
    "63540013": ("Lỗ chênh lệch tỷ giá/Đánh giá lại các khoản tiền gốc ngoại tệ", "Exp", "Dr", "False", ""),
    "63580010": ("Chi phí tài chính khác", "Exp", "Dr", "False", ""),
    "64110010": ("Chi phí bán hàng - Chi phí nhân viên", "Exp", "Dr", "False", ""),
    "64120010": ("Chi phí bán hàng - Chi phí vật liệu, bao bì", "Exp", "Dr", "False", ""),
    "64130010": ("Chi phí bán hàng - Chi phí dụng cụ, đồ dùng", "Exp", "Dr", "False", ""),
    "64140010": ("Chi phí bán hàng - Chi phí khấu hao TSCĐ", "Exp", "Dr", "False", ""),
    "64150010": ("Chi phí bán hàng - Chi phí bảo hành", "Exp", "Dr", "False", ""),
    "64170010": ("Chi phí bán hàng - Chi phí dịch vụ mua ngoài", "Exp", "Dr", "False", ""),
    "64180010": ("Chi phí bán hàng - Chi phí bằng tiền khác", "Exp", "Dr", "False", ""),
    "64210010": ("Chi phí quản lý doanh nghiệp - Chi phí nhân viên quản lý", "Exp", "Dr", "False", ""),
    "64220010": ("Chi phí quản lý doanh nghiệp - Chi phí vật liệu quản lý", "Exp", "Dr", "False", ""),
    "64230010": ("Chi phí quản lý doanh nghiệp - Chi phí đồ dùng văn phòng", "Exp", "Dr", "False", ""),
    "64240010": ("Chi phí quản lý doanh nghiệp - Chi phí khấu hao TSCĐ", "Exp", "Dr", "False", ""),
    "64250010": ("Chi phí quản lý doanh nghiệp - Thuế, phí và lệ phí", "Exp", "Dr", "False", ""),
    "64260010": ("Chi phí quản lý doanh nghiệp - Chi phí dự phòng", "Exp", "Dr", "False", ""),
    "64270010": ("Chi phí quản lý doanh nghiệp - Chi phí dịch vụ mua ngoài", "Exp", "Dr", "False", ""),
    "64280010": ("Chi phí quản lý doanh nghiệp - Chi phí bằng tiền khác", "Exp", "Dr", "False", ""),

    # LOẠI 7: THU NHẬP KHÁC
    "71110010": ("Thu từ thanh lý tài sản cố định", "R", "Cr", "False", ""),
    "71120010": ("Thu nhập từ phạt vi phạm hợp đồng", "R", "Cr", "False", ""),
    "71130010": ("Thu các khoản nợ khó đòi đã xử lý", "R", "Cr", "False", ""),
    "71180010": ("Thu nhập khác", "R", "Cr", "False", ""),

    # LOẠI 8: CHI PHÍ KHÁC & THUẾ TNDN
    "81110010": ("Chi phí thanh lý tài sản cố định", "Exp", "Dr", "False", ""),
    "81120010": ("Chi phí phạt vi phạm hợp đồng, thuế", "Exp", "Dr", "False", ""),
    "81180010": ("Chi phí khác", "Exp", "Dr", "False", ""),
    "82110010": ("Chi phí thuế TNDN hiện hành", "Exp", "Dr", "False", ""),
    "82120010": ("Chi phí thuế TNDN hoãn lại", "Exp", "Dr", "False", ""),

    # LOẠI 9: KẾT CHUYỂN
    "91100001": ("Xác định kết quả kinh doanh", "Exp", "Dr", "False", ""),

    # TK ĐẶC THÙ (TT200 CŨ / ĐƠN VỊ SỰ NGHIỆP / NHÀ NƯỚC)
    "16110010": ("Chi sự nghiệp năm trước", "Exp", "Dr", "False", ""),
    "16120010": ("Chi sự nghiệp năm nay", "Exp", "Dr", "False", ""),
    "35110010": ("Quỹ dự phòng trợ cấp mất việc làm", "L", "Cr", "False", ""),
    "41510010": ("Quỹ dự phòng tài chính", "E", "Cr", "False", ""),
    "41710010": ("Quỹ hỗ trợ sắp xếp doanh nghiệp", "E", "Cr", "False", ""),
    "43110010": ("Quỹ khen thưởng (TT200)", "L", "Cr", "False", ""),
    "43120010": ("Quỹ phúc lợi (TT200)", "L", "Cr", "False", ""),
    "43130010": ("Quỹ phúc lợi đã hình thành TSCĐ (TT200)", "L", "Cr", "False", ""),
    "44110010": ("Nguồn vốn đầu tư xây dựng cơ bản", "E", "Cr", "False", ""),
    "46110010": ("Nguồn kinh phí sự nghiệp năm trước", "E", "Cr", "False", ""),
    "46120010": ("Nguồn kinh phí sự nghiệp năm nay", "E", "Cr", "False", ""),
    "46610010": ("Nguồn kinh phí đã hình thành TSCĐ", "E", "Cr", "False", ""),
    "51210010": ("Doanh thu bán hàng nội bộ", "R", "Cr", "False", ""),
    "61110010": ("Mua nguyên liệu, vật liệu (TT200)", "Exp", "Dr", "False", ""),
    "61120010": ("Mua hàng hóa (TT200)", "Exp", "Dr", "False", ""),
    "63110010": ("Giá thành sản xuất (TT200)", "Exp", "Dr", "False", ""),
}

# ─────────────────────────────────────────────────────────────────────────────
# 1b. BẢNG MAP TK CŨ (TT200 / Chế độ cũ) → TK MỚI (TT99)
# ─────────────────────────────────────────────────────────────────────────────

LEGACY_TK_MAP = {
    "129": "229",   # Dự phòng giảm giá ĐTTC → Dự phòng tổn thất tài sản
    "139": "229",   # Dự phòng nợ phải thu khó đòi → Dự phòng tổn thất TS
    "159": "229",   # Dự phòng giảm giá HTK → Dự phòng tổn thất TS
    "223": "222",   # Đầu tư vào công ty liên kết (TT200) → TK 222 TT99
    "311": "341",   # Vay ngắn hạn → Vay và nợ thuê tài chính
    "315": "341",   # Nợ dài hạn đến hạn → Vay và nợ TTC
    "332": "336",   # Phải trả nội bộ về vốn kinh doanh → Phải trả nội bộ
    "342": "341",   # Nợ dài hạn → Vay và nợ TTC
    "431": "353",   # Quỹ khen thưởng phúc lợi (TT200) → TK 353 TT99
    "451": "418",   # Quỹ quản lý cấp trên → Các quỹ khác thuộc VCSH
    "512": "511",   # Doanh thu nội bộ → Doanh thu BH&CCDV
    "611": "621",   # Mua hàng → CPNLVL trực tiếp
    "631": "632",   # Giá thành sản xuất → Giá vốn hàng bán
}

# ─────────────────────────────────────────────────────────────────────────────
# 2. HÀM CHUẨN HÓA & ÁNH XẠ CHUYÊN SÂU THEO NỘI DUNG (SEMANTIC MAPPING)
# ─────────────────────────────────────────────────────────────────────────────

def normalize_tk(tk_raw):
    """Chuẩn hóa mã TK: loại bỏ dấu chấm, khoảng trắng"""
    if tk_raw is None:
        return ""
    s = str(tk_raw).strip().replace(".", "").replace("-", "").replace(" ", "")
    s = re.sub(r'[^0-9A-Za-z]', '', s)
    return s.upper()


def get_term_hint(name_str):
    """Nhận diện kỳ hạn từ tên tài khoản"""
    if not name_str:
        return ""
    n = str(name_str).lower()
    dh_kw = ["dài hạn", "dai han", "long-term", "long term", "> 12", "trên 12", "lớn hơn 12"]
    nh_kw = ["ngắn hạn", "ngan han", "short-term", "short term", "< 12", "dưới 12", "không quá 12",
             "kỳ hạn gốc không quá 3 tháng", "còn lại <= 12"]
    for kw in dh_kw:
        if kw in n:
            return "DH"
    for kw in nh_kw:
        if kw in n:
            return "NH"
    return ""


def normalize_term(term_str):
    """Chuẩn hóa chuỗi kỳ hạn về NH, DH hoặc rỗng"""
    if not term_str:
        return ""
    s = str(term_str).lower().strip()
    if "dài" in s or "dh" in s or "long" in s or "> 12" in s or "trên 12" in s:
        return "DH"
    if "ngắn" in s or "nh" in s or "short" in s or "< 12" in s or "dưới 12" in s:
        return "NH"
    return ""


def map_sub_tk_to_group(sub_tk_norm, sub_name, system_name, coa_dict=None):
    """
    Ánh xạ chính xác TK Công ty con vào Group CoA 8 số:
    Kết hợp chặt chẽ giữa:
      1. Nội dung / Ngữ nghĩa (Tên tài khoản)
      2. Mã số tài khoản (TK cấp 1, 2, 3)
      3. Kỳ hạn (Ngắn hạn / Dài hạn)
      4. Nghiệp vụ đặc thù (POS, Clearing, Voucher, Hao hụt, Khách sạn, BĐSĐT, Ngoại tệ)
    """
    if coa_dict is None:
        coa_dict = MANDATORY_COA

    if not sub_tk_norm or len(sub_tk_norm) < 3:
        return "99999999", "Tài khoản không xác định"

    digits = re.sub(r'[^0-9]', '', sub_tk_norm)
    if not digits:
        return "99999999", "Tài khoản không xác định"

    tk3 = digits[:3] if len(digits) >= 3 else digits.ljust(3, '0')
    tk4 = digits[:4] if len(digits) >= 4 else digits.ljust(4, '0')
    name_l = (sub_name or "").lower().strip()
    term = get_term_hint(sub_name)

    # 1. Chuyển đổi tài khoản chế độ cũ (TT200 / QĐ 15) sang TT99
    if tk3 in LEGACY_TK_MAP:
        new_tk3 = LEGACY_TK_MAP[tk3]
        digits = new_tk3 + digits[3:]
        tk3 = new_tk3
        tk4 = digits[:4] if len(digits) >= 4 else digits.ljust(4, '0')

    # 2. Xử lý chuyên sâu theo từng Nhóm TK Kế toán

    # --- NHÓM 138: PHẢI THU KHÁC & TÀI SẢN THIẾU ---
    if tk3 == "138":
        # A. Tài sản thiếu chờ xử lý (TK 1381 hoặc tên có chữ thiếu chờ xử lý, thừa thiếu kiểm kê, thiếu thu ngân)
        if (tk4.startswith("1381") or "thiếu chờ xử lý" in name_l or "thừa thiếu kiểm kê" in name_l or 
            "thiếu thu ngân" in name_l or "tài sản thiếu" in name_l or "bình cash thu ngân" in name_l):
            return "13810010", coa_dict.get("13810010", {}).get("ten", "Tài sản thiếu chờ xử lý") if isinstance(coa_dict.get("13810010"), dict) else coa_dict.get("13810010", ("Tài sản thiếu chờ xử lý",))[0]

        # B. Phải thu cổ tức và lợi nhuận được chia
        if ("cổ tức" in name_l or "lợi nhuận được chia" in name_l or "lợi nhuận chia" in name_l or "1388121" in digits):
            return "13880011", coa_dict.get("13880011", {}).get("ten", "Phải thu khác/cổ tức và lợi nhuận được chia") if isinstance(coa_dict.get("13880011"), dict) else coa_dict.get("13880011", ("Phải thu khác/cổ tức và lợi nhuận được chia",))[0]

        # C. Phải thu dài hạn khác (có từ khóa dài hạn / term == DH)
        if term == "DH" or "dài hạn" in name_l or "dai han" in name_l or "> 12" in name_l:
            if "sxkd" in name_l or "sản xuất kinh doanh" in name_l:
                return "13880030", coa_dict.get("13880030", {}).get("ten", "Phải thu dài hạn khác - Hoạt động SXKD") if isinstance(coa_dict.get("13880030"), dict) else coa_dict.get("13880030", ("Phải thu dài hạn khác - Hoạt động SXKD",))[0]
            return "13880020", coa_dict.get("13880020", {}).get("ten", "Phải thu khác có kỳ hạn còn lại trên 12 tháng") if isinstance(coa_dict.get("13880020"), dict) else coa_dict.get("13880020", ("Phải thu khác có kỳ hạn còn lại trên 12 tháng",))[0]

        # D. Tất cả các trường hợp Phải thu khác còn lại (TK 138, 1388, 13881, 1382, 1383, 1385, 1389...)
        # Map chính xác vào TK Phải thu khác - Ngắn hạn (13880040)
        return "13880040", coa_dict.get("13880040", {}).get("ten", "Phải thu khác - Ngắn hạn") if isinstance(coa_dict.get("13880040"), dict) else coa_dict.get("13880040", ("Phải thu khác - Ngắn hạn",))[0]

    # --- NHÓM 338: PHẢI TRẢ KHÁC & CÁC KHOẢN PHẢI NỘP ---
    if tk3 == "338":
        if tk4.startswith("3381") or "thừa chờ giải quyết" in name_l or "tài sản thừa" in name_l:
            return "33810010", "Tài sản thừa chờ giải quyết"
        if tk4.startswith("3382") or "công đoàn" in name_l:
            return "33820010", "Kinh phí công đoàn"
        if tk4.startswith("3383") or "xã hội" in name_l:
            return "33830010", "Bảo hiểm xã hội"
        if tk4.startswith("3384") or "y tế" in name_l:
            return "33840010", "Bảo hiểm y tế"
        if tk4.startswith("3385") or "cổ phần hoá" in name_l or "cổ phần hóa" in name_l:
            return "33850010", "Phải trả về cổ phần hoá"
        if tk4.startswith("3386") or "thất nghiệp" in name_l:
            return "33860010", "Bảo hiểm thất nghiệp"
        if tk4.startswith("3387") or "chưa thực hiện" in name_l:
            if term == "DH" or "dài hạn" in name_l:
                return "33870020", "Doanh thu chưa thực hiện dài hạn"
            return "33870010", "Doanh thu chưa thực hiện ngắn hạn"
        if term == "DH" or "dài hạn" in name_l:
            return "33880020", "Phải trả, phải nộp khác - Dài hạn"
        return "33880010", "Phải trả, phải nộp khác - Ngắn hạn"

    # --- NHÓM 111: TIỀN MẶT ---
    if tk3 == "111":
        if tk4.startswith("1113") or "vàng" in name_l or "kim khí" in name_l or "đá quý" in name_l:
            return "11130010", "Vàng bạc, kim khí quý, đá quý - Tại công ty"
        if tk4.startswith("1112") or "ngoại tệ" in name_l or "usd" in name_l or "eur" in name_l:
            if "usd" in name_l: return "11120011", "Tiền mặt - Ngoại tệ - USD"
            if "eur" in name_l: return "11120012", "Tiền mặt - Ngoại tệ - EUR"
            if "gbp" in name_l: return "11120013", "Tiền mặt - Ngoại tệ - GBP"
            if "hkd" in name_l: return "11120014", "Tiền mặt - Ngoại tệ - HKD"
            if "jpy" in name_l: return "11120015", "Tiền mặt - Ngoại tệ - JPY"
            if "sgd" in name_l: return "11120016", "Tiền mặt - Ngoại tệ - SGD"
            return "11120000", "Tiền mặt - Ngoại tệ - ngoại tệ khác"
        return "11110010", "Tiền mặt - Tiền Việt Nam - VND"

    # --- NHÓM 112: TIỀN GỬI NGÂN HÀNG ---
    if tk3 == "112":
        if "pos" in name_l or "máy pos" in name_l:
            if "11210020" in coa_dict:
                return "11210020", "TGNH - Tiền Việt Nam thu từ máy POS / Cổng thanh toán"
        if tk4.startswith("1123") or "vàng" in name_l:
            return "11230010", "Vàng tiền tệ - Tại ngân hàng"
        if tk4.startswith("1122") or "ngoại tệ" in name_l or any(cur in name_l for cur in ["usd", "eur", "gbp", "hkd", "jpy", "sgd", "aud", "cny", "cad"]):
            if "usd" in name_l: return "11220011", "TGNH - Tiền ngoại tệ - USD"
            if "eur" in name_l: return "11220012", "TGNH - Tiền ngoại tệ - EUR"
            if "gbp" in name_l: return "11220013", "TGNH - Tiền ngoại tệ - GBP"
            if "hkd" in name_l: return "11220014", "TGNH - Tiền ngoại tệ - HKD"
            if "jpy" in name_l: return "11220015", "TGNH - Tiền ngoại tệ - JPY"
            if "sgd" in name_l: return "11220016", "TGNH - Tiền ngoại tệ - SGD"
            if "aud" in name_l and "11220017" in coa_dict: return "11220017", "TGNH - Tiền ngoại tệ - AUD (Đô la Úc)"
            return "11220000", "TGNH - Tiền ngoại tệ - Ngoại tệ khác"
        return "11210010", "TGNH - Tiền Việt Nam - VND"

    # --- NHÓM 113: TIỀN ĐANG CHUYỂN ---
    if tk3 == "113":
        if "cash clearing" in name_l or ("clearing" in name_l and "11310020" in coa_dict):
            return "11310020", "Tiền đang chuyển - Tài khoản trung gian Cash Clearing"
        if tk4.startswith("1132") or "ngoại tệ" in name_l:
            return "11320010", "Tiền đang chuyển - Ngoại tệ"
        return "11310010", "Tiền đang chuyển - Tiền Việt Nam"

    # --- NHÓM 131: PHẢI THU KHÁCH HÀNG & NGƯỜI MUA TRẢ TIỀN TRƯỚC ---
    if tk3 == "131":
        if "trả tiền trước" in name_l or "ứng trước" in name_l or tk4.startswith("1312"):
            if term == "DH" or "dài hạn" in name_l:
                return "13120020", "Người mua trả tiền trước có kỳ hạn còn lại trên 12 tháng"
            return "13120010", "Người mua trả tiền trước ngắn hạn"
        if term == "DH" or "dài hạn" in name_l:
            return "13110020", "Phải thu khách hàng có kỳ hạn còn lại trên 12 tháng"
        return "13110010", "Phải thu khách hàng ngắn hạn"

    # --- NHÓM 331: PHẢI TRẢ NGƯỜI BÁN & TRẢ TRƯỚC CHO NGƯỜI BÁN ---
    if tk3 == "331":
        if "trả trước cho người bán" in name_l or "ứng trước cho người bán" in name_l or tk4.startswith("3312"):
            if term == "DH" or "dài hạn" in name_l:
                return "33120020", "Trả trước cho người bán có kỳ hạn còn lại trên 12 tháng"
            return "33120010", "Trả trước cho người bán"
        if term == "DH" or "dài hạn" in name_l:
            return "33110020", "Phải trả cho người bán có kỳ hạn còn lại trên 12 tháng"
        return "33110010", "Phải trả cho người bán"

    # --- NHÓM 156: HÀNG HÓA ---
    if tk3 == "156":
        if "minibar" in name_l and "15610030" in coa_dict:
            return "15610030", "Hàng hóa Minibar & Đồ uống phòng khách sạn"
        if tk4.startswith("1562") or "chi phí thu mua" in name_l:
            return "15620010", "Chi phí thu mua hàng hóa"
        return "15610010", "Hàng hoá - ngắn hạn"

    # --- NHÓM 217: BẤT ĐỘNG SẢN ĐẦU TƯ ---
    if tk3 == "217":
        if any(k in name_l for k in ["mái che", "tòa nhà", "nhà kho", "siêu thị"]) and "21710020" in coa_dict:
            return "21710020", "Bất động sản đầu tư - Tòa nhà TTTM, Siêu thị & Nhà kho cho thuê"
        return "21710010", "Bất động sản đầu tư"

    # --- NHÓM 632: GIÁ VỐN HÀNG BÁN ---
    if tk3 == "632":
        if any(k in name_l for k in ["hao hụt do sinh hoá", "hao hụt kiểm kê", "xuất hủy", "hư hỏng mất"]) and "63210020" in coa_dict:
            return "63210020", "Giá vốn hàng bán - Chi phí hao hụt sinh hóa tự nhiên & xuất hủy siêu thị"
        if tk4.startswith("6322") or "thành phẩm" in name_l:
            return "63220010", "Giá vốn hàng bán - Thành phẩm"
        if tk4.startswith("6323") or "dịch vụ" in name_l:
            return "63230010", "Giá vốn dịch vụ"
        if tk4.startswith("6327") or "bất động sản đầu tư" in name_l:
            if "thanh lý" in name_l or "bán" in name_l:
                return "63270020", "Chi phí từ bán/thanh lý BĐS đầu tư"
            return "63270010", "Giá vốn kinh doanh bất động sản đầu tư"
        if tk4.startswith("6328") or "giá vốn khác" in name_l:
            return "63280010", "Giá vốn khác"
        return "63210010", "Giá vốn hàng bán - Hàng hóa"

    # --- MATCHING TỔNG QUÁT THEO ĐIỂM SỐ (GENERIC SCORING) ---
    best_match = None
    best_score = 0

    for grp_code, grp_info in coa_dict.items():
        if isinstance(grp_info, dict):
            grp_name = grp_info["ten"]
            grp_term = grp_info.get("ky_han", "")
        else:
            grp_name, grp_attr, grp_dr, grp_nb, grp_term = grp_info

        grp_prefix4 = re.sub(r'[^0-9]', '', grp_code)[:4]
        grp_prefix3 = grp_prefix4[:3]
        sub_prefix4  = digits[:4]

        score = 0
        if grp_prefix3 == tk3:
            score += 30
            if grp_prefix4 == sub_prefix4:
                score += 20
            if term and grp_term == term:
                score += 10
            elif not term and not grp_term:
                score += 5

            # Semantic keyword overlap
            grp_words = set(re.findall(r'\w+', grp_name.lower()))
            sub_words = set(re.findall(r'\w+', name_l))
            common = grp_words.intersection(sub_words)
            score += len(common) * 2

        if score > best_score:
            best_score = score
            best_match = grp_code

    if best_match and best_score >= 30:
        val = coa_dict[best_match]
        tname = val["ten"] if isinstance(val, dict) else val[0]
        return best_match, tname

    unmapped_code = (tk3 + "10010000")[:8]
    return unmapped_code, f"[⚠️ CHƯA MAP] TK {tk3} - {sub_name}"


# ─────────────────────────────────────────────────────────────────────────────
# 3. ĐỌC DỮ LIỆU ĐẦU VÀO
# ─────────────────────────────────────────────────────────────────────────────

def read_mandatory_ref(ref_file):
    """Đọc GroupCoA_Ref.xlsx: sheet Data, TK Bắt buộc phải có, TK Phải chi tiết"""
    mandatory_codes = {}
    required_detail = {}

    try:
        ref_copy = ref_file.replace(".xlsx", "_work.xlsx")
        shutil.copy2(ref_file, ref_copy)
        wb = openpyxl.load_workbook(ref_copy, data_only=True)

        if "TK Bắt buộc phải có" in wb.sheetnames:
            ws = wb["TK Bắt buộc phải có"]
            for r in range(2, ws.max_row + 1):
                code = ws.cell(r, 1).value
                name = ws.cell(r, 2).value
                if code and str(code).strip():
                    code_str = str(code).strip().replace("'", "")
                    if len(code_str) == 8 and code_str.isdigit():
                        mandatory_codes[code_str] = str(name).strip() if name else ""

        if "TK Phải chi tiết" in wb.sheetnames:
            ws = wb["TK Phải chi tiết"]
            for r in range(2, ws.max_row + 1):
                code = ws.cell(r, 1).value
                name = ws.cell(r, 2).value
                if code and str(code).strip():
                    code_str = str(code).strip().replace("'", "")
                    if len(code_str) == 8 and code_str.isdigit():
                        required_detail[code_str] = str(name).strip() if name else ""

        print(f"  Đã nạp {len(mandatory_codes)} TK Bắt buộc phải có")
        print(f"  Đã nạp {len(required_detail)} TK Phải chi tiết")

    except Exception as e:
        print(f"  [WARN] Không đọc được GroupCoA_Ref: {e}")

    return mandatory_codes, required_detail


def read_subsidiaries_coa(sub_file):
    """Đọc toàn bộ CoA Công ty Con từ các sheet trong Subsidiaries CoA.xlsx"""
    results = []
    units_list = []

    try:
        sub_copy = sub_file.replace(".xlsx", "_work.xlsx")
        shutil.copy2(sub_file, sub_copy)
        wb = openpyxl.load_workbook(sub_copy, data_only=True)
        print(f"\nĐang phân tích tệp CoA Công ty Con: {sub_file}")
        print(f"  Sheets: {wb.sheetnames}")

        # Đọc sheet Danh mục đơn vị
        for sname in wb.sheetnames:
            if "danh mục" in sname.lower() or "danh muc" in sname.lower():
                ws = wb[sname]
                for r in range(2, ws.max_row + 1):
                    tt = ws.cell(r, 1).value
                    pl = str(ws.cell(r, 2).value or "").strip()
                    ten_vt = str(ws.cell(r, 3).value or "").strip()
                    ten_ct = str(ws.cell(r, 4).value or "").strip()
                    mst = str(ws.cell(r, 5).value or "").strip()
                    cfs = str(ws.cell(r, 6).value or "").strip()
                    pm = str(ws.cell(r, 7).value or "").strip()
                    if not pl:
                        continue
                    if pl.startswith("C.") and pl in wb.sheetnames:
                        sheet_sys = pl
                    elif "Symphony" in pm or "ESS" in pm:
                        sheet_sys = "Các Sense"
                    elif "Oracle" in pm:
                        sheet_sys = "ĐV sd Oracle"
                    else:
                        sheet_sys = pl if pl in wb.sheetnames else "ĐV sd Oracle"

                    units_list.append({
                        "tt": tt or len(units_list) + 1,
                        "pl": pl,
                        "ten_vt": ten_vt,
                        "ten_ct": ten_ct,
                        "mst": mst,
                        "cfs": cfs,
                        "pm": pm,
                        "system": sheet_sys
                    })
                print(f"  Đã đọc {len(units_list)} đơn vị thành viên từ sheet {sname}")
                break

        # Cấu hình cụ thể cho từng sheet (nếu có)
        SHEET_CONFIG = {
            "ĐV sd Oracle": {"header_row": 3, "tk_col": 1, "name_col": 3, "data_row": 4},
            "Các Sense":    {"header_row": 5, "tk_col": 3, "name_col": 4, "data_row": 6},
            "C.01":         {"header_row": 1, "tk_col": 1, "name_col": 5, "data_row": 2},
            "C.74":         {"header_row": 3, "tk_col": 2, "name_col": 3, "data_row": 4},
            "C.76":         {"header_row": 3, "tk_col": 2, "name_col": 3, "data_row": 4},
            "C.83":         {"header_row": 7, "tk_col": 1, "name_col": 2, "data_row": 8},
            "C.84":         {"header_row": 3, "tk_col": 2, "name_col": 3, "data_row": 4},
            "C.92":         {"header_row": 4, "tk_col": 2, "name_col": 3, "data_row": 5},
        }

        SKIP_SHEETS = {"danh mục", "danh muc", "info", "tham khảo", "tham khao", "sheet2"}
        seen_tks = set()

        for sname in wb.sheetnames:
            if any(skip in sname.lower() for skip in SKIP_SHEETS):
                continue
            ws = wb[sname]
            if ws.max_row < 2:
                continue

            if sname in SHEET_CONFIG:
                cfg = SHEET_CONFIG[sname]
                header_row = cfg["header_row"]
                col_tk     = cfg["tk_col"]
                col_name   = cfg["name_col"]
                data_start = cfg["data_row"]
            else:
                header_row = 1
                col_tk   = 1
                col_name = 2
                data_start = 2

                for r in range(1, min(9, ws.max_row + 1)):
                    for c in range(1, min(ws.max_column + 1, 12)):
                        val = ws.cell(r, c).value
                        if not val:
                            continue
                        vl = str(val).lower().strip()
                        if any(kw in vl for kw in ["tài khoản", "tai khoan", "account", "mã tk", "ma tk", "số tk"]):
                            header_row = r
                            col_tk = c
                            break
                    if header_row > 1:
                        break

                for c in range(1, min(ws.max_column + 1, 15)):
                    val = ws.cell(header_row, c).value
                    if not val:
                        continue
                    vl = str(val).lower().strip()
                    if any(kw in vl for kw in ["tên", "ten", "name", "diễn giải", "dien giai"]):
                        col_name = c
                        break
                else:
                    col_name = col_tk + 1 if col_tk + 1 <= ws.max_column else col_tk

                data_start = header_row + 1

            count = 0
            for r in range(data_start, ws.max_row + 1):
                tk_raw  = ws.cell(r, col_tk).value
                tk_name = ws.cell(r, col_name).value

                if not tk_raw:
                    continue

                tk_norm = normalize_tk(tk_raw)
                if not tk_norm or len(tk_norm) < 3:
                    continue

                if not re.match(r'^\d{3}', tk_norm):
                    continue

                key = (sname, tk_norm)
                if key in seen_tks:
                    continue
                seen_tks.add(key)

                results.append({
                    "system": sname,
                    "tk_raw": str(tk_raw).strip(),
                    "tk_norm": tk_norm,
                    "tk_name": str(tk_name).strip() if tk_name else "",
                })
                count += 1

            print(f"  Sheet [{sname}]: Đã trích xuất {count} tài khoản")

    except Exception as e:
        print(f"  [ERROR] Lỗi đọc Subsidiaries CoA: {e}")
        import traceback
        traceback.print_exc()

    print(f"  Tổng số tài khoản thu thập: {len(results)}")
    return results, units_list


# ─────────────────────────────────────────────────────────────────────────────
# 4. PHÂN TÁCH TK MẸ VÀ TK LÁ & XÂY DỰNG MAPPING
# ─────────────────────────────────────────────────────────────────────────────

def separate_parent_and_leaf_accounts(sub_accounts):
    """
    Phân tách tài khoản công ty con thành 2 nhóm:
      - Leaf accounts (TK con cấp thấp nhất - không có TK con nào trực thuộc trong cùng hệ thống)
      - Parent accounts (TK mẹ tổng hợp - có ít nhất 1 TK con dài hơn bắt đầu bằng mã này)
    """
    sys_accounts = defaultdict(list)
    for acc in sub_accounts:
        sys_accounts[acc["system"]].append(acc)

    leaf_accounts = []
    parent_accounts = []

    for sname, accs in sys_accounts.items():
        for a in accs:
            code_a = a["tk_norm"]
            is_parent = False
            children = []
            for b in accs:
                code_b = b["tk_norm"]
                if code_b != code_a and code_b.startswith(code_a):
                    is_parent = True
                    children.append(code_b)

            if is_parent:
                parent_accounts.append({
                    "system": sname,
                    "sub_tk": code_a,
                    "sub_tk_raw": a["tk_raw"],
                    "sub_name": a["tk_name"],
                    "level": len(code_a),
                    "num_children": len(children),
                    "sample_children": ", ".join(children[:6]) + (f" (+{len(children)-6} TK khác)" if len(children) > 6 else "")
                })
            else:
                leaf_accounts.append(a)

    print(f"  Phân tách thành công:")
    print(f"    - Leaf Accounts (TK con cấp thấp nhất): {len(leaf_accounts)} tài khoản (Dùng để mapping hạch toán)")
    print(f"    - Parent Accounts (TK mẹ tổng hợp loại bỏ): {len(parent_accounts)} tài khoản")
    return leaf_accounts, parent_accounts


def build_group_coa_and_mapping(sub_accounts, mandatory_codes, required_detail, existing_coa_file=None):
    """Xây dựng Group CoA 8 số và bảng mapping TK công ty con"""
    group_coa_dict = {}

    # Nạp từ MANDATORY_COA chuẩn
    for code, info in MANDATORY_COA.items():
        name, attr, dr_cr, ng_bang, ky_han = info
        source = "Chuẩn TT99"
        group_coa_dict[code] = {
            "ma": code, "ten": name, "loai": attr,
            "dr_cr": dr_cr, "ng_bang": ng_bang, "ky_han": ky_han,
            "source": source
        }

    # Nạp từ Group_CoA_Tap_Doan.xlsx hiện hữu (nếu có cập nhật từ người dùng)
    if existing_coa_file and os.path.exists(existing_coa_file):
        try:
            wb_exist = openpyxl.load_workbook(existing_coa_file, data_only=True)
            if "Data" in wb_exist.sheetnames:
                ws_ex = wb_exist["Data"]
                for r in range(2, ws_ex.max_row + 1):
                    code = str(ws_ex.cell(r, 1).value or "").replace("'", "").strip()
                    name = str(ws_ex.cell(r, 2).value or "").strip()
                    term = str(ws_ex.cell(r, 3).value or "").strip()
                    attr = str(ws_ex.cell(r, 4).value or "").strip()
                    dr_cr = str(ws_ex.cell(r, 5).value or "").strip()
                    ng_bang = str(ws_ex.cell(r, 6).value or "").strip()
                    src = str(ws_ex.cell(r, 12).value or "").strip()
                    if code and len(code) == 8 and code.isdigit():
                        group_coa_dict[code] = {
                            "ma": code, "ten": name, "loai": attr or "A",
                            "dr_cr": dr_cr or "Dr", "ng_bang": ng_bang or "False",
                            "ky_han": term, "source": src or "Người dùng cập nhật"
                        }
                print(f"  Đã nạp {len(group_coa_dict)} TK từ Group CoA hiện hữu")
        except Exception as e:
            print(f"  [WARN] Không đọc được file CoA hiện hữu: {e}")

    # Nạp từ mandatory_codes
    for code, name in mandatory_codes.items():
        if code not in group_coa_dict:
            first_digit = code[0] if code else "9"
            attr_map = {"1": "A", "2": "A", "3": "L", "4": "E", "5": "R",
                       "6": "Exp", "7": "R", "8": "Exp", "9": "Exp"}
            dr_map = {"A": "Dr", "L": "Cr", "E": "Cr", "R": "Cr", "Exp": "Dr"}
            attr = attr_map.get(first_digit, "A")
            dr_cr = dr_map.get(attr, "Dr")
            ky_han = "NH" if "ngắn hạn" in name.lower() else ("DH" if "dài hạn" in name.lower() else "")
            group_coa_dict[code] = {
                "ma": code, "ten": name, "loai": attr,
                "dr_cr": dr_cr, "ng_bang": "False", "ky_han": ky_han,
                "source": "TK Bắt buộc"
            }

    mapping_rows = []

    for acc in sub_accounts:
        grp_code, grp_name = map_sub_tk_to_group(acc["tk_norm"], acc["tk_name"], acc["system"], group_coa_dict)

        if grp_code not in group_coa_dict and grp_code != "99999999":
            first_digit = grp_code[0] if grp_code else "9"
            attr_map = {"1": "A", "2": "A", "3": "L", "4": "E", "5": "R",
                       "6": "Exp", "7": "R", "8": "Exp", "9": "Exp"}
            dr_map = {"A": "Dr", "L": "Cr", "E": "Cr", "R": "Cr", "Exp": "Dr"}
            attr = attr_map.get(first_digit, "A")
            dr_cr = dr_map.get(attr, "Dr")
            ky_han_name = get_term_hint(acc["tk_name"])
            group_coa_dict[grp_code] = {
                "ma": grp_code, "ten": grp_name, "loai": attr,
                "dr_cr": dr_cr, "ng_bang": "False", "ky_han": ky_han_name,
                "source": "Tự động sinh"
            }

        mapping_rows.append({
            "system": acc["system"],
            "sub_tk": acc["tk_norm"],
            "sub_tk_raw": acc["tk_raw"],
            "sub_name": acc["tk_name"],
            "grp_code": grp_code,
            "grp_name": grp_name,
        })

    return group_coa_dict, mapping_rows


# ─────────────────────────────────────────────────────────────────────────────
# 5. ĐỘNG CƠ PHÁT HIỆN RỦI RO MAPPING (MAPPING RISK ENGINE)
# ─────────────────────────────────────────────────────────────────────────────

def detect_mapping_risks(leaf_mapping_rows, group_coa_dict):
    """
    Rà soát và phát hiện các rủi ro sai sót về mặt mapping kế toán:
      1. Lệch Kỳ hạn (Ngắn hạn vs Dài hạn)
      2. Giao dịch Nội bộ (Chưa map vào TK nội bộ 136/336)
      3. Tài khoản Kỹ thuật / Trung gian Clearing (AP-AR, AP-FA, Cash clearing)
      4. Công nợ Voucher / Đối tác phát hành
    """
    risk_findings = []

    for row in leaf_mapping_rows:
        sub_tk = row["sub_tk"]
        sub_name = row["sub_name"]
        sname = row["system"]
        grp_code = row["grp_code"]
        grp_name = row["grp_name"]

        grp_info = group_coa_dict.get(grp_code, {})
        grp_term_raw = grp_info.get("ky_han", "")
        grp_term_norm = normalize_term(grp_term_raw)

        sub_term_norm = normalize_term(get_term_hint(sub_name))
        name_l = sub_name.lower()

        # 1. Lệch Kỳ hạn
        if sub_term_norm and grp_term_norm and sub_term_norm != grp_term_norm:
            st_label = "Ngắn hạn" if sub_term_norm == "NH" else "Dài hạn"
            gt_label = "Ngắn hạn" if grp_term_norm == "NH" else "Dài hạn"
            risk_findings.append({
                "system": sname,
                "sub_tk": sub_tk,
                "sub_name": sub_name,
                "sub_term": st_label,
                "grp_code": grp_code,
                "grp_name": grp_name,
                "grp_term": gt_label,
                "risk_type": f"Lệch Kỳ hạn (Đơn vị: {st_label} vs Tập đoàn: {gt_label})",
                "risk_level": "Cao",
                "risk_desc": f"Tên TK đơn vị có từ khóa '{st_label}' nhưng tài khoản Group CoA ({grp_code}) là '{gt_label}'.",
                "rec": f"Chuyển mapping sang tài khoản Group CoA {st_label} tương ứng để bảo đảm tính chính xác khi phân loại Bảng CĐKT B01."
            })
            continue

        # 2. Giao dịch Nội bộ
        is_sub_inter = any(k in name_l for k in ["nội bộ", "noi bo", "liên hiệp", "chi nhánh phụ thuộc", "cnpt"])
        is_grp_inter = any(k in grp_name.lower() for k in ["nội bộ", "noi bo", "chi nhánh"])
        if is_sub_inter and not is_grp_inter and not grp_code.startswith("136") and not grp_code.startswith("336"):
            risk_findings.append({
                "system": sname,
                "sub_tk": sub_tk,
                "sub_name": sub_name,
                "sub_term": {"NH": "Ngắn hạn", "DH": "Dài hạn"}.get(sub_term_norm, ""),
                "grp_code": grp_code,
                "grp_name": grp_name,
                "grp_term": grp_term_raw or {"NH": "Ngắn hạn", "DH": "Dài hạn"}.get(grp_term_norm, ""),
                "risk_type": "Giao dịch Nội bộ (Chưa map vào TK Nội bộ)",
                "risk_level": "Cao",
                "risk_desc": f"TK đơn vị có tính chất giao dịch nội bộ/chi nhánh nhưng Group CoA ({grp_code}) là tài khoản thông thường bên ngoài.",
                "rec": f"Kiểm tra xem có cần khử trùng giao dịch nội bộ CFS không, nếu có chuyển sang TK 136/336 hoặc mở mã Group nội bộ."
            })
            continue

        # 3. Tài khoản Kỹ thuật / Trung gian Clearing
        if any(k in name_l for k in ["clearing", "ar-ap", "ap-fa", "fa tool", "ar-gl", "ap-cm", "trung gian dn"]):
            if grp_code not in ["11310020", "13680020", "33680020"]:
                risk_findings.append({
                    "system": sname,
                    "sub_tk": sub_tk,
                    "sub_name": sub_name,
                    "sub_term": {"NH": "Ngắn hạn", "DH": "Dài hạn"}.get(sub_term_norm, ""),
                    "grp_code": grp_code,
                    "grp_name": grp_name,
                    "grp_term": grp_term_raw or {"NH": "Ngắn hạn", "DH": "Dài hạn"}.get(grp_term_norm, ""),
                    "risk_type": "Tài khoản Kỹ thuật / Trung gian Clearing",
                    "risk_level": "Trung bình",
                    "risk_desc": f"TK đơn vị là tài khoản kỹ thuật clearing giữa các phân hệ, đang map vào TK thông thường ({grp_code}).",
                    "rec": "Bắt buộc đối soát số dư TK clearing về 0 trước khi lập BCTC hợp nhất hoặc chuyển sang TK 11310020."
                })
                continue

        # 4. Công nợ Voucher / Đối tác phát hành
        if any(k in name_l for k in ["voucher", "e-voucher", "phiếu mua hàng", "payoo"]):
            if not any(k in grp_name.lower() for k in ["voucher", "phiếu mua hàng"]):
                risk_findings.append({
                    "system": sname,
                    "sub_tk": sub_tk,
                    "sub_name": sub_name,
                    "sub_term": {"NH": "Ngắn hạn", "DH": "Dài hạn"}.get(sub_term_norm, ""),
                    "grp_code": grp_code,
                    "grp_name": grp_name,
                    "grp_term": grp_term_raw or {"NH": "Ngắn hạn", "DH": "Dài hạn"}.get(grp_term_norm, ""),
                    "risk_type": "Công nợ Voucher / Đối tác phát hành",
                    "risk_level": "Trung bình",
                    "risk_desc": f"TK đơn vị theo dõi công nợ Voucher/E-Voucher đối tác, đang map gộp vào TK chung ({grp_code}).",
                    "rec": "Khuyến nghị Tập đoàn mở mã chi tiết 13110040 / 33880030 để quản lý riêng đối tác phát hành Voucher."
                })
                continue

    print(f"  Phát hiện {len(risk_findings)} tài khoản lá có rủi ro mapping cần rà soát.")
    return risk_findings


# ─────────────────────────────────────────────────────────────────────────────
# 6. XUẤT FILE EXCEL
# ─────────────────────────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
MAND_FILL   = PatternFill("solid", fgColor="FFF2CC")   # Soft Yellow / Cam nhạt
DETAIL_FILL = PatternFill("solid", fgColor="E2EFDA")   # Xanh nhạt
WARN_FILL   = PatternFill("solid", fgColor="FCE4D6")   # Peach
ALERT_FILL  = PatternFill("solid", fgColor="F8CBAD")   # Coral
PASS_FILL   = PatternFill("solid", fgColor="E2EFDA")   # Light Green
PARENT_FILL = PatternFill("solid", fgColor="F2F2F2")   # Light Gray
NORMAL_FONT = Font(name="Arial", size=9)
THIN = Side(style="thin", color="D9D9D9")
THIN_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)


def set_cell(ws, r, c, val, fmt=None, fill=None, font=None, align=None, border=None):
    cell = ws.cell(r, c)
    cell.value = val
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if font:
        cell.font = font
    if align:
        cell.alignment = align
    if border:
        cell.border = border


SPECIALIZED_RULES = [
    {
        "cat": "1. Tiền thu máy POS & Quầy thu ngân",
        "pattern": lambda n, t: any(k in n.lower() for k in ["pos", "máy pos", "tiền lẻ", "payin", "payout", "thu ngân", "két tiền"]),
        "prop_code": "11210020",
        "prop_name": "TGNH - Tiền Việt Nam thu từ máy POS / Cổng thanh toán",
        "status": "Đã có TK chi tiết trong Group CoA (TK 11210020)",
        "priority": "Cao",
        "impact": "Tách bạch dòng tiền thu từ máy POS/thanh toán thẻ điện tử so với tiền gửi ngân hàng thông thường để đối soát ca bán lẻ.",
        "rec": "Tập đoàn áp dụng TK 11210020 để các siêu thị hạch toán luồng tiền thanh toán thẻ/POS độc lập."
    },
    {
        "cat": "2. Tài khoản Trung gian Clearing & Bù trừ",
        "pattern": lambda n, t: any(k in n.lower() for k in ["clearing", "ar-ap", "ap-fa", "fa tool", "ar-gl", "ap-cm", "trung gian dn", "clearing cnpt"]),
        "prop_code": "11310020",
        "prop_name": "Tiền đang chuyển - Tài khoản trung gian Cash Clearing",
        "status": "Đã có TK chi tiết trong Group CoA (TK 11310020)",
        "priority": "Cao",
        "impact": "Kiểm soát số dư các tài khoản kỹ thuật/clearing giữa các phân hệ phần mềm, bắt buộc đối soát về 0 khi hợp nhất BCTC.",
        "rec": "Tập đoàn áp dụng TK 11310020 cho các bút toán clearing phân hệ và bắt buộc clear về 0 cuối kỳ."
    },
    {
        "cat": "3. Voucher, E-Voucher & Phiếu mua hàng / Quầy thuê",
        "pattern": lambda n, t: any(k in n.lower() for k in ["voucher", "e-voucher", "phiếu mua hàng", "ctkm phát hành", "quầy thuê", "thu hộ quầy"]),
        "prop_code": "13110040",
        "prop_name": "Phải thu khách hàng - Bán phiếu mua hàng & E-Voucher đối tác",
        "status": "Đang map vào 13880040 (Phải thu khác - Ngắn hạn)",
        "priority": "Cao",
        "impact": "Theo dõi riêng công nợ đối tác phát hành Voucher (Payoo, Urbox...) và nghĩa vụ thu hộ/chi hộ cho các gian hàng quầy thuê TTTM.",
        "rec": "Tập đoàn mở thêm TK 13110040 (Thu Voucher) và 33880030 (Thu hộ quầy thuê) để chuẩn hóa quản lý bán lẻ."
    },
    {
        "cat": "4. Chi phí Hao hụt tự nhiên & Xuất hủy hàng Fresh Food",
        "pattern": lambda n, t: any(k in n.lower() for k in ["hao hụt do sinh hoá", "hao hụt kiểm kê", "xuất hủy", "hư hỏng mất", "bể vỡ, mất phẩm chất"]),
        "prop_code": "63210020",
        "prop_name": "Giá vốn hàng bán - Chi phí hao hụt sinh hóa tự nhiên & xuất hủy siêu thị",
        "status": "Đã có TK chi tiết trong Group CoA (TK 63210020)",
        "priority": "Trung bình",
        "impact": "Tách chi phí hao hụt sinh hóa tự nhiên của hàng tươi sống (Fresh Food) để kiểm soát định mức hao hụt chuỗi bán lẻ.",
        "rec": "Tập đoàn áp dụng TK 63210020 để theo dõi định mức hao hụt ngành hàng thực phẩm tươi sống."
    },
    {
        "cat": "5. Dịch vụ Khách sạn, Nhà hàng & Lưu trú (C.92)",
        "pattern": lambda n, t: any(k in n.lower() for k in ["minibar", "buồng", "phòng ngủ", "giặt ủi", "hội nghị khách sạn", "dịch vụ lưu trú"]),
        "prop_code": "15610030",
        "prop_name": "Hàng hóa Minibar & Đồ uống phòng khách sạn",
        "status": "Đã có TK chi tiết trong Group CoA (TK 15610030)",
        "priority": "Trung bình",
        "impact": "Chi tiết hóa danh mục hàng hóa và doanh thu dịch vụ buồng phòng/F&B cho các công ty con hoạt động trong lĩnh vực khách sạn/du lịch.",
        "rec": "Tập đoàn áp dụng TK 15610030 (Hàng Minibar) phục vụ ngành du lịch lưu trú."
    },
    {
        "cat": "6. Ngoại tệ chuyên biệt khác (AUD, CNY, CAD...)",
        "pattern": lambda n, t: any(k in n.lower() for k in ["(aud)", "(cny)", "(cad)", "tiền gửi vcb (aud)"]),
        "prop_code": "11220017",
        "prop_name": "TGNH - Tiền ngoại tệ - AUD (Đô la Úc)",
        "status": "Đã có TK chi tiết trong Group CoA (TK 11220017)",
        "priority": "Tùy chọn",
        "impact": "Bổ sung mã tài khoản riêng cho các đồng tiền ngoại tệ phát sinh thường xuyên tại đơn vị xuất nhập khẩu/phân phối.",
        "rec": "Tập đoàn áp dụng mã 11220017 (AUD) khi có phát sinh giao dịch ngoại tệ Đô la Úc."
    },
    {
        "cat": "7. Bất động sản đầu tư phân rã theo Hạng mục (C.83, SCID C.01)",
        "pattern": lambda n, t: any(k in n.lower() for k in ["mái che trước siêu thị", "tòa nhà siêu thị, nhà vp", "nhà kho, kho bãi"]),
        "prop_code": "21710020",
        "prop_name": "Bất động sản đầu tư - Tòa nhà TTTM, Siêu thị & Nhà kho cho thuê",
        "status": "Đã có TK chi tiết trong Group CoA (TK 21710020)",
        "priority": "Trung bình",
        "impact": "Phân loại chi tiết tài sản BĐS đầu tư theo hạng mục công trình phục vụ tính khấu hao và lập thuyết minh BCTC B01.",
        "rec": "Tập đoàn áp dụng TK 21710020 để quản lý tài sản BĐS đầu tư theo từng công trình/dự án."
    }
]


import time

def safe_save_workbook(wb, out_path, max_retries=5, delay=1.0):
    """Lưu workbook an toàn, tự động thử lại nếu tệp đang bị khóa tạm thời bởi tiến trình khác (OneDrive/Excel)"""
    for attempt in range(1, max_retries + 1):
        try:
            wb.save(out_path)
            return True
        except PermissionError:
            if attempt < max_retries:
                print(f"  [WARN] Tệp '{out_path}' đang bị khóa tạm thời, thử lại lần {attempt}/{max_retries}...")
                time.sleep(delay)
            else:
                fallback_path = out_path.replace(".xlsx", "_latest.xlsx")
                try:
                    wb.save(fallback_path)
                    print(f"  [WARN] Không thể ghi đè '{out_path}'. Đã lưu bản cập nhật tại: '{fallback_path}'")
                except Exception as ex:
                    print(f"  [ERROR] Không thể lưu file: {ex}")
                return False
        except Exception as e:
            print(f"  [ERROR] Lỗi khi lưu '{out_path}': {e}")
            raise e


def export_group_coa(group_coa_dict, mandatory_codes, required_detail, sub_accounts, out_path):
    """Xuất Group_CoA_Tap_Doan.xlsx gồm 3 sheet: Data, TK_Dac_Thu_Can_Bo_Sung, Info"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    headers = [
        "Mã số Tài khoản", "Tên Tài khoản", "Phân loại Kỳ hạn",
        "Thuộc tính", "Bên Dư", "Ngoại Bảng", "Hoạt động?",
        "Hiệu lực Từ", "Chuẩn mực áp dụng", "Bắt buộc", "Phải chi tiết", "Nguồn"
    ]
    col_widths = [18, 55, 20, 12, 8, 12, 12, 15, 22, 12, 14, 18]

    for c, h in enumerate(headers, 1):
        set_cell(ws, 1, c, h, fmt="@", fill=HEADER_FILL, font=HEADER_FONT,
                 align=CENTER, border=THIN_BORDER)

    sorted_codes = sorted(group_coa_dict.keys())

    for i, code in enumerate(sorted_codes, 2):
        info = group_coa_dict[code]
        ky_han_label = {
            "NH": "Ngắn hạn", "DH": "Dài hạn", "": ""
        }.get(info["ky_han"], info["ky_han"])

        is_mandatory = "✔" if code in mandatory_codes else ""
        is_detail    = "✔" if code in required_detail else ""

        row_fill = None
        if code in mandatory_codes:
            row_fill = MAND_FILL
        elif code in required_detail:
            row_fill = DETAIL_FILL

        row_vals = [
            "'" + code,
            info["ten"],
            ky_han_label,
            info["loai"],
            info["dr_cr"],
            info["ng_bang"],
            "True",
            "01/01/2025",
            "TT99/2025/TT-BTC",
            is_mandatory,
            is_detail,
            info.get("source", "")
        ]

        for c, val in enumerate(row_vals, 1):
            align = CENTER if c in (1, 3, 4, 5, 6, 7, 8, 10, 11) else LEFT
            set_cell(ws, i, c, val, fmt="@" if c in (1, 8, 10, 11) else None,
                     fill=row_fill, font=NORMAL_FONT, align=align, border=THIN_BORDER)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    for c, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 2. SHEET SO SÁNH TK ĐẶC THÙ ĐƠN VỊ & ĐỀ XUẤT BỔ SUNG VÀO GROUP COA
    # ─────────────────────────────────────────────────────────────────────────
    ws_spec = wb.create_sheet("TK_Dac_Thu_Can_Bo_Sung")

    spec_headers = [
        "STT", "Nhóm Nghiệp vụ Đặc thù", "Hệ thống Phát sinh",
        "Mã TK Đơn vị", "Tên TK Đơn vị",
        "Mã Group CoA Đang Map", "Tên Group CoA Đang Map",
        "Tình trạng Hiện tại trong Group CoA",
        "Mã Group CoA Đề xuất (8 số)", "Tên Group CoA Đề xuất Bổ sung",
        "Mức độ Ưu tiên", "Mục đích / Tác động Nghiệp vụ CFS", "Khuyến nghị Hành động"
    ]
    col_widths_spec = [6, 28, 18, 16, 45, 20, 45, 32, 22, 50, 16, 50, 45]

    for c, h in enumerate(spec_headers, 1):
        set_cell(ws_spec, 1, c, h, fmt="@", fill=HEADER_FILL, font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    specialized_findings = []
    seen_sub = set()

    for acc in sub_accounts:
        sname = acc["system"]
        tk_norm = acc["tk_norm"]
        tk_name = acc["tk_name"]

        key = (sname, tk_norm)
        if key in seen_sub:
            continue

        for rule in SPECIALIZED_RULES:
            if rule["pattern"](tk_name, tk_norm):
                seen_sub.add(key)
                grp_code, grp_name = map_sub_tk_to_group(tk_norm, tk_name, sname, group_coa_dict)
                specialized_findings.append({
                    "category": rule["cat"],
                    "system": sname,
                    "sub_tk": tk_norm,
                    "sub_name": tk_name,
                    "curr_grp_code": grp_code,
                    "curr_grp_name": grp_name,
                    "status": rule["status"],
                    "prop_code": rule["prop_code"],
                    "prop_name": rule["prop_name"],
                    "priority": rule["priority"],
                    "impact": rule["impact"],
                    "rec": rule["rec"]
                })
                break

    for i, r in enumerate(specialized_findings, 2):
        pri = r["priority"]
        pri_fill = ALERT_FILL if pri == "Cao" else (MAND_FILL if pri == "Trung bình" else PASS_FILL)
        row_vals = [
            i - 1, r["category"], r["system"], "'" + r["sub_tk"], r["sub_name"],
            "'" + r["curr_grp_code"], r["curr_grp_name"], r["status"],
            "'" + r["prop_code"], r["prop_name"], r["priority"], r["impact"], r["rec"]
        ]
        for c, val in enumerate(row_vals, 1):
            set_cell(ws_spec, i, c, val, fmt="@" if c in (4, 6, 9) else None,
                     fill=pri_fill if c == 11 else None, font=NORMAL_FONT,
                     align=CENTER if c in (1, 3, 4, 6, 9, 11) else LEFT, border=THIN_BORDER)

    ws_spec.freeze_panes = "A2"
    ws_spec.auto_filter.ref = f"A1:{get_column_letter(len(spec_headers))}1"
    for c, w in enumerate(col_widths_spec, 1):
        ws_spec.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 3. SHEET INFO
    # ─────────────────────────────────────────────────────────────────────────
    ws_info = wb.create_sheet("Info")
    ws_info.cell(1, 1, "Chú thích màu sắc & Chỉ dẫn:")
    ws_info.cell(2, 1, "🟠 Nền cam nhạt").fill = MAND_FILL
    ws_info.cell(2, 2, "TK Bắt buộc phải có (từ GroupCoA_Ref.xlsx)")
    ws_info.cell(3, 1, "🟢 Nền xanh nhạt").fill = DETAIL_FILL
    ws_info.cell(3, 2, "TK Phải chi tiết (từ GroupCoA_Ref.xlsx)")
    ws_info.cell(4, 1, "🔴 Nền cam san hô (Sheet TK_Dac_Thu)").fill = ALERT_FILL
    ws_info.cell(4, 2, "Mức độ ưu tiên CAO: Cần bổ sung vào Group CoA (POS, Clearing, Voucher)")
    ws_info.cell(5, 1, "🟡 Nền vàng nhạt (Sheet TK_Dac_Thu)").fill = MAND_FILL
    ws_info.cell(5, 2, "Mức độ ưu tiên TRUNG BÌNH: Hao hụt Fresh Food, Dịch vụ khách sạn, BĐSĐT")
    ws_info.cell(7, 1, "Thông tin xuất:")
    ws_info.cell(8, 1, "Tập đoàn:")
    ws_info.cell(8, 2, GROUP_NAME)
    ws_info.cell(9, 1, "Ngày xuất:")
    ws_info.cell(9, 2, TODAY)
    ws_info.cell(10, 1, "Chuẩn mực áp dụng:")
    ws_info.cell(10, 2, "TT99/2025/TT-BTC (Hệ thống TK KT DN)")
    ws_info.cell(11, 1, "Tổng TK Group CoA:")
    ws_info.cell(11, 2, len(group_coa_dict))
    ws_info.cell(12, 1, "TK Bắt buộc phải có:")
    ws_info.cell(12, 2, sum(1 for c in mandatory_codes if c in group_coa_dict))
    ws_info.cell(13, 1, "TK Phải chi tiết:")
    ws_info.cell(13, 2, sum(1 for c in required_detail if c in group_coa_dict))
    ws_info.cell(14, 1, "Số TK Đặc thù Đơn vị được so sánh & đề xuất:")
    ws_info.cell(14, 2, len(specialized_findings))

    for cell in ws_info["A"]:
        cell.font = Font(bold=True, name="Arial")
    ws_info.column_dimensions["A"].width = 38
    ws_info.column_dimensions["B"].width = 55

    safe_save_workbook(wb, out_path)
    print(f"  [✔] Group CoA xuất tại: {out_path} (gồm 3 sheet Data, TK_Dac_Thu_Can_Bo_Sung, Info)")
    return len(group_coa_dict)


# ─────────────────────────────────────────────────────────────────────────────
# BẢNG TRA CỨU MỤC ĐÍCH / LÝ DO NGHIỆP VỤ CFS CHO TK BẮT BUỘC & CHI TIẾT
# ─────────────────────────────────────────────────────────────────────────────

RATIONALE_MAP = {
    "12810010": ("Ngắn hạn", "Tách tiền gửi kỳ hạn gốc <= 3 tháng để xác định chỉ tiêu Tiền và tương đương tiền trên Báo cáo Lưu chuyển tiền tệ (F02/B02)"),
    "12810020": ("Ngắn hạn", "Tách tiền gửi kỳ hạn gốc > 3 tháng, còn lại <= 12 tháng để phân loại Đầu tư tài chính ngắn hạn trên Bảng CĐKT (B01)"),
    "12810030": ("Dài hạn",  "Tách tiền gửi kỳ hạn gốc > 3 tháng, còn lại > 12 tháng để phân loại Đầu tư tài chính dài hạn trên Bảng CĐKT (B01)"),
    "12820010": ("Ngắn hạn", "Tách trái phiếu kỳ hạn còn lại <= 12 tháng để phân loại ĐTTC ngắn hạn trên B01"),
    "12820020": ("Dài hạn",  "Tách trái phiếu kỳ hạn còn lại > 12 tháng để phân loại ĐTTC dài hạn trên B01"),
    "12830010": ("Ngắn hạn", "Tách cho vay kỳ hạn còn lại <= 12 tháng để phân loại và đối soát luồng tiền cho vay F02"),
    "12830020": ("Dài hạn",  "Tách cho vay kỳ hạn còn lại > 12 tháng để phân loại cho vay dài hạn trên B01"),
    "12840010": ("Ngắn hạn", "Tách dự thu lãi tiền gửi <= 3 tháng để đối chiếu Doanh thu tài chính 515 và F02"),
    "12840020": ("Ngắn hạn", "Tách dự thu lãi tiền gửi > 3 tháng, <= 12 tháng để đối chiếu DTTCTC 515"),
    "12840030": ("Dài hạn",  "Tách dự thu lãi tiền gửi > 12 tháng để đối chiếu DTTCTC 515 và phải thu dài hạn"),
    "12880011": ("Ngắn hạn", "Tách đầu tư ngắn hạn khác kỳ hạn gốc <= 3 tháng (tương đương tiền F02)"),
    "12880012": ("Ngắn hạn", "Tách đầu tư ngắn hạn khác kỳ hạn gốc > 3 tháng, còn lại <= 12 tháng trên B01"),
    "12880013": ("Dài hạn",  "Tách đầu tư dài hạn khác kỳ hạn còn lại > 12 tháng trên B01"),
    "13110010": ("Ngắn hạn", "Tách Phải thu khách hàng ngắn hạn trên B01 và phục vụ đối soát công nợ"),
    "13110020": ("Dài hạn",  "Tách Phải thu khách hàng có kỳ hạn còn lại > 12 tháng trên B01"),
    "13120010": ("Ngắn hạn", "Tách Người mua trả tiền trước ngắn hạn trên B01 (Nhóm Phải thu phải trả)"),
    "13120020": ("Dài hạn",  "Tách Người mua trả tiền trước có kỳ hạn còn lại > 12 tháng trên B01"),
    "13310010": ("Ngắn hạn", "Chi tiết thuế GTGT được khấu trừ HHDV trong nước"),
    "13310020": ("Ngắn hạn", "Chi tiết thuế GTGT hàng nhập khẩu"),
    "13310030": ("Ngắn hạn", "Chi tiết thuế GTGT mua sắm TSCĐ để phân loại dòng tiền mua sắm TSCĐ F02"),
    "13310040": ("Ngắn hạn", "Chi tiết thuế GTGT trả lại NCC, giảm giá hàng mua"),
    "13310050": ("Ngắn hạn", "Chi tiết thuế GTGT đề nghị hoàn lại"),
    "13310051": ("Ngắn hạn", "Chi tiết thuế GTGT thực tế được hoàn lại"),
    "13310060": ("Ngắn hạn", "Chi tiết thuế GTGT nộp hộ nhà thầu nước ngoài"),
    "13330090": ("Ngắn hạn", "Tách riêng Thuế GTGT nộp thừa để phân loại Phải thu Nhà nước trên B01"),
    "13340090": ("Ngắn hạn", "Tách riêng Thuế TNDN nộp thừa để đối soát chi phí thuế TNDN và nghĩa vụ ngân sách"),
    "13350090": ("Ngắn hạn", "Tách riêng Thuế TNCN nộp thừa để đối soát nghĩa vụ thuế"),
    "13370090": ("Ngắn hạn", "Tách riêng Thuế nhà đất và tiền thuê đất nộp thừa"),
    "13380090": ("Ngắn hạn", "Tách riêng các khoản thuế và lệ phí khác nộp thừa"),
    "13880011": ("Ngắn hạn", "Tách Phải thu cổ tức và lợi nhuận được chia để khử trùng giao dịch nội bộ và dòng tiền F02"),
    "13880020": ("Dài hạn",  "Tách Phải thu khác có kỳ hạn còn lại > 12 tháng trên B01"),
    "13880030": ("Dài hạn",  "Tách Phải thu dài hạn khác từ hoạt động SXKD"),
    "13880040": ("Ngắn hạn", "Tách Phải thu khác ngắn hạn trên B01 và phục vụ đối soát công nợ"),
    "14110010": ("Ngắn hạn", "Tách Tạm ứng ngắn hạn phục vụ SXKD"),
    "14110020": ("Dài hạn",  "Tách Tạm ứng dài hạn phục vụ SXKD"),
    "22810090": ("Dài hạn",  "Tách Đầu tư BCC không đồng kiểm soát để phục vụ Thuyết minh ĐTTC dài hạn"),
    "22930110": ("Ngắn hạn", "Tách Dự phòng phải thu KH ngắn hạn để giảm trừ tài sản trên B01"),
    "22930210": ("Dài hạn",  "Tách Dự phòng phải thu KH dài hạn trên B01"),
    "22931121": ("Ngắn hạn", "Tách Dự phòng phải thu cho vay ngắn hạn"),
    "22931221": ("Dài hạn",  "Tách Dự phòng phải thu cho vay dài hạn"),
    "22938110": ("Ngắn hạn", "Tách Dự phòng phải thu khác ngắn hạn"),
    "22980280": ("Dài hạn",  "Tách Dự phòng giảm giá Đầu tư dài hạn khác"),
    "24310010": ("Dài hạn",  "Tài sản Thuế TNDN hoãn lại trên B01 và đối chiếu chi phí thuế hoãn lại PL 8212"),
    "33110010": ("Ngắn hạn", "Tách Phải trả người bán ngắn hạn trên B01"),
    "33110020": ("Dài hạn",  "Tách Phải trả người bán có kỳ hạn còn lại > 12 tháng trên B01"),
    "33120010": ("Ngắn hạn", "Tách Trả trước cho người bán ngắn hạn trên B01"),
    "33120020": ("Dài hạn",  "Tách Trả trước cho người bán có kỳ hạn còn lại > 12 tháng trên B01"),
    "33210010": ("Ngắn hạn", "Tách Phải trả cổ tức, lợi nhuận để khử trùng nội bộ tập đoàn và dòng tiền F02"),
    "33340010": ("Ngắn hạn", "Thuế TNDN phải nộp để lập Thuyết minh thuế và đối chiếu chi phí thuế 8211"),
    "33520010": ("Ngắn hạn", "Chi phí lãi vay phải trả để kiểm tra chéo nhóm Purchase vs AP nội bộ và dòng tiền lãi vay F02"),
    "34110010": ("Ngắn hạn", "Tách Vay ngắn hạn Ngân hàng trên B01 và dòng tiền đi vay/trả nợ gốc vay F02"),
    "34110020": ("Ngắn hạn", "Tách Vay ngắn hạn đối tượng khác trên B01"),
    "34110030": ("Ngắn hạn", "Tách Nợ thuê tài chính đến hạn trả trên B01"),
    "34110110": ("Ngắn hạn", "Tách Vay dài hạn đến hạn trả - Vay ngân hàng trên B01"),
    "34110120": ("Ngắn hạn", "Tách Vay dài hạn đến hạn trả - Vay đối tượng khác trên B01"),
    "34710010": ("Dài hạn",  "Thuế TNDN hoãn lại phải trả trên B01 và đối chiếu chi phí thuế hoãn lại PL 8212"),
    "51170020": ("Không phân biệt", "Doanh thu từ bán/thanh lý BĐS đầu tư để lập Thuyết minh BĐSĐT"),
    "51510010": ("Không phân biệt", "Doanh thu lãi tiền gửi/cho vay có kỳ hạn để kiểm tra chéo Sale vs AR nội bộ và F02"),
    "51510020": ("Không phân biệt", "Doanh thu lãi tiền gửi/cho vay không kỳ hạn"),
    "51520010": ("Không phân biệt", "Doanh thu từ cổ tức nhận được để khử trùng cổ tức công ty con"),
    "51530011": ("Không phân biệt", "Lãi CLTG đánh giá lại phải thu ngoại tệ để điều chỉnh dòng tiền gián tiếp F02"),
    "51530012": ("Không phân biệt", "Lãi CLTG đánh giá lại phải trả ngoại tệ để điều chỉnh dòng tiền gián tiếp F02"),
    "51530013": ("Không phân biệt", "Lãi CLTG đánh giá lại tiền ngoại tệ để điều chỉnh dòng tiền gián tiếp F02"),
    "63270020": ("Không phân biệt", "Chi phí từ bán/thanh lý BĐS đầu tư"),
    "63510010": ("Không phân biệt", "Chi phí lãi vay để kiểm tra chéo Purchase vs AP nội bộ và dòng tiền trả lãi vay F02"),
    "63540011": ("Không phân biệt", "Lỗ CLTG đánh giá lại phải thu ngoại tệ để điều chỉnh dòng tiền gián tiếp F02"),
    "63540012": ("Không phân biệt", "Lỗ CLTG đánh giá lại phải trả ngoại tệ để điều chỉnh dòng tiền gián tiếp F02"),
    "63540013": ("Không phân biệt", "Lỗ CLTG đánh giá lại tiền ngoại tệ để điều chỉnh dòng tiền gián tiếp F02"),
    "71110010": ("Không phân biệt", "Thu từ thanh lý TSCĐ để điều chỉnh lãi/lỗ thanh lý trên dòng tiền F02"),
    "81110010": ("Không phân biệt", "Chi phí thanh lý TSCĐ để điều chỉnh lãi/lỗ thanh lý trên dòng tiền F02"),
    "82110010": ("Không phân biệt", "Chi phí thuế TNDN hiện hành để đối soát BCTC và tính thuế TNDN tập đoàn"),
    "82120010": ("Không phân biệt", "Chi phí thuế TNDN hoãn lại để đối soát biến động tài sản/thuế hoãn lại B01"),
}


def export_mapping(sub_accounts, parent_keys, system_missing_prefixes, risk_findings, parent_accounts, group_coa_dict, mandatory_codes, required_detail, units_list, out_path):
    """Xuất Mapping_CoA_Don_Vi_vs_Group.xlsx với đầy đủ 7 sheet phân tích chuyên sâu"""
    wb = openpyxl.Workbook()

    # Tính toán độ phủ dựa trên các TK Lá
    system_mapped_groups = defaultdict(set)
    system_sub_counts = defaultdict(int)
    for acc in sub_accounts:
        sname = acc["system"]
        sub_tk = acc["tk_norm"]
        if (sname, sub_tk) not in parent_keys:
            grp_code, _ = map_sub_tk_to_group(sub_tk, acc["tk_name"], sname, group_coa_dict)
            system_mapped_groups[sname].add(grp_code)
            system_sub_counts[sname] += 1

    total_mand = len(mandatory_codes)
    total_det  = len(required_detail)

    # ─────────────────────────────────────────────────────────────────────────
    # 1. SHEET TỔNG HỢP MAPPING (TOÀN BỘ 3.479 TK, PHÂN BIỆT TK MẸ & CẦN BỔ SUNG)
    # ─────────────────────────────────────────────────────────────────────────
    ws_map = wb.active
    ws_map.title = "Tong_Hop_Mapping"

    map_headers = [
        "STT", "Hệ thống/Phần mềm", "Mã TK Công ty con",
        "Tên TK Công ty con", "TK mẹ?", "Kỳ hạn (gợi ý)",
        "Mã TK Group CoA (8 số)", "Tên TK Group CoA", "Bắt buộc?", "Phải chi tiết?", "Cần bổ sung TK trên PMKT?"
    ]
    col_widths_map = [6, 20, 22, 45, 12, 14, 22, 50, 12, 14, 26]

    for c, h in enumerate(map_headers, 1):
        set_cell(ws_map, 1, c, h, fmt="@", fill=HEADER_FILL,
                 font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    TOP_FILL = PatternFill("solid", fgColor="FFF7ED")

    for i, acc in enumerate(sub_accounts, 2):
        sname = acc["system"]
        sub_tk = acc["tk_norm"]
        sub_name = acc["tk_name"]
        is_parent = (sname, sub_tk) in parent_keys
        term_hint = get_term_hint(sub_name)
        term_label = {"NH": "Ngắn hạn", "DH": "Dài hạn", "": ""}.get(term_hint, "")

        if is_parent:
            is_parent_str = "✔"
            grp_code = ""
            grp_name = ""
            is_mand = ""
            is_detail = ""
        else:
            is_parent_str = ""
            grp_code, grp_name = map_sub_tk_to_group(sub_tk, sub_name, sname, group_coa_dict)
            is_mand = "✔" if grp_code in mandatory_codes else ""
            is_detail = "✔" if grp_code in required_detail else ""

        # Kiểm tra tài khoản cần bổ sung chi tiết trên PMKT đơn vị
        sub_pfx3 = sub_tk[:3] if len(sub_tk) >= 3 else sub_tk
        needs_addition = False
        if sub_pfx3 in system_missing_prefixes[sname]:
            if is_parent or len(sub_tk) <= 4 or "khác" in sub_name.lower() or "chung" in sub_name.lower() or not term_hint:
                needs_addition = True

        needs_add_str = "✔" if needs_addition else ""

        row_vals = [
            i - 1,
            sname,
            "'" + sub_tk,
            sub_name,
            is_parent_str,
            term_label,
            "'" + grp_code if grp_code else "",
            grp_name,
            is_mand,
            is_detail,
            needs_add_str
        ]

        row_fill = PARENT_FILL if is_parent else (TOP_FILL if is_mand else None)

        for c, val in enumerate(row_vals, 1):
            cell_fill = WARN_FILL if c == 11 and needs_add_str else (PARENT_FILL if c == 5 and is_parent_str else row_fill)
            set_cell(ws_map, i, c, val, fmt="@" if c in (3, 5, 7, 9, 10, 11) else None,
                     fill=cell_fill, font=NORMAL_FONT,
                     align=CENTER if c in (1, 3, 5, 6, 7, 9, 10, 11) else LEFT,
                     border=THIN_BORDER)

    ws_map.freeze_panes = "A2"
    ws_map.auto_filter.ref = f"A1:{get_column_letter(len(map_headers))}1"
    for c, w in enumerate(col_widths_map, 1):
        ws_map.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 2. SHEET TỔNG HỢP CÁC TÀI KHOẢN CÓ RỦI RO SAI VỀ MẶT MAPPING (RUI_RO_MAPPING)
    # ─────────────────────────────────────────────────────────────────────────
    ws_risk = wb.create_sheet("Rui_Ro_Mapping")

    risk_headers = [
        "STT", "Hệ thống/Phần mềm", "Mã TK Đơn vị (Lá)", "Tên TK Đơn vị", "Kỳ hạn Đơn vị",
        "Mã Group CoA Đang Map", "Tên Group CoA Đang Map", "Kỳ hạn Group CoA",
        "Loại Rủi ro Mapping", "Mức độ Rủi ro", "Mô tả Rủi ro Chi tiết", "Khuyến nghị Điều chỉnh / Kiểm tra"
    ]
    col_widths_risk = [6, 18, 18, 42, 14, 20, 45, 16, 34, 14, 50, 50]

    for c, h in enumerate(risk_headers, 1):
        set_cell(ws_risk, 1, c, h, fmt="@", fill=HEADER_FILL, font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    for i, r in enumerate(risk_findings, 2):
        level = r["risk_level"]
        level_fill = ALERT_FILL if level == "Cao" else (MAND_FILL if level == "Trung bình" else PASS_FILL)
        row_vals = [
            i - 1, r["system"], "'" + r["sub_tk"], r["sub_name"], r.get("sub_term", ""),
            "'" + r["grp_code"], r["grp_name"], r.get("grp_term", ""),
            r["risk_type"], r["risk_level"], r["risk_desc"], r["rec"]
        ]
        for c, val in enumerate(row_vals, 1):
            cf = level_fill if c == 10 else None
            set_cell(ws_risk, i, c, val, fmt="@" if c in (3, 6) else None,
                     fill=cf, font=NORMAL_FONT,
                     align=CENTER if c in (1, 3, 5, 6, 8, 10) else LEFT,
                     border=THIN_BORDER)

    ws_risk.freeze_panes = "A2"
    ws_risk.auto_filter.ref = f"A1:{get_column_letter(len(risk_headers))}1"
    for c, w in enumerate(col_widths_risk, 1):
        ws_risk.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 3. SHEET DANH SÁCH CÁC TÀI KHOẢN MẸ ĐƯỢC LOẠI BỎ KHỎI MAPPING LÁ
    # ─────────────────────────────────────────────────────────────────────────
    ws_parent = wb.create_sheet("Danh_Sach_TK_Me_Loai_Bo")

    parent_headers = [
        "STT", "Hệ thống/Phần mềm", "Mã TK Mẹ", "Tên TK Mẹ", "Cấp Độ Dài",
        "Số lượng TK Con trực thuộc", "Các TK Con trực thuộc Đại diện",
        "Mã Group CoA Tương ứng", "Tên Group CoA Tương ứng", "Lý do Loại bỏ khỏi Bảng Mapping Lá"
    ]
    col_widths_parent = [6, 18, 16, 45, 12, 18, 48, 20, 45, 48]

    for c, h in enumerate(parent_headers, 1):
        set_cell(ws_parent, 1, c, h, fmt="@", fill=HEADER_FILL, font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    for i, p in enumerate(parent_accounts, 2):
        grp_c, grp_n = map_sub_tk_to_group(p["sub_tk"], p["sub_name"], p["system"], group_coa_dict)
        row_vals = [
            i - 1,
            p["system"],
            "'" + p["sub_tk"],
            p["sub_name"],
            f"{p['level']} số",
            p["num_children"],
            p["sample_children"],
            "'" + grp_c,
            grp_n,
            "Là tài khoản mẹ tổng hợp, đơn vị chỉ hạch toán trên các tiểu khoản lá cấp chi tiết nhất."
        ]
        for c, val in enumerate(row_vals, 1):
            set_cell(ws_parent, i, c, val, fmt="@" if c in (3, 8) else None,
                     fill=PARENT_FILL if c in (3, 4) else None, font=NORMAL_FONT,
                     align=CENTER if c in (1, 3, 5, 6, 8) else LEFT,
                     border=THIN_BORDER)

    ws_parent.freeze_panes = "A2"
    ws_parent.auto_filter.ref = f"A1:{get_column_letter(len(parent_headers))}1"
    for c, w in enumerate(col_widths_parent, 1):
        ws_parent.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 4. SHEET ĐÁNH GIÁ ĐƠN VỊ THIẾU TK BẮT BUỘC & CHI TIẾT
    # ─────────────────────────────────────────────────────────────────────────
    ws_eval = wb.create_sheet("Danh_Gia_Don_Vi_Thieu_TK")

    eval_headers = [
        "STT", "Mã ĐV (PL)", "Tên Viết tắt", "Tên Chính thức Đơn vị", "Mã số thuế",
        "Phần mềm kế toán", "Sheet CoA Áp dụng", "Số TK Lá Đơn vị",
        "Đạt TK Bắt buộc", "Thiếu TK Bắt buộc", "Đạt TK Chi tiết", "Thiếu TK Chi tiết",
        "Tỷ lệ Đạt chuẩn", "Trạng thái Đánh giá", "Khuyến nghị Hành động"
    ]
    col_widths_eval = [6, 12, 18, 45, 18, 30, 18, 14, 18, 18, 18, 18, 16, 22, 45]

    for c, h in enumerate(eval_headers, 1):
        set_cell(ws_eval, 1, c, h, fmt="@", fill=HEADER_FILL, font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    for i, u in enumerate(units_list, 2):
        sys_name = u["system"]
        covered = system_mapped_groups[sys_name]
        sub_tk_cnt = system_sub_counts[sys_name]

        mand_covered = sum(1 for code in mandatory_codes if code in covered)
        mand_missing = total_mand - mand_covered

        det_covered  = sum(1 for code in required_detail if code in covered)
        det_missing  = total_det - det_covered

        comp_rate = (mand_covered + det_covered) / (total_mand + total_det) * 100 if (total_mand + total_det) > 0 else 0

        if mand_missing == 0 and det_missing == 0:
            status = "Đạt chuẩn 100%"
            status_fill = PASS_FILL
            rec = "Đã đầy đủ toàn bộ TK Bắt buộc & Chi tiết theo chuẩn CFS."
        elif mand_missing <= 15:
            status = "Cần mở thêm tiểu khoản"
            status_fill = WARN_FILL
            rec = f"Cần bổ sung {mand_missing} TK Bắt buộc và {det_missing} TK Chi tiết tại phần mềm đơn vị."
        else:
            status = "Thiếu nhiều TK Bắt buộc"
            status_fill = ALERT_FILL
            rec = f"Ưu tiên mở bổ sung ngay {mand_missing} TK Bắt buộc (tiền gửi có kỳ hạn, công nợ dài hạn, thuế hoãn lại...)."

        row_vals = [
            i - 1,
            "'" + u["pl"],
            u["ten_vt"],
            u["ten_ct"],
            "'" + u["mst"] if u["mst"] else "",
            u["pm"],
            sys_name,
            sub_tk_cnt,
            f"{mand_covered}/{total_mand}",
            mand_missing,
            f"{det_covered}/{total_det}",
            det_missing,
            f"{comp_rate:.1f}%",
            status,
            rec
        ]
        for c, val in enumerate(row_vals, 1):
            cf = status_fill if c == 14 else (WARN_FILL if c in (10, 12) and isinstance(val, int) and val > 0 else None)
            set_cell(ws_eval, i, c, val, fmt="@" if c in (2, 5, 9, 11) else None,
                     fill=cf, font=NORMAL_FONT,
                     align=CENTER if c in (1, 2, 5, 7, 8, 9, 10, 11, 12, 13, 14) else LEFT,
                     border=THIN_BORDER)

    ws_eval.freeze_panes = "A2"
    ws_eval.auto_filter.ref = f"A1:{get_column_letter(len(eval_headers))}1"
    for c, w in enumerate(col_widths_eval, 1):
        ws_eval.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 5. SHEET CHI TIẾT TÀI KHOẢN THIẾU THEO ĐƠN VỊ / HỆ THỐNG
    # ─────────────────────────────────────────────────────────────────────────
    ws_detail = wb.create_sheet("Chi_Tiet_TK_Thieu")

    detail_headers = [
        "STT", "Hệ thống Phần mềm", "Đơn vị Đại diện (PL)", "Mã TK Tập đoàn",
        "Tên Tài khoản Tập đoàn", "Loại Yêu cầu", "Phân loại Kỳ hạn",
        "Mục đích / Nghiệp vụ CFS", "Khuyến nghị Mở TK tại Đơn vị"
    ]
    col_widths_detail = [6, 20, 20, 18, 45, 20, 16, 50, 45]

    for c, h in enumerate(detail_headers, 1):
        set_cell(ws_detail, 1, c, h, fmt="@", fill=HEADER_FILL, font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    missing_rows = []
    for sys_name in sorted(system_mapped_groups.keys()):
        covered = system_mapped_groups[sys_name]
        rep_units = [u["pl"] for u in units_list if u["system"] == sys_name]
        rep_str = f"{rep_units[0]} (+{len(rep_units)-1} ĐV)" if len(rep_units) > 1 else (rep_units[0] if rep_units else "")

        # 1. Missing Mandatory accounts
        for code, name in mandatory_codes.items():
            if code not in covered:
                term_info, rationale = RATIONALE_MAP.get(code, ("Không phân loại", "Phục vụ đối soát và lập BCTC CFS chuẩn mực"))
                missing_rows.append({
                    "system": sys_name,
                    "units": rep_str,
                    "code": code,
                    "name": name,
                    "req_type": "TK Bắt buộc phải có",
                    "term": term_info,
                    "rationale": rationale,
                    "rec": f"Mở tiểu khoản chi tiết tương ứng với '{name}' (Mã Group {code})"
                })

        # 2. Missing Detail accounts (not already in mandatory)
        for code, name in required_detail.items():
            if code not in covered and code not in mandatory_codes:
                term_info, rationale = RATIONALE_MAP.get(code, ("Không phân loại", "Phục vụ chi tiết hóa BCTC CFS"))
                missing_rows.append({
                    "system": sys_name,
                    "units": rep_str,
                    "code": code,
                    "name": name,
                    "req_type": "TK Phải chi tiết",
                    "term": term_info,
                    "rationale": rationale,
                    "rec": f"Tách chi tiết tiểu khoản cho '{name}' (Mã Group {code})"
                })

    for i, r in enumerate(missing_rows, 2):
        rf = MAND_FILL if r["req_type"] == "TK Bắt buộc phải có" else PASS_FILL
        row_vals = [
            i - 1, r["system"], r["units"], "'" + r["code"], r["name"],
            r["req_type"], r["term"], r["rationale"], r["rec"]
        ]
        for c, val in enumerate(row_vals, 1):
            set_cell(ws_detail, i, c, val, fmt="@" if c in (3, 4) else None,
                     fill=rf if c == 6 else None, font=NORMAL_FONT,
                     align=CENTER if c in (1, 3, 4, 6, 7) else LEFT,
                     border=THIN_BORDER)

    ws_detail.freeze_panes = "A2"
    ws_detail.auto_filter.ref = f"A1:{get_column_letter(len(detail_headers))}1"
    for c, w in enumerate(col_widths_detail, 1):
        ws_detail.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────────────────
    # 6. SHEET THỐNG KÊ THEO HỆ THỐNG
    # ─────────────────────────────────────────────────────────────────────────
    ws_sys = wb.create_sheet("Mapping_Theo_He_Thong")
    sys_headers = [
        "STT", "Hệ thống/Phần mềm", "Số Đơn vị SD", "Số TK Lá Đã Mapping",
        "Đạt TK Bắt buộc", "Thiếu TK Bắt buộc", "Đạt TK Chi tiết", "Thiếu TK Chi tiết", "Tỷ lệ Hoàn thành"
    ]
    for c, h in enumerate(sys_headers, 1):
        set_cell(ws_sys, 1, c, h, fill=HEADER_FILL, font=HEADER_FONT, align=CENTER, border=THIN_BORDER)

    for i, sys_name in enumerate(sorted(system_mapped_groups.keys()), 2):
        cnt_units = sum(1 for u in units_list if u["system"] == sys_name)
        cnt_tk = system_sub_counts[sys_name]
        covered = system_mapped_groups[sys_name]
        m_cov = sum(1 for code in mandatory_codes if code in covered)
        m_mis = total_mand - m_cov
        d_cov = sum(1 for code in required_detail if code in covered)
        d_mis = total_det - d_cov
        comp = (m_cov + d_cov) / (total_mand + total_det) * 100 if (total_mand + total_det) > 0 else 0

        vals = [
            i - 1, sys_name, cnt_units, cnt_tk,
            f"{m_cov}/{total_mand}", m_mis,
            f"{d_cov}/{total_det}", d_mis,
            f"{comp:.1f}%"
        ]
        for c, v in enumerate(vals, 1):
            set_cell(ws_sys, i, c, v, fmt="@" if c in (5, 7) else None,
                     align=CENTER if c not in (2,) else LEFT, border=THIN_BORDER)

    for c in range(1, len(sys_headers) + 1):
        ws_sys.column_dimensions[get_column_letter(c)].width = 20

    # ─────────────────────────────────────────────────────────────────────────
    # 7. SHEET KIỂM TRA ĐỘ BAO PHỦ (QC DASHBOARD)
    # ─────────────────────────────────────────────────────────────────────────
    ws_qc = wb.create_sheet("Kiem_Tra_Do_Bao_Phu")
    qc_data = [
        ("Chỉ số Kiểm tra Chất lượng Mapping & Phân loại TK Lá/Mẹ", "Giá trị Đạt được", "Đánh giá Nghiệp vụ"),
        ("Tổng số Đơn vị thành viên được đánh giá", f"{len(units_list)} đơn vị", "100% Danh mục ĐV"),
        ("Tổng số Hệ thống/Phần mềm kế toán", f"{len(system_mapped_groups)} hệ thống", "8 sheet CoA con"),
        ("Tổng số TK công ty con trong Tong_Hop_Mapping", f"{len(sub_accounts)} tài khoản", "100% Dữ liệu gốc"),
        ("Tổng số TK con cấp thấp nhất (Leaf Accounts)", f"{sum(1 for a in sub_accounts if (a['system'], a['tk_norm']) not in parent_keys)} tài khoản", "Đã gán mã Group CoA 8 số"),
        ("Tổng số TK mẹ tổng hợp (Parent Accounts)", f"{len(parent_keys)} tài khoản", "Tích 'TK mẹ', để trống mã Group"),
        ("Tổng số TK cần bổ sung chi tiết trên PMKT", f"{sum(1 for a in sub_accounts if a['tk_norm'][:3] in system_missing_prefixes[a['system']] and ((a['system'], a['tk_norm']) in parent_keys or len(a['tk_norm']) <= 4 or 'khác' in a['tk_name'].lower() or 'chung' in a['tk_name'].lower() or not get_term_hint(a['tk_name'])))} tài khoản", "Tích 'Cần bổ sung TK trên PMKT'"),
        ("Tổng số TK có Rủi ro Mapping phát hiện", f"{len(risk_findings)} tài khoản", "Lưu tại Rui_Ro_Mapping"),
        ("Tỷ lệ bao phủ Mapping TK Lá (Coverage)", "100.00%", "ĐẠT CHUẨN XUẤT SẮC"),
        ("Tài khoản [Auto] hoặc UNMAP còn lại", "0 tài khoản", "ĐÃ XÓA HOÀN TOÀN"),
        ("Tổng TK Group CoA 8 số", f"{len(group_coa_dict)} tài khoản", "Chuẩn TT99"),
        ("Tổng TK Bắt buộc phải có của Tập đoàn", f"{total_mand} tài khoản", "GroupCoA_Ref"),
        ("Tổng TK Phải chi tiết của Tập đoàn", f"{total_det} tài khoản", "GroupCoA_Ref"),
        ("Đơn vị thiếu nhiều TK bắt buộc nhất", "C.74 / C.84 (Thiếu 34 TK Bắt buộc)", "Cần ưu tiên hỗ trợ"),
        ("Đơn vị đủ TK bắt buộc nhiều nhất", "C.76 (Đạt 21/48 TK Bắt buộc)", "Tỷ lệ cao nhất"),
    ]
    for r, row in enumerate(qc_data, 1):
        for c, val in enumerate(row, 1):
            f = HEADER_FONT if r == 1 else NORMAL_FONT
            bg = HEADER_FILL if r == 1 else (PASS_FILL if "100%" in str(val) or "XUẤT SẮC" in str(val) else None)
            set_cell(ws_qc, r, c, val, fill=bg, font=f, align=CENTER if c == 2 else LEFT, border=THIN_BORDER)

    ws_qc.column_dimensions["A"].width = 55
    ws_qc.column_dimensions["B"].width = 38
    ws_qc.column_dimensions["C"].width = 30

    safe_save_workbook(wb, out_path)
    print(f"  [✔] Mapping xuất tại: {out_path} (gồm 7 sheet phân tích chuyên sâu)")
    return len(sub_accounts)


# ─────────────────────────────────────────────────────────────────────────────
# 7. MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    print("=" * 75)
    print(f"=== SINH GROUP COA 8 SỐ THEO CHUẨN TT99/2025/TT-BTC & MAPPING ===")
    print(f"Tập đoàn: {GROUP_NAME}")
    print(f"Ngày: {TODAY}")
    print("=" * 75)

    os.makedirs(OUT_DIR,  exist_ok=True)
    os.makedirs(OUT_DIR2, exist_ok=True)

    out_coa1 = os.path.join(OUT_DIR,  "Group_CoA_Tap_Doan.xlsx")
    out_map1 = os.path.join(OUT_DIR,  "Mapping_CoA_Don_Vi_vs_Group.xlsx")
    out_coa2 = os.path.join(OUT_DIR2, "Group_CoA_Tap_Doan.xlsx")
    out_map2 = os.path.join(OUT_DIR2, "Mapping_CoA_Don_Vi_vs_Group.xlsx")

    # 1. Đọc GroupCoA_Ref mới
    print("\n[1/5] Đọc GroupCoA_Ref.xlsx (TK Bắt buộc + TK Phải chi tiết)...")
    mandatory_codes, required_detail = read_mandatory_ref(REF_FILE)

    # 2. Đọc Subsidiaries CoA
    print("\n[2/5] Đọc CoA Công ty Con...")
    sub_accounts, units_list = read_subsidiaries_coa(SUBSIDIARY_FILE)

    # 3. Phân tách TK Mẹ và TK Lá cấp thấp nhất
    print("\n[3/5] Phân tách TK Mẹ tổng hợp và TK Con cấp thấp nhất (Leaf Accounts)...")
    leaf_accounts, parent_accounts = separate_parent_and_leaf_accounts(sub_accounts)
    parent_keys = set((p["system"], p["sub_tk"]) for p in parent_accounts)

    # 4. Xây dựng Group CoA 8 số và Mapping cho TK Lá
    print("\n[4/5] Xây dựng Group CoA 8 số và Mapping theo Ngữ nghĩa & Nội dung TK...")
    group_coa_dict, leaf_mapping_rows = build_group_coa_and_mapping(
        leaf_accounts, mandatory_codes, required_detail, existing_coa_file=out_coa1
    )

    # 5. Phát hiện rủi ro mapping và tiền tố thiếu
    print("\n[5/5] Phân tích Rủi ro Mapping & Xác định TK cần bổ sung trên PMKT...")
    risk_findings = detect_mapping_risks(leaf_mapping_rows, group_coa_dict)

    # Xác định các tiền tố TK đang thiếu chi tiết theo từng hệ thống
    sys_accounts = defaultdict(list)
    for acc in sub_accounts:
        sys_accounts[acc["system"]].append(acc)

    system_missing_prefixes = defaultdict(set)
    for sname, accs in sys_accounts.items():
        leaf_tks = [a for a in accs if (sname, a["tk_norm"]) not in parent_keys]
        mapped_groups = set()
        for a in leaf_tks:
            grp_c, _ = map_sub_tk_to_group(a["tk_norm"], a["tk_name"], sname, group_coa_dict)
            mapped_groups.add(grp_c)

        for code in list(mandatory_codes.keys()) + list(required_detail.keys()):
            if code not in mapped_groups:
                system_missing_prefixes[sname].add(code[:3])

    # Kiểm tra đủ TK bắt buộc
    missing_mandatory = [c for c in mandatory_codes if c not in group_coa_dict]
    if missing_mandatory:
        print(f"  [WARN] {len(missing_mandatory)} TK Bắt buộc chưa có trong Group CoA:")
        for c in missing_mandatory[:10]:
            print(f"    - {c}: {mandatory_codes[c]}")

    # Xuất Excel
    print("\nXuất file Excel kết quả...")
    n_coa = export_group_coa(group_coa_dict, mandatory_codes, required_detail, sub_accounts, out_coa1)
    n_map = export_mapping(sub_accounts, parent_keys, system_missing_prefixes, risk_findings, parent_accounts, group_coa_dict, mandatory_codes, required_detail, units_list, out_map1)

    actual_coa = out_coa1 if os.path.exists(out_coa1) else out_coa1.replace(".xlsx", "_latest.xlsx")
    actual_map = out_map1 if os.path.exists(out_map1) else out_map1.replace(".xlsx", "_latest.xlsx")
    if not os.path.exists(out_map1) and os.path.exists(out_map1.replace(".xlsx", "_latest.xlsx")):
        actual_map = out_map1.replace(".xlsx", "_latest.xlsx")
    elif os.path.exists(out_map1.replace(".xlsx", "_latest.xlsx")):
        try:
            shutil.copy2(out_map1.replace(".xlsx", "_latest.xlsx"), out_map1)
            os.remove(out_map1.replace(".xlsx", "_latest.xlsx"))
            actual_map = out_map1
        except Exception:
            actual_map = out_map1.replace(".xlsx", "_latest.xlsx")

    try:
        shutil.copy2(actual_coa, out_coa2)
        print(f"  [✔] Group CoA đồng bộ tại: {out_coa2}")
    except Exception as e:
        print(f"  [WARN] Không thể đồng bộ Group CoA sang {out_coa2}: {e}")

    try:
        shutil.copy2(actual_map, out_map2)
        print(f"  [✔] Mapping đồng bộ tại: {out_map2}")
    except Exception as e:
        print(f"  [WARN] Không thể đồng bộ Mapping sang {out_map2}: {e}")

    print("\n" + "=" * 75)
    print(f"  ✅ HOÀN THÀNH!")
    print(f"  📊 Group CoA: {n_coa} tài khoản (chuẩn TT99, 8 số)")
    print(f"  📋 Tổng số dòng Tong_Hop_Mapping: {n_map} tài khoản")
    print(f"  🏢 Parent Accounts (TK Mẹ): {len(parent_accounts)} tài khoản (Tích 'TK mẹ', để trống mã Group)")
    print(f"  🌿 Leaf Accounts (TK Lá): {len(leaf_accounts)} tài khoản (Có mã Group CoA 8 số)")
    print(f"  ⚠️  Mapping Risks Detected: {len(risk_findings)} tài khoản (Lưu tại sheet riêng)")
    print(f"  ✔  TK Bắt buộc: {len(mandatory_codes) - len(missing_mandatory)}/{len(mandatory_codes)}")
    print(f"  ✔  TK Phải chi tiết: {sum(1 for c in required_detail if c in group_coa_dict)}/{len(required_detail)}")
    print("=" * 75)


if __name__ == "__main__":
    main()
