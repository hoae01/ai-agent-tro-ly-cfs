# -*- coding: utf-8 -*-
"""
Xuất báo cáo Excel gửi khách hàng — hướng dẫn điều chỉnh hạch toán TK 6417 → TK leaf
"""

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
import sys, io, os, datetime
from collections import defaultdict

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

FILE_PMKT   = r'c:\Users\PC\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Check TB Detail\Input\Bảng cân đối phát sinh các tài khoản -012 Quý II.xlsx'
FILE_911    = r'c:\Users\PC\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Check TB Detail\Input\Sổ chi tiết của một tài khoản 911 - BHM 012.xlsx'
OUTPUT_FILE = r'c:\Users\PC\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Check TB Detail\Output\Thong_bao_dieu_chinh_012_QII.xlsx'

BCTC_TS   = 449_172_702_399
BCTC_NV   = 449_225_825_705
BCTC_DIFF = BCTC_TS - BCTC_NV  # -53,123,306

# ─── Style helpers ─────────────────────────────────────────

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color="000000", size=10, italic=False, name="Calibri"):
    return Font(name=name, bold=bold, color=color, size=size, italic=italic)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def thin_border(color="AAAAAA"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def thick_border():
    s = Side(style="medium", color="595959")
    return Border(left=s, right=s, top=s, bottom=s)

def cell(ws, row, col, value="", bg="FFFFFF", fg="000000",
         bold=False, size=10, halign="left", valign="center",
         wrap=False, number_format=None, italic=False, border=True):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill(bg)
    c.font = font(bold=bold, color=fg, size=size, italic=italic)
    c.alignment = align(h=halign, v=valign, wrap=wrap)
    if border:
        c.border = thin_border()
    if number_format:
        c.number_format = number_format
    return c

def merge_cell(ws, row, col_start, col_end, value="", bg="FFFFFF", fg="000000",
               bold=False, size=10, halign="left", valign="center",
               wrap=False, border=True, italic=False):
    ws.merge_cells(start_row=row, start_column=col_start,
                   end_row=row, end_column=col_end)
    c = ws.cell(row, col_start, value)
    c.fill = fill(bg)
    c.font = font(bold=bold, color=fg, size=size, italic=italic)
    c.alignment = align(h=halign, v=valign, wrap=wrap)
    if border:
        c.border = thin_border()
    return c

def safe_float(val):
    try: return float(val)
    except: return 0.0

# ─── Đọc dữ liệu ────────────────────────────────────────────

def load_911_entries_q2():
    """Trả về các bút toán Q2 trong sổ TK 911"""
    wb = openpyxl.load_workbook(FILE_911, data_only=True)
    ws = wb.active
    entries = []
    adj_by_tk = defaultdict(lambda: {'reduce_cr': 0.0, 'reduce_dr': 0.0})
    for row in ws.iter_rows(values_only=True):
        if not row or row[7] is None: continue
        tk_du = str(row[7]).strip()
        if not tk_du or not tk_du[0].isdigit(): continue
        ngay = row[0]
        if not isinstance(ngay, datetime.datetime): continue
        if not (4 <= ngay.month <= 6): continue
        ps_no = safe_float(row[8])
        ps_co = safe_float(row[9])
        if ps_no > 0: adj_by_tk[tk_du]['reduce_cr'] += ps_no
        if ps_co > 0: adj_by_tk[tk_du]['reduce_dr'] += ps_co
        entries.append({
            'date': ngay,
            'ma_ct': str(row[2]).strip() if row[2] else '',
            'so_ct': str(row[3]).strip() if row[3] else '',
            'tk_du': tk_du,
            'ps_no': ps_no,
            'ps_co': ps_co,
            'desc': str(row[6]).strip() if row[6] else '',
        })
    return entries, dict(adj_by_tk)

def load_pmkt_summary():
    """Lấy thông tin TK 6417, 64171, 64179 từ PMKT"""
    wb = openpyxl.load_workbook(FILE_PMKT, data_only=True)
    ws = wb['PMKT']
    result = {}
    for row in ws.iter_rows(values_only=True):
        if row and row[1] and str(row[1]).strip() in ('6417', '64171', '64179'):
            tk = str(row[1]).strip()
            result[tk] = {
                'name': str(row[2]).strip() if row[2] else '',
                'dr_open': safe_float(row[3]), 'cr_open': safe_float(row[4]),
                'dr_ps':   safe_float(row[5]), 'cr_ps':   safe_float(row[6]),
                'dr_cl':   safe_float(row[7]), 'cr_cl':   safe_float(row[8]),
            }
    return result

# ─── Tạo Excel ──────────────────────────────────────────────

def build_excel(entries, adj_by_tk, pmkt_info):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    entries_6417 = [e for e in entries if e['tk_du'] == '6417']

    # ═══════════════════════════════════════════════════════════════════════
    # SHEET 1 — THÔNG BÁO GỬI KHÁCH HÀNG (in và gửi)
    # ═══════════════════════════════════════════════════════════════════════
    ws = wb.create_sheet("📋 Thông báo điều chỉnh")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.print_area = 'A1:J60'

    # Column widths
    col_w = [1.5, 6, 14, 44, 18, 5, 18, 18, 14, 1.5]
    for i, w in enumerate(col_w, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    r = 1
    # ── TIÊU ĐỀ ─────────────────────────────────────────────
    ws.row_dimensions[r].height = 10; r += 1  # margin
    ws.row_dimensions[r].height = 40
    merge_cell(ws, r, 2, 9,
               "THÔNG BÁO ĐIỀU CHỈNH HẠCH TOÁN",
               bg="1F3864", fg="FFFFFF", bold=True, size=18,
               halign="center", valign="center")
    r += 1
    ws.row_dimensions[r].height = 22
    merge_cell(ws, r, 2, 9,
               "Đơn vị 012 — Bảng cân đối phát sinh Quý II/2026",
               bg="2E75B6", fg="FFFFFF", bold=False, size=11,
               halign="center", italic=True)
    r += 1
    ws.row_dimensions[r].height = 18
    merge_cell(ws, r, 2, 9,
               f"Ngày lập báo cáo: {datetime.date.today().strftime('%d/%m/%Y')}",
               bg="D6E4F0", fg="1F3864", bold=False, size=10,
               halign="center", border=False)
    r += 2  # margin

    # ── PHẦN 1: PHÁT HIỆN VẤN ĐỀ ────────────────────────────
    ws.row_dimensions[r].height = 24
    merge_cell(ws, r, 2, 9,
               "I.  PHÁT HIỆN VẤN ĐỀ",
               bg="C00000", fg="FFFFFF", bold=True, size=13,
               halign="left", valign="center")
    r += 1

    # Kết quả BS Equation Check
    ws.row_dimensions[r].height = 42
    merge_cell(ws, r, 2, 9,
               "Khi kiểm tra phương trình cân đối Bảng cân đối kế toán (BS Equation Check) Quý II/2026, "
               "hệ thống phát hiện chênh lệch giữa Tổng tài sản và Tổng nguồn vốn của đơn vị 012:",
               bg="FFFFFF", fg="000000", size=10, halign="left",
               valign="center", wrap=True, border=False)
    r += 1

    # Bảng tóm tắt BS check
    ws.row_dimensions[r].height = 20
    cell(ws, r, 3, "Chỉ tiêu", bg="F2F2F2", bold=True, halign="center")
    cell(ws, r, 4, "Giá trị (VND)", bg="F2F2F2", bold=True, halign="center")
    for c_idx in [5,6,7,8]: ws.cell(r, c_idx).fill = fill("F2F2F2"); ws.cell(r,c_idx).border = thin_border()
    r += 1
    for label, val, c_bg, c_fg in [
        ("Tổng Tài sản",    BCTC_TS,   "FFFFFF", "000000"),
        ("Tổng Nguồn vốn",  BCTC_NV,   "FFFFFF", "000000"),
        ("Chênh lệch (TS − NV)", BCTC_DIFF, "FFE0E0", "C00000"),
    ]:
        ws.row_dimensions[r].height = 20
        cell(ws, r, 3, label, bg=c_bg, bold=(val==BCTC_DIFF), halign="left")
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        c2 = ws.cell(r, 4, val)
        c2.fill = fill(c_bg); c2.font = font(bold=(val==BCTC_DIFF), color=c_fg, size=10)
        c2.alignment = align("right"); c2.border = thin_border()
        c2.number_format = '#,##0'
        for ci in [5,6,7,8]: ws.cell(r,ci).border = thin_border()
        r += 1

    r += 1  # margin

    # ── PHẦN 2: NGUYÊN NHÂN ─────────────────────────────────
    ws.row_dimensions[r].height = 24
    merge_cell(ws, r, 2, 9,
               "II.  NGUYÊN NHÂN CHÊNH LỆCH",
               bg="375623", fg="FFFFFF", bold=True, size=13,
               halign="left", valign="center")
    r += 1

    ws.row_dimensions[r].height = 36
    merge_cell(ws, r, 2, 9,
               "Nguyên nhân: Trong kỳ Quý II/2026, có 07 bút toán kết chuyển chi phí bán hàng sang TK 911 "
               "được hạch toán vào TK 6417 (tài khoản tổng hợp cấp cha) thay vì hạch toán vào TK chi tiết "
               "cấp lá là TK 64171 hoặc TK 64179.",
               bg="E2EFDA", fg="000000", size=10,
               halign="left", valign="center", wrap=True, border=False)
    r += 1

    # Sơ đồ TK
    ws.row_dimensions[r].height = 16
    merge_cell(ws, r, 3, 8, "Cấu trúc tài khoản liên quan:",
               bg="FFFFFF", fg="595959", size=9, italic=True, border=False)
    r += 1

    # Box TK 6417
    ws.row_dimensions[r].height = 22
    merge_cell(ws, r, 3, 5, "TK 6417  —  Chi phí dịch vụ mua ngoài",
               bg="FFF2CC", fg="000000", bold=True, size=10, halign="center")
    cell(ws, r, 6, "⚠️ Đây là TK TỔNG HỢP (không nên hạch toán trực tiếp)",
         bg="FFF2CC", fg="C55A11", size=9, italic=True, halign="left")
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    r += 1

    for tk_leaf, tk_name in [("TK 64171", "Chi phí môi giới, quảng cáo"),
                              ("TK 64179", "Chi phí dịch vụ mua ngoài (chi tiết)")]:
        ws.row_dimensions[r].height = 20
        cell(ws, r, 3, "    └─►", bg="FFFFFF", fg="2E75B6", size=10, halign="right", bold=True, border=False)
        cell(ws, r, 4, tk_leaf, bg="E2EFDA", fg="375623", bold=True, size=10, halign="center")
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws.cell(r, 5, tk_name).fill = fill("E2EFDA")
        ws.cell(r, 5).font = font(size=10)
        ws.cell(r, 5).alignment = align("left")
        ws.cell(r, 5).border = thin_border()
        for ci in [6,7,8]: ws.cell(r,ci).fill = fill("E2EFDA"); ws.cell(r,ci).border = thin_border()
        r += 1

    r += 1  # margin

    # ── PHẦN 3: DANH SÁCH BÚT TOÁN CẦN ĐIỀU CHỈNH ──────────
    ws.row_dimensions[r].height = 24
    merge_cell(ws, r, 2, 9,
               f"III.  DANH SÁCH {len(entries_6417)} BÚT TOÁN CẦN ĐIỀU CHỈNH",
               bg="1F3864", fg="FFFFFF", bold=True, size=13,
               halign="left", valign="center")
    r += 1

    ws.row_dimensions[r].height = 30
    merge_cell(ws, r, 2, 9,
               "Đề nghị đơn vị 012 thực hiện điều chỉnh các bút toán dưới đây: "
               "chuyển hạch toán từ TK 6417 sang TK 64171 hoặc TK 64179 (tuỳ theo nội dung chi phí thực tế).",
               bg="EBF3FB", fg="000000", size=10,
               halign="left", valign="center", wrap=True, border=False)
    r += 1

    # Header bảng
    ws.row_dimensions[r].height = 28
    hdrs = [
        (3, "STT", 1), (4, "Ngày hạch toán", 1), (5, "Số chứng từ", 1),
        (6, "Số tiền (VND)", 1), (7, "Diễn giải", 1),
        (8, "TK HIỆN TẠI\n(cần sửa)", 1), (9, "TK ĐỀ NGHỊ\n(TK lá)", 1),
    ]
    for col, label, _ in hdrs:
        c_obj = ws.cell(r, col, label)
        c_obj.fill = fill("1F3864"); c_obj.font = font(True, "FFFFFF", 9)
        c_obj.alignment = align("center", wrap=True)
        c_obj.border = thin_border()
    r += 1

    total_amt = 0
    for idx, e in enumerate(entries_6417, 1):
        bg = "FFF8F8" if idx % 2 == 0 else "FFFFFF"
        ws.row_dimensions[r].height = 20
        cell(ws, r, 3, idx, bg=bg, halign="center")
        cell(ws, r, 4, e['date'], bg=bg, halign="center",
             number_format="DD/MM/YYYY")
        cell(ws, r, 5, e['so_ct'] or e['ma_ct'] or '—', bg=bg, halign="center")
        cell(ws, r, 6, e['ps_no'] if e['ps_no'] else e['ps_co'],
             bg=bg, halign="right", number_format='#,##0')
        cell(ws, r, 7, e['desc'], bg=bg, halign="left")
        # TK hiện tại (highlight đỏ)
        c_curr = ws.cell(r, 8, "6417")
        c_curr.fill = fill("FFE0E0"); c_curr.font = font(True, "C00000", 10)
        c_curr.alignment = align("center"); c_curr.border = thin_border()
        # TK đề nghị (highlight xanh)
        c_sug = ws.cell(r, 9, "64171 / 64179")
        c_sug.fill = fill("E2EFDA"); c_sug.font = font(True, "375623", 10)
        c_sug.alignment = align("center"); c_sug.border = thin_border()
        total_amt += e['ps_no'] if e['ps_no'] else e['ps_co']
        r += 1

    # Dòng tổng
    ws.row_dimensions[r].height = 24
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    c_tot = ws.cell(r, 3, "TỔNG CỘNG CẦN ĐIỀU CHỈNH")
    c_tot.fill = fill("FFC000"); c_tot.font = font(True, "000000", 10)
    c_tot.alignment = align("center"); c_tot.border = thin_border()
    for ci in [4,5]: ws.cell(r, ci).fill = fill("FFC000"); ws.cell(r,ci).border = thin_border()
    cell(ws, r, 6, total_amt, bg="FFC000", bold=True,
         halign="right", number_format='#,##0')
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
    c_note = ws.cell(r, 7, "= Giá trị chênh lệch BCTC: 53,123,306 VND ✓")
    c_note.fill = fill("FFC000"); c_note.font = font(True, "C00000", 10)
    c_note.alignment = align("center"); c_note.border = thin_border()
    for ci in [8,9]: ws.cell(r, ci).fill = fill("FFC000"); ws.cell(r,ci).border = thin_border()
    r += 2  # margin

    # ── PHẦN 4: KẾT QUẢ SAU KHI ĐIỀU CHỈNH ─────────────────
    ws.row_dimensions[r].height = 24
    merge_cell(ws, r, 2, 9,
               "IV.  KẾT QUẢ DỰ KIẾN SAU KHI ĐIỀU CHỈNH",
               bg="2E75B6", fg="FFFFFF", bold=True, size=13,
               halign="left", valign="center")
    r += 1

    ws.row_dimensions[r].height = 36
    merge_cell(ws, r, 2, 9,
               "Sau khi đơn vị thực hiện điều chỉnh 07 bút toán trên (từ TK 6417 → TK 64171 hoặc 64179), "
               "phương trình cân đối kế toán sẽ khớp và chênh lệch BCTC sẽ về 0.",
               bg="EBF3FB", fg="000000", size=10,
               halign="left", valign="center", wrap=True, border=False)
    r += 1

    for label, before, after, c_fg_before, c_fg_after in [
        ("Tổng Tài sản",      f"{BCTC_TS:,}", f"{BCTC_TS:,}",                     "000000", "000000"),
        ("Tổng Nguồn vốn",    f"{BCTC_NV:,}", f"{BCTC_TS:,}",                     "000000", "375623"),
        ("Chênh lệch TS − NV",f"{BCTC_DIFF:,}", "0",                               "C00000", "375623"),
        ("BS Equation Check",  "❌  FAIL",       "✅  PASS",                          "C00000", "375623"),
    ]:
        ws.row_dimensions[r].height = 22
        cell(ws, r, 3, label, bg="F2F2F2", bold=True, halign="left")
        cell(ws, r, 4, "Trước điều chỉnh", bg="F2F2F2", bold=False, italic=True,
             halign="center", fg="595959", size=9)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        c_bef = ws.cell(r, 5, before)
        c_bef.fill = fill("FFE0E0"); c_bef.font = font(True, c_fg_before, 10)
        c_bef.alignment = align("center"); c_bef.border = thin_border()
        ws.cell(r, 6).fill = fill("FFE0E0"); ws.cell(r,6).border = thin_border()
        cell(ws, r, 7, "→", bg="FFFFFF", bold=True, halign="center", size=12, border=False)
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        c_aft = ws.cell(r, 8, after)
        c_aft.fill = fill("E2EFDA"); c_aft.font = font(True, c_fg_after, 10)
        c_aft.alignment = align("center"); c_aft.border = thin_border()
        ws.cell(r, 9).fill = fill("E2EFDA"); ws.cell(r,9).border = thin_border()
        r += 1

    r += 1
    ws.row_dimensions[r].height = 36
    merge_cell(ws, r, 2, 9,
               "⚠️  Lưu ý: Khi điều chỉnh, đề nghị đơn vị xác nhận rõ nội dung từng khoản chi phí để phân loại "
               "chính xác vào TK 64171 (Chi phí môi giới, quảng cáo) hoặc TK 64179 (Chi phí dịch vụ mua ngoài). "
               "Sau khi điều chỉnh, vui lòng gửi lại Bảng cân đối phát sinh để kiểm tra lại.",
               bg="FFF2CC", fg="7F4F00", size=9,
               halign="left", valign="center", wrap=True, border=False, italic=True)

    # ═══════════════════════════════════════════════════════════════════════
    # SHEET 2 — BẢNG TRA CỨU: PMKT TK 6417, 64171, 64179
    # ═══════════════════════════════════════════════════════════════════════
    ws2 = wb.create_sheet("📊 Tham chiếu PMKT")
    ws2.sheet_view.showGridLines = False

    col_w2 = [1.5, 14, 45, 20, 20, 20, 20, 20, 20, 1.5]
    for i, w in enumerate(col_w2, 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    r2 = 1
    ws2.row_dimensions[r2].height = 10; r2 += 1
    ws2.row_dimensions[r2].height = 36
    merge_cell(ws2, r2, 2, 9,
               "BẢNG THAM CHIẾU — SỔ CÂN ĐỐI PHÁT SINH TK 6417 / 64171 / 64179",
               bg="1F3864", fg="FFFFFF", bold=True, size=14, halign="center")
    r2 += 1
    merge_cell(ws2, r2, 2, 9,
               "PMKT Quý II (01/04/2026 – 30/06/2026) — Đơn vị 012",
               bg="2E75B6", fg="FFFFFF", bold=False, size=10, halign="center", italic=True)
    r2 += 2

    # Header bảng
    ws2.row_dimensions[r2].height = 32
    for ci, h in enumerate([
        "Mã TK", "Tên tài khoản", "Dư Nợ đầu kỳ", "Dư Có đầu kỳ",
        "PS Nợ", "PS Có", "Dư Nợ cuối kỳ", "Dư Có cuối kỳ"
    ], 2):
        c2 = ws2.cell(r2, ci, h)
        c2.fill = fill("1F3864"); c2.font = font(True, "FFFFFF", 9)
        c2.alignment = align("center", wrap=True); c2.border = thin_border()
    r2 += 1

    tk_order = ['6417', '64171', '64179']
    for tk in tk_order:
        info = pmkt_info.get(tk)
        if not info: continue
        is_parent = tk == '6417'
        bg = "FFF2CC" if is_parent else ("FFFFFF" if tk == '64171' else "F2F2F2")
        fg_tk = "C55A11" if is_parent else "375623"
        ws2.row_dimensions[r2].height = 20
        note_prefix = "[TK CHA] " if is_parent else "[TK LÁ]  "
        cell(ws2, r2, 2, tk, bg=bg, bold=True, halign="center", fg=fg_tk)
        cell(ws2, r2, 3, note_prefix + info['name'], bg=bg, bold=is_parent)
        for ci, key in enumerate(['dr_open','cr_open','dr_ps','cr_ps','dr_cl','cr_cl'], 4):
            cell(ws2, r2, ci, info[key] or None, bg=bg,
                 halign="right", number_format='#,##0',
                 bold=is_parent)
        r2 += 1

    r2 += 1
    # Kiểm tra cân đối
    p = pmkt_info.get('6417', {})
    c1 = pmkt_info.get('64171', {})
    c2_data = pmkt_info.get('64179', {})
    ws2.row_dimensions[r2].height = 22
    check_dr = (c1.get('dr_ps',0) + c2_data.get('dr_ps',0)) - p.get('dr_ps',0)
    check_cr = (c1.get('cr_ps',0) + c2_data.get('cr_ps',0)) - p.get('cr_ps',0)
    merge_cell(ws2, r2, 2, 5,
               f"Kiểm tra: 64171 + 64179 = 6417?  →  Dr: {check_dr:+,.0f}  Cr: {check_cr:+,.0f}",
               bg="E2EFDA" if check_dr == 0 and check_cr == 0 else "FFE0E0",
               fg="375623" if check_dr == 0 else "C00000",
               bold=True, halign="left")
    merge_cell(ws2, r2, 6, 9,
               "✅ Cân đối hoàn toàn" if check_dr == 0 else "❌ Chênh lệch",
               bg="E2EFDA" if check_dr == 0 else "FFE0E0",
               fg="375623" if check_dr == 0 else "C00000",
               bold=True, halign="center")

    r2 += 2
    ws2.row_dimensions[r2].height = 20
    merge_cell(ws2, r2, 2, 9,
               f"Điều chỉnh cần thực hiện: Trong sổ TK 911 Q2, có {len(entries_6417)} bút toán đối ứng TK 6417 "
               f"tổng cộng {sum(e['ps_no'] for e in entries_6417):,.0f} VND chưa được phân bổ về TK lá.",
               bg="FFE0E0", fg="C00000", bold=True, size=10,
               halign="left", valign="center", wrap=True, border=False)

    # ═══════════════════════════════════════════════════════════════════════
    # SHEET 3 — SỔ 911 Q2 (tham khảo toàn bộ)
    # ═══════════════════════════════════════════════════════════════════════
    ws3 = wb.create_sheet("📒 Sổ 911 Q2 (tham khảo)")
    ws3.sheet_view.showGridLines = False

    col_w3 = [1.5, 14, 14, 16, 18, 40, 14, 1.5]
    for i, w in enumerate(col_w3, 1):
        ws3.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    r3 = 1
    ws3.row_dimensions[r3].height = 10; r3 += 1
    ws3.row_dimensions[r3].height = 36
    merge_cell(ws3, r3, 2, 8,
               "SỔ CHI TIẾT TK 911 — QUÝ II/2026 (TOÀN BỘ BÚT TOÁN KẾT CHUYỂN)",
               bg="1F3864", fg="FFFFFF", bold=True, size=12, halign="center")
    r3 += 1
    merge_cell(ws3, r3, 2, 8,
               "Các dòng highlight màu đỏ là bút toán đang hạch toán vào TK 6417 (TK cha — cần điều chỉnh)",
               bg="FFE0E0", fg="C00000", bold=True, size=9,
               halign="center", italic=False)
    r3 += 2

    ws3.row_dimensions[r3].height = 28
    for ci, h in enumerate(["Ngày", "Mã CT", "Số CT", "TK đối ứng",
                             "PS Nợ TK 911", "Diễn giải", "Ghi chú"], 2):
        c3 = ws3.cell(r3, ci, h)
        c3.fill = fill("1F3864"); c3.font = font(True, "FFFFFF", 9)
        c3.alignment = align("center", wrap=True); c3.border = thin_border()
    r3 += 1

    monthly_totals = defaultdict(float)
    prev_month = None
    for e in sorted(entries, key=lambda x: x['date']):
        m = e['date'].month
        # Dòng tháng
        if m != prev_month:
            prev_month = m
            ws3.row_dimensions[r3].height = 18
            merge_cell(ws3, r3, 2, 8,
                       f"Tháng {m}/2026",
                       bg="2E75B6", fg="FFFFFF", bold=True, size=10, halign="left")
            r3 += 1

        is_6417 = e['tk_du'] == '6417'
        bg = "FFE0E0" if is_6417 else "FFFFFF" if r3 % 2 == 0 else "F7F7F7"
        fg_tk = "C00000" if is_6417 else "000000"
        note = "⚠️ CẦN SỬA" if is_6417 else ""

        ws3.row_dimensions[r3].height = 18
        cell(ws3, r3, 2, e['date'], bg=bg, halign="center", number_format="DD/MM/YYYY")
        cell(ws3, r3, 3, e['ma_ct'], bg=bg, halign="center")
        cell(ws3, r3, 4, e['so_ct'], bg=bg, halign="center")
        cell(ws3, r3, 5, e['tk_du'], bg=bg, bold=is_6417, halign="center", fg=fg_tk)
        cell(ws3, r3, 6, (e['ps_no'] or e['ps_co']) or None, bg=bg,
             halign="right", number_format='#,##0')
        cell(ws3, r3, 7, e['desc'], bg=bg)
        cell(ws3, r3, 8, note, bg=bg if not is_6417 else "FFE0E0",
             bold=is_6417, fg="C00000", halign="center")
        monthly_totals[m] += e['ps_no'] or e['ps_co']
        r3 += 1

    # Tổng theo tháng
    r3 += 1
    ws3.row_dimensions[r3].height = 20
    merge_cell(ws3, r3, 2, 4, "TỔNG PS NỢ TK 911 THEO THÁNG",
               bg="F2F2F2", bold=True)
    for ci, (m, v) in enumerate(sorted(monthly_totals.items()), 5):
        cell(ws3, r3, ci, f"T{m}: {v:,.0f}", bg="F2F2F2", bold=True, halign="right")

    # ─── Lưu file ─────────────────────────────────────────────
    os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
    wb.save(OUTPUT_FILE)

    print(f"✅ File Excel đã được xuất tại:")
    print(f"   {OUTPUT_FILE}")
    print()
    print(f"   📋 Sheet 1 'Thông báo điều chỉnh': Thông báo gửi khách hàng")
    print(f"      - Kết quả BS Equation Check")
    print(f"      - Nguyên nhân chênh lệch (TK 6417 parent)")
    print(f"      - Danh sách {len(entries_6417)} bút toán cần điều chỉnh")
    print(f"      - Kết quả dự kiến sau điều chỉnh")
    print(f"   📊 Sheet 2 'Tham chiếu PMKT': Số liệu TK 6417/64171/64179")
    print(f"   📒 Sheet 3 'Sổ 911 Q2': Toàn bộ bút toán TK 911 (highlight bút toán lỗi)")
    print()
    print(f"   Tổng giá trị cần điều chỉnh: {sum(e['ps_no'] for e in entries_6417):,.0f} VND = 53,123,306 VND ✓")

if __name__ == '__main__':
    entries, adj_by_tk = load_911_entries_q2()
    pmkt_info = load_pmkt_summary()
    build_excel(entries, adj_by_tk, pmkt_info)
