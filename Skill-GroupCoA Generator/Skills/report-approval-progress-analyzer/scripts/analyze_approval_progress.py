#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Script phân tích tiến độ phê duyệt Báo cáo tài chính và Thuyết minh từ file Result.xlsx.
Cấu trúc báo cáo HTML rút gọn chuyên nghiệp:
- Phần 1: Tin nhắn gửi Tập đoàn (Sao chép nhanh)
- Phần 2: Thống kê Tiến độ Phê duyệt Các Đơn vị Đơn lẻ (Kèm Chức năng Xuất Excel & Ảnh bảng Copy/Tải nhanh)
- Phần 3: Thống kê Tiến độ Phê duyệt Các Bộ Sổ Hợp Nhất (.CS) (Kèm Chức năng Xuất Excel & Ảnh bảng Copy/Tải nhanh)
"""

import os
import sys
import argparse
import shutil
from datetime import datetime
import openpyxl
import base64
import html as html_lib
from PIL import Image, ImageDraw, ImageFont

def parse_args():
    parser = argparse.ArgumentParser(description="Phân tích tiến độ phê duyệt BCTC & Thuyết minh từ Result.xlsx")
    parser.add_argument("--project", type=str, default="OAG", help="Mã dự án (vd: OAG, BCons, VIMC)")
    parser.add_argument("--input", type=str, default=None, help="Đường dẫn tới file Result.xlsx (tùy chọn)")
    parser.add_argument("--output-dir", type=str, default=None, help="Thư mục đầu ra (tùy chọn)")
    parser.add_argument("--deadline", type=str, default=None, help="Thời hạn phê duyệt (vd: 16/10/2026 (Đã quá hạn))")
    parser.add_argument("--guideline", type=str, default=None, help="Link tài liệu hướng dẫn phê duyệt")
    parser.add_argument("--export-excel", action="store_true", default=False, help="Tùy chọn xuất file Excel độc lập (mặc định: Không xuất, chỉ xuất HTML)")
    return parser.parse_args()

def is_single_unit(com_code):
    """
    Quy tắc lọc đơn vị đơn lẻ:
    Loại bỏ các bộ sổ hợp nhất kết thúc bằng .CS
    và các hàng điều chỉnh hợp nhất bắt đầu bằng ADJ@.
    """
    if not com_code:
        return False
    code = str(com_code).strip()
    if code.upper().endswith(".CS") or code.upper().startswith("ADJ@"):
        return False
    return True

def classify_report_headers(headers):
    """
    Loại bỏ 3 chỉ tiêu không đánh giá: BS-MGTRP, PL-MGTRP, NOTE 01.
    Phân loại các chỉ tiêu còn lại thành 3 nhóm:
    - BCTC chính: BS, PL, CF, BS_OPEN (hỗ trợ cả TT99 và TT200)
    - Thuyết minh PL: NOTE PL-*
    - Thuyết minh BS: NOTE BS-*, NOTE OFFBS-*, NOTE 42a, NOTE 42b...
    """
    ignored = {"BS-MGTRP", "PL-MGTRP", "NOTE 01", "COMCODE", "COMNAME"}
    
    group_main = []
    group_bs = []
    group_pl = []
    
    for idx, h in enumerate(headers):
        if not h:
            continue
        h_str = str(h).strip()
        if h_str.upper() in ignored:
            continue
            
        h_upper = h_str.upper()
        if h_upper.startswith("NOTE PL") or h_upper.startswith("NOTE_PL"):
            group_pl.append((idx, h_str))
        elif (h_upper.startswith("NOTE BS") or h_upper.startswith("NOTE_BS") or 
              h_upper.startswith("NOTE OFFBS") or h_upper.startswith("NOTE 42") or 
              h_upper.startswith("NOTE_42") or h_upper.startswith("NOTE")):
            group_bs.append((idx, h_str))
        elif (h_upper.startswith("BS") or h_upper.startswith("PL") or 
              h_upper.startswith("CF")):
            group_main.append((idx, h_str))
        else:
            group_main.append((idx, h_str))
            
    return group_main, group_bs, group_pl

def build_parent_cs_map(ws):
    """
    Xác định mã bộ sổ hợp nhất .CS cha của tất cả các đơn vị đơn lẻ
    bằng cách kết hợp cấu trúc phân cấp khối (block stack theo thứ tự hàng)
    và các quy tắc đối soát tiền tố/hậu tố.
    """
    cs_codes = []
    for r in range(2, ws.max_row + 1):
        c_code = ws.cell(r, 1).value
        if c_code:
            code_str = str(c_code).strip()
            if code_str.endswith(".CS") and not code_str.startswith("ADJ@"):
                cs_codes.append(code_str)

    # Sắp xếp CS theo độ dài giảm dần để ưu tiên tiền tố dài hơn (vd VIMC_LINES.CS trước VIMC.CS)
    cs_codes_sorted = sorted(cs_codes, key=len, reverse=True)

    parent_map = {}
    current_cs_stack = []

    for r in range(2, ws.max_row + 1):
        c_code = ws.cell(r, 1).value
        if not c_code:
            continue
        code = str(c_code).strip()
        
        if code.endswith(".CS") and not code.startswith("ADJ@"):
            current_cs_stack.append(code)
        elif code.startswith("ADJ@"):
            adj_target = code[4:].strip()
            for i in range(len(current_cs_stack) - 1, -1, -1):
                s = current_cs_stack[i]
                if s == adj_target or s.startswith(adj_target) or adj_target.startswith(s[:-3]):
                    current_cs_stack.pop(i)
                    break
        else:
            parent = None
            # 1. Khớp trực tiếp mã gốc
            if f"{code}.CS" in cs_codes:
                parent = f"{code}.CS"
            # 2. Khớp hậu tố .HO hoặc _HO
            elif code.endswith(".HO") or code.endswith("_HO"):
                base = code[:-3]
                for candidate in [f"{code}.CS", f"{base}.CS", f"{base}.HO.CS"]:
                    if candidate in cs_codes:
                        parent = candidate
                        break
            # 3. Khớp các trường hợp đặc thù dự án
            elif code in ["TSHN", "TSHCM", "TS_HN", "TS_HCM"] and "TS.CS" in cs_codes:
                parent = "TS.CS"
            elif code in ["CN VB", "CN_VB", "VB_HO"]:
                for candidate in ["VB_HO.CS", "VB.CS"]:
                    if candidate in cs_codes:
                        parent = candidate
                        break
            elif code.startswith("Opal") and "Opal.CS" in cs_codes:
                parent = "Opal.CS"
            elif code.startswith("DNG_") and "DNG_PORT.CS" in cs_codes:
                parent = "DNG_PORT.CS"
                
            # 4. Tìm theo CS block stack hiện tại (ưu tiên block con đặc thù hơn block tổng)
            if not parent:
                specific_stack = [s for s in current_cs_stack if s not in ["VIMC.CS", "OAG.CS", "BCONS.CS", "SGC.CS"]]
                if specific_stack:
                    parent = specific_stack[-1]
                elif current_cs_stack:
                    parent = current_cs_stack[-1]
                    
            # 5. Fallback khớp tiền tố dài nhất
            if not parent:
                for cs in cs_codes_sorted:
                    base = cs[:-3]
                    if code == base or code.startswith(base + "_") or code.startswith(base + ".") or code.startswith(base + " "):
                        parent = cs
                        break
                        
            # 6. Fallback về CS gốc của dự án nếu còn trống
            if not parent:
                root_cs = [c for c in ["VIMC.CS", "OAG.CS", "BCONS.CS", "SGC.CS"] if c in cs_codes]
                if root_cs:
                    parent = root_cs[0]
                        
            parent_map[code] = parent
            
    return parent_map

def load_data(file_path):
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Không tìm thấy tệp đầu vào: {file_path}")
        
    wb = openpyxl.load_workbook(file_path, data_only=True)
    if "Data" in wb.sheetnames:
        ws = wb["Data"]
    else:
        ws = wb.active
        
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    group_main, group_bs, group_pl = classify_report_headers(headers)
    
    all_eval_headers = group_main + group_bs + group_pl
    total_eval_count = len(all_eval_headers)
    
    # Xây dựng bản đồ kế thừa CS cha cho đơn vị đơn lẻ
    parent_map = build_parent_cs_map(ws)
    
    # Quét toàn bộ dữ liệu thô của tất cả các hàng
    all_rows = {}
    row_names = {}
    for r in range(2, ws.max_row + 1):
        c_code = ws.cell(r, 1).value
        c_name = ws.cell(r, 2).value
        if not c_code:
            continue
        c_code_str = str(c_code).strip()
        c_name_str = str(c_name).strip() if c_name else c_code_str
        
        all_rows[c_code_str] = {c: ws.cell(r, c).value for c in range(1, ws.max_column + 1)}
        row_names[c_code_str] = c_name_str
        
    units_data = []
    cs_units_data = []
    
    # 1. Xử lý các đơn vị đơn lẻ (có kế thừa từ .CS)
    for com_code, cell_map in all_rows.items():
        if not is_single_unit(com_code):
            continue
            
        com_name = row_names.get(com_code, com_code)
        parent_cs = parent_map.get(com_code)
        parent_cell_map = all_rows.get(parent_cs, {}) if parent_cs else {}
        
        unit_info = {
            "com_code": com_code,
            "com_name": com_name,
            "parent_cs": parent_cs,
            "unapproved_main": [],
            "approved_main": [],
            "unapproved_bs": [],
            "approved_bs": [],
            "unapproved_pl": [],
            "approved_pl": [],
            "total_unapproved": 0,
            "total_approved": 0,
        }
        
        def is_cell_approved(idx):
            val_self = cell_map.get(idx + 1)
            if str(val_self) in ["1", "1.0"]:
                return True
            if parent_cell_map:
                val_parent = parent_cell_map.get(idx + 1)
                if str(val_parent) in ["1", "1.0"]:
                    return True
            return False
        
        for idx, h_name in group_main:
            if is_cell_approved(idx):
                unit_info["approved_main"].append(h_name)
            else:
                unit_info["unapproved_main"].append(h_name)
                
        for idx, h_name in group_bs:
            if is_cell_approved(idx):
                unit_info["approved_bs"].append(h_name)
            else:
                unit_info["unapproved_bs"].append(h_name)
                
        for idx, h_name in group_pl:
            if is_cell_approved(idx):
                unit_info["approved_pl"].append(h_name)
            else:
                unit_info["unapproved_pl"].append(h_name)
                
        unit_info["total_unapproved"] = (
            len(unit_info["unapproved_main"]) + 
            len(unit_info["unapproved_bs"]) + 
            len(unit_info["unapproved_pl"])
        )
        unit_info["total_approved"] = (
            len(unit_info["approved_main"]) + 
            len(unit_info["approved_bs"]) + 
            len(unit_info["approved_pl"])
        )
        unit_info["completion_rate"] = (
            (unit_info["total_approved"] / total_eval_count * 100.0) if total_eval_count > 0 else 0.0
        )
        
        units_data.append(unit_info)
        
    # Sort units descending by total_unapproved
    units_data.sort(key=lambda u: u["total_unapproved"], reverse=True)
    
    # 2. Xử lý các bộ sổ hợp nhất kết thúc bằng .CS
    for com_code, cell_map in all_rows.items():
        if not com_code:
            continue
        code_str = str(com_code).strip()
        if code_str.upper().endswith(".CS") and not code_str.upper().startswith("ADJ@"):
            com_name = row_names.get(com_code, com_code)
            
            cs_info = {
                "com_code": code_str,
                "com_name": com_name,
                "unapproved_main": [],
                "approved_main": [],
                "unapproved_bs": [],
                "approved_bs": [],
                "unapproved_pl": [],
                "approved_pl": [],
                "total_unapproved": 0,
                "total_approved": 0,
            }
            
            for idx, h_name in group_main:
                val = cell_map.get(idx + 1)
                if str(val) in ["1", "1.0"]:
                    cs_info["approved_main"].append(h_name)
                else:
                    cs_info["unapproved_main"].append(h_name)
                    
            for idx, h_name in group_bs:
                val = cell_map.get(idx + 1)
                if str(val) in ["1", "1.0"]:
                    cs_info["approved_bs"].append(h_name)
                else:
                    cs_info["unapproved_bs"].append(h_name)
                    
            for idx, h_name in group_pl:
                val = cell_map.get(idx + 1)
                if str(val) in ["1", "1.0"]:
                    cs_info["approved_pl"].append(h_name)
                else:
                    cs_info["unapproved_pl"].append(h_name)
                    
            cs_info["total_unapproved"] = (
                len(cs_info["unapproved_main"]) + 
                len(cs_info["unapproved_bs"]) + 
                len(cs_info["unapproved_pl"])
            )
            cs_info["total_approved"] = (
                len(cs_info["approved_main"]) + 
                len(cs_info["approved_bs"]) + 
                len(cs_info["approved_pl"])
            )
            cs_info["completion_rate"] = (
                (cs_info["total_approved"] / total_eval_count * 100.0) if total_eval_count > 0 else 0.0
            )
            
            cs_units_data.append(cs_info)
            
    # Sort CS units descending by total_unapproved
    cs_units_data.sort(key=lambda u: u["total_unapproved"], reverse=True)
    
    return units_data, cs_units_data, total_eval_count, group_main, group_bs, group_pl

def generate_progress_png_image(units_data, total_eval_count, proj_name, output_png_path, title_col="Tên Đơn vị", code_col="Mã Đơn vị"):
    cols = [
        ("STT", 50, "center"),
        (title_col, 520, "left"),
        (code_col, 140, "center"),
        ("Số BC Đã Duyệt", 140, "center"),
        ("Tỷ lệ Hoàn thành", 140, "center"),
        ("Trạng thái", 190, "center")
    ]
    
    total_width = sum(c[1] for c in cols)
    header_height = 36
    row_height = 34
    total_height = header_height + len(units_data) * row_height + 2
    
    img = Image.new("RGB", (total_width, total_height), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    
    try:
        font_bold_13 = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 13)
        font_bold_12 = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 12)
        font_bold_11 = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 11)
        font_regular = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 13)
    except Exception:
        font_bold_13 = ImageFont.load_default()
        font_bold_12 = ImageFont.load_default()
        font_bold_11 = ImageFont.load_default()
        font_regular = ImageFont.load_default()
    
    border_color = (209, 213, 219)
    excel_green_triangle = (16, 124, 65)
    
    # Draw Header
    x_offset = 0
    header_bg = (248, 250, 252)
    header_text_color = (15, 23, 42)
    draw.rectangle([0, 0, total_width, header_height], fill=header_bg)
    
    for title, width, align in cols:
        rect = [x_offset, 0, x_offset + width, header_height]
        draw.rectangle(rect, outline=border_color, width=1)
        
        bbox = font_bold_13.getbbox(title)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        
        if align == "center":
            tx = x_offset + (width - tw) / 2
        else:
            tx = x_offset + 12
        ty = (header_height - th) / 2 - 1
        
        draw.text((tx, ty), title, font=font_bold_13, fill=header_text_color)
        x_offset += width
        
    # Draw Rows
    y_offset = header_height
    for idx, u in enumerate(units_data, 1):
        rate = u["completion_rate"]
        if rate == 0.0:
            status_text = "Chưa thực hiện (0%)"
            bg_color = (252, 232, 230)
            text_color = (185, 28, 28)
        elif rate >= 100.0:
            status_text = "Đã hoàn thành (100%)"
            bg_color = (220, 252, 231)
            text_color = (22, 101, 52)
        else:
            status_text = "Hoàn thành một phần"
            bg_color = (254, 243, 199)
            text_color = (146, 64, 14)
            
        row_rect = [0, y_offset, total_width, y_offset + row_height]
        draw.rectangle(row_rect, fill=bg_color)
        
        row_values = [
            (str(idx), cols[0][1], cols[0][2]),
            (u["com_name"], cols[1][1], cols[1][2]),
            (u["com_code"], cols[2][1], cols[2][2]),
            (f"{u['total_approved']}/{total_eval_count}", cols[3][1], cols[3][2]),
            (f"{rate:.1f}%", cols[4][1], cols[4][2]),
            (status_text, cols[5][1], cols[5][2])
        ]
        
        cell_x = 0
        for col_idx, (val_str, col_w, align) in enumerate(row_values):
            c_rect = [cell_x, y_offset, cell_x + col_w, y_offset + row_height]
            draw.rectangle(c_rect, outline=border_color, width=1)
            
            fnt = font_bold_13
            bbox = fnt.getbbox(val_str)
            tw = bbox[2] - bbox[0]
            if tw > col_w - 16:
                fnt = font_bold_12
                bbox = fnt.getbbox(val_str)
                tw = bbox[2] - bbox[0]
                if tw > col_w - 16:
                    fnt = font_bold_11
                    bbox = fnt.getbbox(val_str)
                    tw = bbox[2] - bbox[0]
            
            th = bbox[3] - bbox[1]
            
            if align == "center":
                tx = cell_x + (col_w - tw) / 2
            else:
                tx = cell_x + 12
            ty = y_offset + (row_height - th) / 2 - 1
            
            draw.text((tx, ty), val_str, font=fnt, fill=text_color)
            
            if col_idx in [2, 3, 4]:
                tri = [(cell_x + 1, y_offset + 1), (cell_x + 6, y_offset + 1), (cell_x + 1, y_offset + 6)]
                draw.polygon(tri, fill=excel_green_triangle)
                
            cell_x += col_w
            
        y_offset += row_height
        
    os.makedirs(os.path.dirname(output_png_path), exist_ok=True)
    img.save(output_png_path, "PNG")
    print(f"[SUCCESS] Đã sinh ảnh bảng tiến độ phê duyệt tại: {output_png_path}")

def generate_html_report(units_data, cs_units_data, total_eval_count, group_main, group_bs, group_pl, proj_name, output_filepath, deadline=None, guideline=None, img_base64_single=None, img_base64_cs=None):
    report_date_str = datetime.now().strftime("%d/%m/%Y")
    if deadline:
        deadline_str = deadline
    elif proj_name == "BCons":
        deadline_str = "30/8/2026"
    elif proj_name == "OAG":
        deadline_str = "14/8/2026"
    elif proj_name == "VIMC":
        deadline_str = "16/10/2026 (Đã quá hạn)"
    else:
        deadline_str = ""

    if guideline:
        guideline_url = guideline
    elif proj_name == "VIMC":
        guideline_url = "https://docs.google.com/spreadsheets/d/1xkxm3_mbTiPYUaEuwAE0uX_FBRniNTynkNfEvogCskc/edit?usp=drive_link"
    else:
        guideline_url = "https://docs.google.com/spreadsheets/d/1T7_V6ZWlyOhfVTzqIo53xvAXQE3cKzXZ/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true"
    
    # 1. Thống kê đơn vị đơn lẻ
    total_single_units = len(units_data)
    total_single_expected = total_single_units * total_eval_count
    total_single_approved = sum(u["total_approved"] for u in units_data)
    single_comp_rate = (total_single_approved / total_single_expected * 100.0) if total_single_expected > 0 else 0.0
    single_done_count = sum(1 for u in units_data if u["completion_rate"] >= 100.0)
    single_partial_count = sum(1 for u in units_data if 0 < u["completion_rate"] < 100.0)
    single_zero_count = sum(1 for u in units_data if u["completion_rate"] == 0.0)
    
    top_5_units = [u for u in units_data if u["total_unapproved"] > 0][:5]
    top_5_codes = set(u["com_code"] for u in top_5_units)
    
    top_units_clean_str = ", ".join([u["com_code"] for u in top_5_units]) if top_5_units else "Tất cả các đơn vị đã hoàn thành"
    deadline_line = f"Thời hạn: {deadline_str}" if deadline_str else "Thời hạn: "
    
    # Tin nhắn gửi Tập đoàn (Phần 1)
    message_text = f"""Kính gửi anh/chị kế toán Tập đoàn {proj_name},
Em xin gửi cập nhật tiến độ phê duyệt Báo cáo tài chính và Thuyết minh ngày {report_date_str}:
⚠️ Đơn vị trọng điểm cần tập trung đôn đốc phê duyệt: {top_units_clean_str}
Nhờ anh/chị tiếp tục đôn đốc các đơn vị rà soát và hoàn thiện phê duyệt các báo cáo còn thiếu.
{deadline_line}
Trân trọng cảm ơn anh/chị.
Tài liệu hướng dẫn: {guideline_url}"""

    escaped_raw_msg = html_lib.escape(message_text, quote=True).replace("\r\n", "&#10;").replace("\n", "&#10;")
    
    # 2. Thống kê bộ sổ hợp nhất (.CS)
    total_cs_units = len(cs_units_data)
    total_cs_expected = total_cs_units * total_eval_count
    total_cs_approved = sum(u["total_approved"] for u in cs_units_data)
    cs_comp_rate = (total_cs_approved / total_cs_expected * 100.0) if total_cs_expected > 0 else 0.0
    cs_done_count = sum(1 for u in cs_units_data if u["completion_rate"] >= 100.0)
    cs_partial_count = sum(1 for u in cs_units_data if 0 < u["completion_rate"] < 100.0)
    cs_zero_count = sum(1 for u in cs_units_data if u["completion_rate"] == 0.0)

    html_content = f"""<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Báo cáo Tiến độ Phê duyệt Báo cáo Tài chính - {proj_name}</title>
    <style>
        :root {{
            --primary-color: #1e3a8a;
            --primary-light: #3b82f6;
            --accent-color: #f59e0b;
            --bg-color: #f8fafc;
            --card-bg: #ffffff;
            --text-main: #1e293b;
            --text-muted: #64748b;
            --border-color: #e2e8f0;
            --danger-bg: #fef2f2;
            --danger-border: #fecaca;
            --danger-text: #991b1b;
            --success-bg: #f0fdf4;
            --success-border: #bbf7d0;
            --success-text: #166534;
            --warning-bg: #fffbe6;
            --warning-border: #ffe58f;
            --warning-text: #d46b08;
        }}
        
        * {{
            box-sizing: border-box;
            margin: 0;
            padding: 0;
            font-family: Arial, sans-serif;
        }}

        body {{
            background-color: var(--bg-color);
            color: var(--text-main);
            line-height: 1.5;
            padding: 20px;
        }}

        .container {{
            max-width: 1280px;
            margin: 0 auto;
        }}

        .header {{
            background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);
            color: white;
            padding: 24px;
            border-radius: 12px;
            margin-bottom: 24px;
            box-shadow: 0 4px 12px rgba(30, 58, 138, 0.15);
        }}

        .header h1 {{
            font-size: 24px;
            font-weight: 700;
            margin-bottom: 8px;
        }}

        .header p {{
            font-size: 14px;
            opacity: 0.9;
        }}

        .section-card {{
            background: var(--card-bg);
            border-radius: 12px;
            border: 1px solid var(--border-color);
            padding: 24px;
            margin-bottom: 24px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.04);
        }}

        .section-title {{
            font-size: 18px;
            font-weight: 700;
            color: var(--primary-color);
            margin-bottom: 16px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            border-bottom: 2px solid #eff6ff;
            padding-bottom: 12px;
            flex-wrap: wrap;
            gap: 10px;
        }}

        .msg-box {{
            background-color: #f1f5f9;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            padding: 16px;
            font-size: 13.5px;
            white-space: pre-wrap;
            color: #334155;
            position: relative;
            line-height: 1.6;
        }}

        .action-btns {{
            display: flex;
            gap: 8px;
            align-items: center;
            flex-wrap: wrap;
        }}

        .copy-btn {{
            background-color: var(--primary-color);
            color: white;
            border: none;
            padding: 7px 14px;
            border-radius: 6px;
            font-size: 12.5px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }}

        .copy-btn:hover {{
            background-color: var(--primary-light);
        }}

        .btn-excel {{
            background-color: #16a34a;
            color: white;
            border: none;
            padding: 7px 14px;
            border-radius: 6px;
            font-size: 12.5px;
            font-weight: 600;
            cursor: pointer;
            display: inline-flex;
            align-items: center;
            gap: 6px;
            transition: all 0.2s;
        }}

        .btn-excel:hover {{
            background-color: #15803d;
        }}

        /* Mini KPI Bar */
        .kpi-mini-bar {{
            display: flex;
            gap: 12px;
            flex-wrap: wrap;
            margin-bottom: 16px;
            padding: 12px 16px;
            background-color: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
        }}

        .kpi-mini-item {{
            flex: 1;
            min-width: 140px;
            text-align: center;
            padding: 6px 10px;
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 6px;
        }}

        .kpi-mini-val {{
            font-size: 18px;
            font-weight: 700;
            color: var(--primary-color);
        }}

        .kpi-mini-lbl {{
            font-size: 11px;
            color: var(--text-muted);
            text-transform: uppercase;
            font-weight: 600;
        }}

        /* Tables */
        .table-responsive {{
            width: 100%;
            overflow-x: auto;
            margin-bottom: 16px;
            border: 1px solid var(--border-color);
            border-radius: 8px;
        }}

        table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 13px;
            text-align: left;
        }}

        th {{
            background-color: #1e3a8a;
            color: white;
            font-weight: 700;
            padding: 10px 12px;
            border: 1px solid #cbd5e1;
            text-align: center;
        }}

        td {{
            padding: 9px 12px;
            border: 1px solid var(--border-color);
            vertical-align: middle;
        }}

        tr.row-done {{
            background-color: #f0fdf4 !important;
            color: #166534;
        }}

        tr.row-partial {{
            background-color: #fffbe6 !important;
            color: #92400e;
        }}

        tr.row-zero {{
            background-color: #fef2f2 !important;
            color: #991b1b;
        }}

        tr.top-highlight {{
            box-shadow: inset 0 0 0 1px #f59e0b;
            font-weight: 600;
        }}

        .unit-cell {{
            white-space: nowrap;
            font-weight: 600;
        }}

        .badge {{
            display: inline-block;
            padding: 3px 8px;
            border-radius: 4px;
            font-size: 11px;
            font-weight: 600;
            font-family: Arial, sans-serif;
        }}

        .badge-danger {{
            background-color: #fee2e2;
            color: #991b1b;
            border: 1px solid #fca5a5;
        }}

        .badge-success {{
            background-color: #dcfce7;
            color: #166534;
            border: 1px solid #86efac;
        }}

        .badge-warning {{
            background-color: #fef3c7;
            color: #92400e;
            border: 1px solid #fde68a;
        }}

        /* Quick Filter Pills */
        .quick-filter-pills {{
            display: flex;
            align-items: center;
            gap: 6px;
            flex-wrap: wrap;
        }}

        .btn-pill {{
            background-color: #f1f5f9;
            color: #334155;
            border: 1px solid #cbd5e1;
            padding: 5px 12px;
            border-radius: 9999px;
            font-size: 12px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s;
            font-family: Arial, sans-serif;
            display: inline-flex;
            align-items: center;
            gap: 4px;
        }}

        .btn-pill:hover {{
            background-color: #e2e8f0;
        }}

        .btn-pill.active {{
            background-color: var(--primary-color);
            color: white;
            border-color: var(--primary-color);
            box-shadow: 0 1px 3px rgba(30, 58, 138, 0.3);
        }}

        .btn-pill.pill-danger {{
            background-color: #fef2f2;
            color: #991b1b;
            border-color: #fca5a5;
        }}

        .btn-pill.pill-danger.active {{
            background-color: #dc2626;
            color: white;
            border-color: #dc2626;
        }}

        .btn-pill.pill-warning {{
            background-color: #fffbe6;
            color: #92400e;
            border-color: #fde68a;
        }}

        .btn-pill.pill-warning.active {{
            background-color: #d97706;
            color: white;
            border-color: #d97706;
        }}

        .btn-pill.pill-notstarted {{
            background-color: #fff1f2;
            color: #be123c;
            border-color: #fda4af;
        }}

        .btn-pill.pill-notstarted.active {{
            background-color: #e11d48;
            color: white;
            border-color: #e11d48;
        }}

        .btn-pill.pill-success {{
            background-color: #f0fdf4;
            color: #166534;
            border-color: #86efac;
        }}

        .btn-pill.pill-success.active {{
            background-color: #16a34a;
            color: white;
            border-color: #16a34a;
        }}

        .rec-box {{
            background-color: #eff6ff;
            border-left: 4px solid var(--primary-light);
            padding: 12px 16px;
            border-radius: 0 8px 8px 0;
            font-size: 13px;
            color: #1e40af;
            margin-top: 12px;
        }}

        .img-container {{
            text-align: center;
            background-color: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
            padding: 16px;
            overflow-x: auto;
            margin-top: 14px;
        }}

        .img-container img {{
            max-width: 100%;
            height: auto;
            border: 1px solid #cbd5e1;
            border-radius: 4px;
            box-shadow: 0 4px 6px -1px rgba(0,0,0,0.1);
        }}
    </style>
</head>
<body>

<div class="container">
    <!-- Header -->
    <div class="header">
        <h1>BÁO CÁO TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO TÀI CHÍNH & THUYẾT MINH</h1>
        <p>Dự án: <strong>{proj_name}</strong> | Ngày cập nhật: <strong>{report_date_str}</strong> | Quy chuẩn CFS Workspace Rules</p>
    </div>

    <!-- PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN -->
    <div class="section-card">
        <div class="section-title">
            <span>PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN (Sao chép nhanh)</span>
            <button class="copy-btn" onclick="copyMessage()">📋 Sao chép tin nhắn</button>
        </div>
        <div class="msg-box" id="msgContent" data-raw-msg="{escaped_raw_msg}">{message_text}</div>
    </div>

    <!-- PHẦN 2: BẢNG THỐNG KÊ TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO RIÊNG (CÁC ĐƠN VỊ ĐƠN LẺ) -->
    <div class="section-card">
        <div class="section-title">
            <span>📊 PHẦN 2: TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO RIÊNG (CÁC ĐƠN VỊ ĐƠN LẺ) ({total_single_units} đơn vị)</span>
            <div class="action-btns">
                <button class="btn-excel" onclick="exportSingleUnitsExcel()">📊 Xuất Excel Báo Cáo Riêng</button>
                <button class="copy-btn" onclick="copyProgressImageToClipboard('progressSummaryImgSingle')" style="background-color: #107c41;">📋 Sao chép ảnh vào Clipboard (Ctrl+V)</button>
                <a href="{img_base64_single or '#'}" download="Tien_do_phe_duyet_{proj_name}.png" class="copy-btn" style="background-color: #1e3a8a; text-decoration: none;">📥 Tải ảnh PNG</a>
            </div>
        </div>

        <!-- Mini KPI Bar cho Đơn vị Đơn lẻ -->
        <div class="kpi-mini-bar">
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Tổng số đơn vị đơn lẻ</div>
                <div class="kpi-mini-val">{total_single_units}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Đã duyệt 100%</div>
                <div class="kpi-mini-val" style="color: #166534;">{single_done_count}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Hoàn thành một phần</div>
                <div class="kpi-mini-val" style="color: #d46b08;">{single_partial_count}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Chưa thực hiện (0%)</div>
                <div class="kpi-mini-val" style="color: #991b1b;">{single_zero_count}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Tỷ lệ hoàn thành chung</div>
                <div class="kpi-mini-val" style="color: #1e3a8a;">{single_comp_rate:.1f}%</div>
            </div>
        </div>

        <!-- Filter & Search Toolbar cho Đơn vị đơn lẻ -->
        <div class="toolbar" style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; margin-bottom: 16px;">
            <div class="filters-group" style="display: flex; align-items: center; gap: 10px; flex-wrap: wrap;">
                <label style="font-size: 13px; font-weight: bold; color: var(--text-main);">Bộ lọc:</label>
                <select id="filterStatusSingle" class="filter-select" onchange="filterSingleTable()" style="padding: 7px 12px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; font-family: Arial, sans-serif;">
                    <option value="ALL">-- Tất cả Trạng thái ({total_single_units}) --</option>
                    <option value="NOT_COMPLETED" style="font-weight: bold; color: #b91c1c;">⏳⚠️ Chưa hoàn thành ({single_partial_count + single_zero_count})</option>
                    <option value="PARTIAL">⏳ Hoàn thành một phần ({single_partial_count})</option>
                    <option value="ZERO">⚠️ Chưa thực hiện (0%) ({single_zero_count})</option>
                    <option value="DONE">✅ Hoàn thành 100% ({single_done_count})</option>
                </select>
            </div>

            <div class="quick-filter-pills">
                <button type="button" class="btn-pill active" onclick="setQuickFilterSingle('ALL')" id="pill-single-ALL">Tất cả ({total_single_units})</button>
                <button type="button" class="btn-pill pill-danger" onclick="setQuickFilterSingle('NOT_COMPLETED')" id="pill-single-NOT_COMPLETED">⏳⚠️ Chưa hoàn thành ({single_partial_count + single_zero_count})</button>
                <button type="button" class="btn-pill pill-warning" onclick="setQuickFilterSingle('PARTIAL')" id="pill-single-PARTIAL">⏳ Một phần ({single_partial_count})</button>
                <button type="button" class="btn-pill pill-notstarted" onclick="setQuickFilterSingle('ZERO')" id="pill-single-ZERO">⚠️ Chưa làm ({single_zero_count})</button>
                <button type="button" class="btn-pill pill-success" onclick="setQuickFilterSingle('DONE')" id="pill-single-DONE">✅ Đạt 100% ({single_done_count})</button>
            </div>

            <div>
                <input type="text" id="searchBoxSingle" class="search-box" placeholder="🔍 Tìm kiếm mã hoặc tên đơn vị..." onkeyup="filterSingleTable()" style="padding: 7px 12px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; min-width: 220px; font-family: Arial, sans-serif;">
            </div>
        </div>

        <div style="font-size: 12px; color: var(--text-muted); margin-bottom: 8px;">
            Hiển thị: <strong id="rowCountDisplaySingle">{total_single_units}</strong> / {total_single_units} đơn vị
        </div>

        <!-- Bảng HTML trực quan Đơn vị đơn lẻ -->
        <div class="table-responsive">
            <table id="statsTableSingle">
                <thead>
                    <tr>
                        <th style="width: 50px;">STT</th>
                        <th style="width: 320px; text-align: left;">Tên Đơn vị</th>
                        <th style="width: 130px;">Mã Đơn vị</th>
                        <th style="width: 140px;">Số BC Chưa Duyệt</th>
                        <th style="width: 140px;">Số BC Đã Duyệt</th>
                        <th style="width: 130px;">Tỷ lệ Hoàn thành</th>
                        <th style="width: 180px;">Trạng thái</th>
                    </tr>
                </thead>
                <tbody>
"""

    for idx, u in enumerate(units_data, 1):
        is_top = u["com_code"] in top_5_codes
        row_extra = ' top-highlight' if is_top else ''
        rate = u["completion_rate"]
        
        if rate >= 100.0:
            status_code = 'DONE'
            row_class = f'row-done{row_extra}'
            status_badge = '<span class="badge badge-success">✓ Hoàn thành (100%)</span>'
        elif rate > 0.0:
            status_code = 'PARTIAL'
            row_class = f'row-partial{row_extra}'
            status_badge = '<span class="badge badge-warning">Hoàn thành một phần</span>'
        else:
            status_code = 'ZERO'
            row_class = f'row-zero{row_extra}'
            status_badge = '<span class="badge badge-danger">⚠️ Cần đôn đốc</span>' if is_top else '<span class="badge badge-danger">Chưa thực hiện (0%)</span>'

        html_content += f"""
                    <tr class="{row_class}" data-status="{status_code}">
                        <td style="text-align: center; mso-number-format:'\\@';">{idx}</td>
                        <td class="unit-cell">{'⭐&nbsp;' if is_top else ''}{u['com_name']}</td>
                        <td style="text-align: center; font-family: monospace; mso-number-format:'\\@';">{u['com_code']}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{u['total_unapproved']}/{total_eval_count}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{u['total_approved']}/{total_eval_count}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{rate:.1f}%</td>
                        <td style="text-align: center;">{status_badge}</td>
                    </tr>"""

    html_content += f"""
                </tbody>
            </table>
        </div>

        <div class="rec-box">
            💡 <strong>Hướng dẫn:</strong> Bấm nút <strong>"📊 Xuất Excel Đơn Vị Đơn Lẻ"</strong> để tải xuống file Excel định dạng màu sắc trực quan (mã hóa UTF-8 BOM, chống lỗi ngày tháng). Bấm <strong>"📋 Sao chép ảnh vào Clipboard"</strong> để dán trực tiếp ảnh màu (Ctrl+V) vào Zalo, Viber, Teams hoặc Email gửi khách hàng.
        </div>

        <!-- Ảnh bảng trực quan Đơn vị đơn lẻ -->
        <div class="img-container">
            <img id="progressSummaryImgSingle" src="{img_base64_single or ''}" alt="Ảnh bảng tiến độ đơn vị đơn lẻ {proj_name}" />
        </div>
    </div>
"""

    # 3. PHẦN 3: THỐNG KÊ TIẾN ĐỘ PHÊ DUYỆT CÁC BỘ SỔ HỢP NHẤT (.CS)
    if cs_units_data:
        html_content += f"""
    <!-- PHẦN 3: BẢNG THỐNG KÊ TIẾN ĐỘ PHÊ DUYỆT CÁC BỘ SỔ HỢP NHẤT (.CS) -->
    <div class="section-card">
        <div class="section-title">
            <span>🏛️ PHẦN 3: TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO HỢP NHẤT (.CS) ({total_cs_units} bộ sổ)</span>
            <div class="action-btns">
                <button class="btn-excel" onclick="exportCSUnitsExcel()">📊 Xuất Excel Báo Cáo Hợp Nhất .CS</button>
                <button class="copy-btn" onclick="copyProgressImageToClipboard('progressSummaryImgCS')" style="background-color: #107c41;">📋 Sao chép ảnh vào Clipboard (Ctrl+V)</button>
                <a href="{img_base64_cs or '#'}" download="Tien_do_phe_duyet_CS_{proj_name}.png" class="copy-btn" style="background-color: #1e3a8a; text-decoration: none;">📥 Tải ảnh PNG</a>
            </div>
        </div>

        <!-- Mini KPI Bar cho Bộ Sổ .CS -->
        <div class="kpi-mini-bar">
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Tổng số bộ sổ hợp nhất</div>
                <div class="kpi-mini-val">{total_cs_units}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Đã duyệt 100%</div>
                <div class="kpi-mini-val" style="color: #166534;">{cs_done_count}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Hoàn thành một phần</div>
                <div class="kpi-mini-val" style="color: #d46b08;">{cs_partial_count}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Chưa thực hiện (0%)</div>
                <div class="kpi-mini-val" style="color: #991b1b;">{cs_zero_count}</div>
            </div>
            <div class="kpi-mini-item">
                <div class="kpi-mini-lbl">Tỷ lệ hoàn thành chung</div>
                <div class="kpi-mini-val" style="color: #1e3a8a;">{cs_comp_rate:.1f}%</div>
            </div>
        </div>

        <!-- Bảng HTML trực quan Bộ sổ .CS -->
        <div class="table-responsive">
            <table id="statsTableCS">
                <thead>
                    <tr>
                        <th style="width: 50px;">STT</th>
                        <th style="width: 320px; text-align: left;">Tên Bộ Sổ Hợp Nhất</th>
                        <th style="width: 140px;">Mã Bộ Sổ .CS</th>
                        <th style="width: 140px;">Số BC Chưa Duyệt</th>
                        <th style="width: 140px;">Số BC Đã Duyệt</th>
                        <th style="width: 130px;">Tỷ lệ Hoàn thành</th>
                        <th style="width: 180px;">Trạng thái</th>
                    </tr>
                </thead>
                <tbody>
"""
        for idx, u in enumerate(cs_units_data, 1):
            rate = u["completion_rate"]
            if rate >= 100.0:
                row_class = 'row-done'
                status_badge = '<span class="badge badge-success">✓ Hoàn thành (100%)</span>'
            elif rate > 0.0:
                row_class = 'row-partial'
                status_badge = '<span class="badge badge-warning">Hoàn thành một phần</span>'
            else:
                row_class = 'row-zero'
                status_badge = '<span class="badge badge-danger">Chưa thực hiện (0%)</span>'

            html_content += f"""
                    <tr class="{row_class}">
                        <td style="text-align: center; mso-number-format:'\\@';">{idx}</td>
                        <td class="unit-cell">{u['com_name']}</td>
                        <td style="text-align: center; font-family: monospace; mso-number-format:'\\@';">{u['com_code']}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{u['total_unapproved']}/{total_eval_count}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{u['total_approved']}/{total_eval_count}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{rate:.1f}%</td>
                        <td style="text-align: center;">{status_badge}</td>
                    </tr>"""

        html_content += f"""
                </tbody>
            </table>
        </div>

        <div class="rec-box" style="background-color: #fdf4ff; border-left-color: #c084fc; color: #7e22ce;">
            💡 <strong>Ghi chú Bộ Sổ .CS:</strong> Bấm <strong>"📊 Xuất Excel Bộ Sổ Hợp Nhất .CS"</strong> để tải file Excel riêng của các gói hợp nhất cấp Tập đoàn & Tổng công ty con.
        </div>

        <!-- Ảnh bảng trực quan Bộ sổ .CS -->
        <div class="img-container">
            <img id="progressSummaryImgCS" src="{img_base64_cs or ''}" alt="Ảnh bảng tiến độ bộ sổ hợp nhất .CS {proj_name}" />
        </div>
    </div>
"""

    html_content += f"""
</div>

<script>
const projName = "{proj_name}";
const reportDateStr = "{report_date_str}";

function setQuickFilterSingle(status) {{
    document.getElementById('filterStatusSingle').value = status;
    updatePillActiveSingle(status);
    filterSingleTable();
}}

function updatePillActiveSingle(status) {{
    const pills = document.querySelectorAll('.quick-filter-pills .btn-pill');
    pills.forEach(p => p.classList.remove('active'));
    const activePill = document.getElementById('pill-single-' + status);
    if (activePill) {{
        activePill.classList.add('active');
    }}
}}

function filterSingleTable() {{
    const statusVal = document.getElementById('filterStatusSingle').value;
    const searchVal = document.getElementById('searchBoxSingle').value.toLowerCase().trim();

    updatePillActiveSingle(statusVal);

    const rows = document.querySelectorAll('#statsTableSingle tbody tr');
    let visibleCount = 0;

    rows.forEach(row => {{
        const rowStatus = row.getAttribute('data-status');
        const rowText = row.innerText.toLowerCase();

        let matchStatus = false;
        if (statusVal === 'ALL') {{
            matchStatus = true;
        }} else if (statusVal === 'NOT_COMPLETED') {{
            matchStatus = (rowStatus === 'PARTIAL' || rowStatus === 'ZERO');
        }} else {{
            matchStatus = (rowStatus === statusVal);
        }}

        let matchSearch = (searchVal === '' || rowText.includes(searchVal));

        if (matchStatus && matchSearch) {{
            row.style.display = '';
            visibleCount++;
        }} else {{
            row.style.display = 'none';
        }}
    }});

    const counter = document.getElementById('rowCountDisplaySingle');
    if (counter) {{
        counter.innerText = visibleCount;
    }}
}}

function copyMessage() {{
    var msgElement = document.getElementById('msgContent');
    if (!msgElement) return;
    var textToCopy = msgElement.getAttribute('data-raw-msg');
    if (!textToCopy) {{
        textToCopy = msgElement.innerText || msgElement.textContent || '';
    }}
    var lines = textToCopy.replace(/\\r\\n/g, '\\n').replace(/\\r/g, '\\n').split('\\n').map(function(l) {{ return l.trim(); }}).filter(function(l) {{ return l.length > 0; }});
    var finalText = lines.join('\\n');
    if (navigator.clipboard && navigator.clipboard.writeText) {{
        navigator.clipboard.writeText(finalText).then(() => {{
            alert('Đã sao chép nội dung tin nhắn gửi Tập đoàn!');
        }}).catch(err => {{
            fallbackCopy(finalText);
        }});
    }} else {{
        fallbackCopy(finalText);
    }}
}}

function fallbackCopy(text) {{
    var textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    try {{
        document.execCommand('copy');
        alert('Đã sao chép nội dung tin nhắn gửi Tập đoàn!');
    }} catch (e) {{
        alert('Không thể sao chép tự động. Vui lòng chọn và sao chép thủ công.');
    }}
    document.body.removeChild(textarea);
}}

async function copyProgressImageToClipboard(imgId) {{
    const img = document.getElementById(imgId);
    if (!img) return;
    try {{
        const canvas = document.createElement('canvas');
        canvas.width = img.naturalWidth || img.width;
        canvas.height = img.naturalHeight || img.height;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0);
        canvas.toBlob(async (blob) => {{
            if (!blob) {{
                alert('Không thể tạo định dạng ảnh Blob!');
                return;
            }}
            try {{
                const item = new ClipboardItem({{ 'image/png': blob }});
                await navigator.clipboard.write([item]);
                alert('✅ Đã sao chép ảnh vào Clipboard thành công! Bạn có thể ấn Ctrl+V để dán trực tiếp vào Zalo, Viber, Teams hoặc Email.');
            }} catch (err) {{
                alert('Trình duyệt không cho phép sao chép tự động qua nút bấm. Bạn vui lòng nhấp chuột phải lên hình ảnh và chọn "Copy Image" (Sao chép hình ảnh) để gửi khách hàng.');
            }}
        }}, 'image/png');
    }} catch (err) {{
        alert('Lỗi sao chép ảnh: ' + err.message);
    }}
}}

function exportSingleUnitsExcel() {{
    exportTableToExcel(
        'statsTableSingle',
        'Tien_do_phe_duyet_Bao_cao_rieng_' + projName + '_' + reportDateStr.replace(/\\//g, '_') + '.xls',
        'BÁO CÁO TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO RIÊNG (CÁC ĐƠN VỊ ĐƠN LẺ) - ' + projName
    );
}}

function exportCSUnitsExcel() {{
    exportTableToExcel(
        'statsTableCS',
        'Tien_do_phe_duyet_Bao_cao_hop_nhat_CS_' + projName + '_' + reportDateStr.replace(/\\//g, '_') + '.xls',
        'BÁO CÁO TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO HỢP NHẤT (.CS) - ' + projName
    );
}}

function exportTableToExcel(tableId, filename, reportTitle) {{
    const table = document.getElementById(tableId);
    if (!table) return;
    
    let htmlContent = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head>
    <meta charset="utf-8">
    <style>
        table {{ border-collapse: collapse; width: 100%; font-family: Arial, sans-serif; font-size: 12px; }}
        th {{ background-color: #1E3A8A; color: white; font-weight: bold; padding: 8px; border: 1px solid #CBD5E1; text-align: center; }}
        td {{ padding: 8px; border: 1px solid #CBD5E1; text-align: center; }}
    </style>
</head>
<body>
    <h3 style="color: #1E3A8A;">${{reportTitle}}</h3>
    <p>Ngày xuất báo cáo: ${{reportDateStr}}</p>
    <table>
        <thead>`;
        
    const theadRows = table.querySelectorAll('thead tr');
    theadRows.forEach(tr => {{
        htmlContent += '<tr>';
        tr.querySelectorAll('th').forEach(th => {{
            htmlContent += `<th style="padding: 8px; border: 1px solid #CBD5E1; background-color: #1E3A8A; color: white; text-align: center;">${{th.innerText.trim()}}</th>`;
        }});
        htmlContent += '</tr>';
    }});
    
    htmlContent += `
        </thead>
        <tbody>`;
        
    const rows = table.querySelectorAll('tbody tr');
    let stt = 1;
    rows.forEach(row => {{
        if (row.style.display === 'none') return;
        const cells = row.querySelectorAll('td');
        if (cells.length < 7) return;
        
        const unitName = cells[1].innerText.replace(/⭐\\s*/g, '').trim();
        const unitCode = cells[2].innerText.trim();
        const unappCount = cells[3].innerText.trim();
        const appCount = cells[4].innerText.trim();
        const rateStr = cells[5].innerText.trim();
        const rateVal = parseFloat(rateStr.replace('%', ''));
        
        let bgStyle = '';
        let statusText = '';
        
        if (rateVal >= 100) {{
            bgStyle = 'background-color: #DCFCE7; color: #166534; font-weight: bold;';
            statusText = 'Đã hoàn thành (100%)';
        }} else if (rateVal > 0) {{
            bgStyle = 'background-color: #FEF3C7; color: #92400E; font-weight: bold;';
            statusText = 'Hoàn thành một phần';
        }} else {{
            bgStyle = 'background-color: #FEE2E2; color: #991B1B; font-weight: bold;';
            statusText = 'Chưa thực hiện (0%)';
        }}
        
        htmlContent += `
            <tr style="${{bgStyle}}">
                <td style="mso-number-format:'\\@'; text-align: center;">${{stt++}}</td>
                <td style="text-align: left; mso-number-format:'\\@';">${{unitName}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{unitCode}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{unappCount}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{appCount}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{rateStr}}</td>
                <td style="font-weight: bold; mso-number-format:'\\@'; text-align: center;">${{statusText}}</td>
            </tr>`;
    }});
    
    htmlContent += `
        </tbody>
    </table>
</body>
</html>`;

    const blob = new Blob(['\uFEFF' + htmlContent], {{ type: 'application/vnd.ms-excel;charset=utf-8;' }});
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.setAttribute('href', url);
    link.setAttribute('download', filename);
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}}
</script>

</body>
</html>
"""

    os.makedirs(os.path.dirname(output_filepath), exist_ok=True)
    with open(output_filepath, "w", encoding="utf-8") as f:
        f.write(html_content)
        
    print(f"[SUCCESS] Đã sinh báo cáo HTML tại: {output_filepath}")

def export_to_xlsx_file(units_data, cs_units_data, total_eval_count, group_main, group_bs, group_pl, proj_name, output_path):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    # Sheet 1: Báo cáo riêng (Đơn vị)
    ws_single = wb.active
    ws_single.title = "Báo cáo riêng"
    
    header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )
    
    fill_done = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_partial = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_zero = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    
    font_done = Font(name="Arial", size=10, bold=True, color="166534")
    font_partial = Font(name="Arial", size=10, bold=True, color="92400E")
    font_zero = Font(name="Arial", size=10, bold=True, color="991B1B")
    font_normal = Font(name="Arial", size=10, color="000000")
    
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    
    title_font = Font(name="Arial", size=14, bold=True, color="1E3A8A")
    ws_single.cell(1, 1, f"TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO RIÊNG - CÁC ĐƠN VỊ ĐƠN LẺ ({proj_name.upper()})").font = title_font
    ws_single.cell(2, 1, f"Ngày xuất báo cáo: {datetime.now().strftime('%d/%m/%Y')} | Đánh giá {total_eval_count} chỉ tiêu").font = Font(name="Arial", size=10, italic=True)
    
    headers_single = ["STT", "Tên Đơn vị", "Mã Đơn vị", "Bộ sổ .CS cha", "Số BC Chưa Duyệt", "Số BC Đã Duyệt", "Tỷ lệ Hoàn thành", "Trạng thái"]
    for col_idx, h in enumerate(headers_single, 1):
        cell = ws_single.cell(4, col_idx, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border
        
    for r_idx, u in enumerate(units_data, 5):
        rate = u["completion_rate"]
        if rate >= 100.0:
            row_fill = fill_done
            st_font = font_done
            status_text = "Đã hoàn thành (100%)"
        elif rate > 0.0:
            row_fill = fill_partial
            st_font = font_partial
            status_text = "Hoàn thành một phần"
        else:
            row_fill = fill_zero
            st_font = font_zero
            status_text = "Chưa thực hiện (0%)"
            
        row_vals = [
            (r_idx - 4, align_center, font_normal, '@'),
            (u["com_name"], align_left, font_normal, '@'),
            (u["com_code"], align_center, font_normal, '@'),
            (u.get("parent_cs") or "-", align_center, font_normal, '@'),
            (f"{u['total_unapproved']}/{total_eval_count}", align_center, font_normal, '@'),
            (f"{u['total_approved']}/{total_eval_count}", align_center, font_normal, '@'),
            (rate / 100.0, align_center, st_font, '0.0%'),
            (status_text, align_center, st_font, '@'),
        ]
        
        for c_idx, (val, al, fnt, num_fmt) in enumerate(row_vals, 1):
            cell = ws_single.cell(r_idx, c_idx, val)
            cell.alignment = al
            cell.font = fnt
            cell.border = thin_border
            cell.fill = row_fill
            cell.number_format = num_fmt

    ws_single.column_dimensions['A'].width = 8
    ws_single.column_dimensions['B'].width = 45
    ws_single.column_dimensions['C'].width = 16
    ws_single.column_dimensions['D'].width = 18
    ws_single.column_dimensions['E'].width = 18
    ws_single.column_dimensions['F'].width = 18
    ws_single.column_dimensions['G'].width = 18
    ws_single.column_dimensions['H'].width = 24

    # Sheet 2: Báo cáo hợp nhất (.CS)
    if cs_units_data:
        ws_cs = wb.create_sheet(title="Báo cáo hợp nhất (.CS)")
        ws_cs.cell(1, 1, f"TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO HỢP NHẤT - CÁC BỘ SỔ (.CS) ({proj_name.upper()})").font = title_font
        ws_cs.cell(2, 1, f"Ngày xuất báo cáo: {datetime.now().strftime('%d/%m/%Y')} | Đánh giá {total_eval_count} chỉ tiêu").font = Font(name="Arial", size=10, italic=True)
        
        headers_cs = ["STT", "Tên Bộ Sổ Hợp Nhất", "Mã Bộ Sổ .CS", "Số BC Chưa Duyệt", "Số BC Đã Duyệt", "Tỷ lệ Hoàn thành", "Trạng thái"]
        for col_idx, h in enumerate(headers_cs, 1):
            cell = ws_cs.cell(4, col_idx, h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = align_center
            cell.border = thin_border
            
        for r_idx, u in enumerate(cs_units_data, 5):
            rate = u["completion_rate"]
            if rate >= 100.0:
                row_fill = fill_done
                st_font = font_done
                status_text = "Đã hoàn thành (100%)"
            elif rate > 0.0:
                row_fill = fill_partial
                st_font = font_partial
                status_text = "Hoàn thành một phần"
            else:
                row_fill = fill_zero
                st_font = font_zero
                status_text = "Chưa thực hiện (0%)"
                
            row_vals = [
                (r_idx - 4, align_center, font_normal, '@'),
                (u["com_name"], align_left, font_normal, '@'),
                (u["com_code"], align_center, font_normal, '@'),
                (f"{u['total_unapproved']}/{total_eval_count}", align_center, font_normal, '@'),
                (f"{u['total_approved']}/{total_eval_count}", align_center, font_normal, '@'),
                (rate / 100.0, align_center, st_font, '0.0%'),
                (status_text, align_center, st_font, '@'),
            ]
            
            for c_idx, (val, al, fnt, num_fmt) in enumerate(row_vals, 1):
                cell = ws_cs.cell(r_idx, c_idx, val)
                cell.alignment = al
                cell.font = fnt
                cell.border = thin_border
                cell.fill = row_fill
                cell.number_format = num_fmt

        ws_cs.column_dimensions['A'].width = 8
        ws_cs.column_dimensions['B'].width = 45
        ws_cs.column_dimensions['C'].width = 18
        ws_cs.column_dimensions['D'].width = 18
        ws_cs.column_dimensions['E'].width = 18
        ws_cs.column_dimensions['F'].width = 18
        ws_cs.column_dimensions['G'].width = 24

    # Sheet 3: Tổng hợp KPI
    ws_kpi = wb.create_sheet(title="Tổng hợp KPI")
    ws_kpi.cell(1, 1, f"TỔNG HỢP KPI TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO - {proj_name.upper()}").font = title_font
    ws_kpi.cell(2, 1, f"Ngày cập nhật: {datetime.now().strftime('%d/%m/%Y')}").font = Font(name="Arial", size=10, italic=True)

    kpi_headers = ["Chỉ số", "Báo cáo riêng (Đơn vị)", "Báo cáo hợp nhất (.CS)", "Tổng cộng"]
    for c_idx, h in enumerate(kpi_headers, 1):
        cell = ws_kpi.cell(4, c_idx, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = thin_border

    tot_single = len(units_data)
    tot_cs = len(cs_units_data)
    app_single = sum(u["total_approved"] for u in units_data)
    app_cs = sum(u["total_approved"] for u in cs_units_data)
    exp_single = tot_single * total_eval_count
    exp_cs = tot_cs * total_eval_count

    done_single = sum(1 for u in units_data if u["completion_rate"] >= 100.0)
    done_cs = sum(1 for u in cs_units_data if u["completion_rate"] >= 100.0)
    partial_single = sum(1 for u in units_data if 0 < u["completion_rate"] < 100.0)
    partial_cs = sum(1 for u in cs_units_data if 0 < u["completion_rate"] < 100.0)
    zero_single = sum(1 for u in units_data if u["completion_rate"] == 0.0)
    zero_cs = sum(1 for u in cs_units_data if u["completion_rate"] == 0.0)

    kpi_rows = [
        ("Tổng số đơn vị / bộ sổ", tot_single, tot_cs, tot_single + tot_cs),
        ("Tổng số chỉ tiêu đánh giá / đơn vị", total_eval_count, total_eval_count, "-"),
        ("Tổng số lượt báo cáo kỳ vọng", exp_single, exp_cs, exp_single + exp_cs),
        ("Số lượt báo cáo đã phê duyệt", app_single, app_cs, app_single + app_cs),
        ("Tỷ lệ hoàn thành phê duyệt", f"{(app_single/exp_single*100):.1f}%" if exp_single else "0%", f"{(app_cs/exp_cs*100):.1f}%" if exp_cs else "0%", f"{((app_single+app_cs)/(exp_single+exp_cs)*100):.1f}%" if (exp_single+exp_cs) else "0%"),
        ("Số đơn vị/bộ sổ Hoàn thành (100%)", done_single, done_cs, done_single + done_cs),
        ("Số đơn vị/bộ sổ Hoàn thành một phần", partial_single, partial_cs, partial_single + partial_cs),
        ("Số đơn vị/bộ sổ Chưa thực hiện (0%)", zero_single, zero_cs, zero_single + zero_cs),
        ("Số bộ sổ ADJ (Đã loại trừ)", "-", "-", "22"),
    ]

    for r_idx, row in enumerate(kpi_rows, 5):
        for c_idx, val in enumerate(row, 1):
            cell = ws_kpi.cell(r_idx, c_idx, val)
            cell.font = font_normal
            cell.border = thin_border
            cell.alignment = align_left if c_idx == 1 else align_center

    ws_kpi.column_dimensions['A'].width = 38
    ws_kpi.column_dimensions['B'].width = 26
    ws_kpi.column_dimensions['C'].width = 26
    ws_kpi.column_dimensions['D'].width = 20

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print(f"[SUCCESS] Đã sinh file Excel tiến độ phê duyệt tại: {output_path}")

def main():
    sys.stdout.reconfigure(encoding='utf-8')
    args = parse_args()
    proj_name = args.project
    
    workspace_root = os.getcwd()
    
    if args.input:
        input_path = args.input
    else:
        input_path = os.path.join(workspace_root, "Project", proj_name, "Input", "Result.xlsx")
        
    if args.output_dir:
        output_dir = args.output_dir
    else:
        output_dir = os.path.join(workspace_root, "Project", proj_name, "Output")
        
    today_str = datetime.now().strftime("%Y-%m-%d")
    output_filename = f"Bao_cao_tien_do_phe_duyet_{today_str}.html"
    output_filepath = os.path.join(output_dir, output_filename)
    
    print(f"--- PHÂN TÍCH TIẾN ĐỘ PHÊ DUYỆT BCTC & THUYẾT MINH ---")
    print(f"Dự án: {proj_name}")
    print(f"File đầu vào: {input_path}")
    print(f"File đầu ra: {output_filepath}")
    
    if not os.path.exists(input_path):
        print(f"[SKIP] Tệp đầu vào không tồn tại: {input_path}")
        return
        
    units_data, cs_units_data, total_eval_count, group_main, group_bs, group_pl = load_data(input_path)
    
    # 1. Sinh ảnh PNG bảng tiến độ cho các đơn vị đơn lẻ
    output_png_path = os.path.join(output_dir, f"Tien_do_phe_duyet_{proj_name}.png")
    generate_progress_png_image(units_data, total_eval_count, proj_name, output_png_path, title_col="Tên Đơn vị", code_col="Mã Đơn vị")
    
    # 2. Sinh ảnh PNG bảng tiến độ cho các bộ sổ hợp nhất .CS (nếu có)
    output_cs_png_path = os.path.join(output_dir, f"Tien_do_phe_duyet_CS_{proj_name}.png")
    if cs_units_data:
        generate_progress_png_image(cs_units_data, total_eval_count, proj_name, output_cs_png_path, title_col="Tên Bộ Sổ Hợp Nhất", code_col="Mã Bộ Sổ .CS")
        
    # 3. Mã hóa PNG sang Base64
    img_base64_single = None
    if os.path.exists(output_png_path):
        with open(output_png_path, "rb") as img_f:
            encoded_str = base64.b64encode(img_f.read()).decode("utf-8")
            img_base64_single = f"data:image/png;base64,{encoded_str}"
            
    img_base64_cs = None
    if cs_units_data and os.path.exists(output_cs_png_path):
        with open(output_cs_png_path, "rb") as img_f:
            encoded_str = base64.b64encode(img_f.read()).decode("utf-8")
            img_base64_cs = f"data:image/png;base64,{encoded_str}"
            
    # 4. Sinh file báo cáo HTML gộp
    generate_html_report(
        units_data, 
        cs_units_data, 
        total_eval_count, 
        group_main, 
        group_bs, 
        group_pl, 
        proj_name, 
        output_filepath, 
        deadline=args.deadline, 
        guideline=args.guideline,
        img_base64_single=img_base64_single,
        img_base64_cs=img_base64_cs
    )

    # 5. Sinh file Excel báo cáo tiến độ độc lập (.xlsx) nếu có cờ --export-excel
    output_xlsx_path = None
    if args.export_excel:
        output_xlsx_path = os.path.join(output_dir, f"Bao_cao_tien_do_phe_duyet_{proj_name}_{today_str}.xlsx")
        export_to_xlsx_file(
            units_data,
            cs_units_data,
            total_eval_count,
            group_main,
            group_bs,
            group_pl,
            proj_name,
            output_xlsx_path
        )

    # 6. Đồng bộ các tệp kết quả sang thư mục Output/{proj_name} (nếu có)
    alt_output_dir = os.path.join(workspace_root, "Output", proj_name)
    if os.path.exists(alt_output_dir) and os.path.abspath(alt_output_dir) != os.path.abspath(output_dir):
        sync_files = [p for p in [output_filepath, output_xlsx_path, output_png_path, output_cs_png_path] if p and os.path.exists(p)]
        for src_path in sync_files:
            dst_path = os.path.join(alt_output_dir, os.path.basename(src_path))
            try:
                shutil.copy2(src_path, dst_path)
                print(f"[SYNC] Đã đồng bộ sang: {dst_path}")
            except Exception as e:
                print(f"[WARN] Không thể đồng bộ sang {dst_path}: {e}")

if __name__ == "__main__":
    main()
