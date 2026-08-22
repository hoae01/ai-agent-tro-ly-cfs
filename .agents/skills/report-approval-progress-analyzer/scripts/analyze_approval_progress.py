#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Script phân tích tiến độ phê duyệt Báo cáo tài chính và Thuyết minh từ file Result.xlsx.
Xuất tệp báo cáo HTML gộp 3 phần theo đúng chuẩn thiết kế CFS.
"""

import os
import sys
import argparse
from datetime import datetime
import openpyxl
import base64

def parse_args():
    parser = argparse.ArgumentParser(description="Phân tích tiến độ phê duyệt BCTC & Thuyết minh từ Result.xlsx")
    parser.add_argument("--project", type=str, default="OAG", help="Mã dự án (vd: OAG, BCons, VIMC)")
    parser.add_argument("--input", type=str, default=None, help="Đường dẫn tới file Result.xlsx (tùy chọn)")
    parser.add_argument("--output-dir", type=str, default=None, help="Thư mục đầu ra (tùy chọn)")
    parser.add_argument("--deadline", type=str, default=None, help="Thời hạn phê duyệt (vd: 13/8/2026)")
    return parser.parse_args()

def is_single_unit(com_code):
    """
    Quy tắc lọc đơn vị:
    Chỉ giữ các đơn vị đơn lẻ. Loại bỏ các bộ sổ hợp nhất kết thúc bằng .CS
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
    Loại bỏ 3 chỉ tiêu: BS-MGTRP, PL-MGTRP, NOTE 01.
    Phân loại 34 chỉ tiêu còn lại thành 3 nhóm.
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
        if h_upper in ["BS-TT99", "PL-TT99", "CF-TT99", "BS_OPEN"]:
            group_main.append((idx, h_str))
        elif h_upper.startswith("NOTE BS-"):
            group_bs.append((idx, h_str))
        elif h_upper.startswith("NOTE PL-"):
            group_pl.append((idx, h_str))
        else:
            # Fallback if any other report column exists
            group_main.append((idx, h_str))
            
    return group_main, group_bs, group_pl

def find_parent_cs(com_code, all_codes):
    """
    Tìm mã bộ sổ hợp nhất .CS cha của một đơn vị đơn lẻ để kế thừa trạng thái phê duyệt.
    """
    code = str(com_code).strip()
    
    # 1. Khớp trực tiếp mã gốc: vd 006 -> 006.CS
    if f"{code}.CS" in all_codes:
        return f"{code}.CS"
        
    # 2. Khớp hậu tố _HO: vd Hanoia_HO -> Hanoia.CS, OAG_HO -> OAG.CS
    if code.endswith("_HO"):
        base = code[:-3]
        if f"{base}.CS" in all_codes:
            return f"{base}.CS"
        if f"{code}.CS" in all_codes:
            return f"{code}.CS"
            
    # 3. Khớp các trường hợp đặc thù dự án (như Tam Sơn, Viên Ba, Opal...):
    # Tam Sơn: TSHN, TSHCM -> TS.CS
    if code in ["TSHN", "TSHCM", "TS_HN", "TS_HCM"]:
        if "TS.CS" in all_codes:
            return "TS.CS"
            
    # Viên Ba: CN VB, VB_HO -> VB_HO.CS hoặc VB.CS
    if code in ["CN VB", "CN_VB", "VB_HO"]:
        if "VB_HO.CS" in all_codes:
            return "VB_HO.CS"
        if "VB.CS" in all_codes:
            return "VB.CS"
            
    # Opal: Opal Com, Opal_HO -> Opal.CS
    if code.startswith("Opal"):
        if "Opal.CS" in all_codes:
            return "Opal.CS"
            
    # Khớp tiền tố tổng quát có dấu phân cách
    for cs in all_codes:
        if cs.endswith(".CS") and not cs.startswith("ADJ@"):
            base = cs[:-3]
            if code == base or code.startswith(base + "_") or code.startswith(base + " "):
                return cs
                
    return None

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
    
    # Quét toàn bộ dữ liệu thô của tất cả các hàng (bao gồm cả .CS)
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
    all_unit_codes = list(all_rows.keys())
    
    for com_code, cell_map in all_rows.items():
        if not is_single_unit(com_code):
            continue
            
        com_name = row_names.get(com_code, com_code)
        parent_cs = find_parent_cs(com_code, all_unit_codes)
        parent_cell_map = all_rows.get(parent_cs, {}) if parent_cs else {}
        
        # Parse approval status với rule kế thừa từ đơn vị .CS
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
    
    return units_data, total_eval_count, group_main, group_bs, group_pl

def generate_html_report(units_data, total_eval_count, group_main, group_bs, group_pl, proj_name, output_filepath, deadline=None, img_base64=None):
    print(f"generate_html_report received img_base64 len: {len(img_base64) if img_base64 else 0}")
    report_date_str = datetime.now().strftime("%d/%m/%Y")
    deadline_str = deadline if deadline else "14/8/2026"
    guideline_url = "https://docs.google.com/spreadsheets/d/1T7_V6ZWlyOhfVTzqIo53xvAXQE3cKzXZ/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true"
    
    img_section_html = f"""
    <!-- PHẦN 4: ẢNH BẢNG THỐNG KÊ TIẾN ĐỘ PHÊ DUYỆT THUYẾT MINH -->
    <div class="section-card">
        <div class="section-title">
            <span>🖼️ PHẦN 4: ẢNH BẢNG THỐNG KÊ TIẾN ĐỘ PHÊ DUYỆT THUYẾT MINH (Copy/Tải nhanh gửi khách hàng)</span>
            <div style="display: flex; gap: 10px; align-items: center;">
                <button class="copy-btn" onclick="copyProgressImageToClipboard('progressSummaryImg')" style="background-color: #107c41;">📋 Sao chép ảnh vào Clipboard (Ctrl+V)</button>
                <a href="{img_base64}" download="Tien_do_phe_duyet_{proj_name}.png" class="copy-btn" style="background-color: #1e3a8a; text-decoration: none; display: inline-flex; align-items: center;">📥 Tải ảnh PNG</a>
            </div>
        </div>
        <div style="text-align: center; background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 16px; overflow-x: auto;">
            <img id="progressSummaryImg" src="{img_base64}" alt="Ảnh Tiến độ Phê duyệt {proj_name}" style="max-width: 100%; height: auto; border: 1px solid #cbd5e1; border-radius: 4px; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.1);" />
        </div>
        <div class="rec-box" style="margin-top: 15px; background-color: #eff6ff; border-left-color: #3b82f6; color: #1e40af;">
            💡 <strong>Hướng dẫn:</strong> Bấm nút <strong>"📋 Sao chép ảnh vào Clipboard"</strong> để dán trực tiếp (Ctrl+V) ảnh bảng thống kê màu sắc trực quan vào Zalo, Viber, Teams hoặc Email gửi khách hàng. Hoặc nhấp chuột phải lên ảnh -> chọn <strong>Copy Image (Sao chép hình ảnh)</strong>.
        </div>
    </div>
""" if img_base64 else ""
    
    total_units = len(units_data)
    total_expected_reports = total_units * total_eval_count
    total_approved_all = sum(u["total_approved"] for u in units_data)
    total_unapproved_all = sum(u["total_unapproved"] for u in units_data)
    overall_completion_rate = (total_approved_all / total_expected_reports * 100.0) if total_expected_reports > 0 else 0.0
    uncompleted_units_count = sum(1 for u in units_data if u["total_unapproved"] > 0)
    
    # Top 5 units with most unapproved reports
    top_5_units = [u for u in units_data if u["total_unapproved"] > 0][:5]
    top_5_codes = set(u["com_code"] for u in top_5_units)
    
    # Text for Part 1 (Message) - Short & Concise
    top_units_clean_str = ", ".join([u["com_code"] for u in top_5_units]) if top_5_units else "Tất cả các đơn vị đã hoàn thành"
    
    message_text = f"""Kính gửi anh/chị kế toán Tập đoàn {proj_name},

Em xin gửi cập nhật tiến độ phê duyệt Báo cáo tài chính và Thuyết minh ngày {report_date_str}:

⚠️ Đơn vị trọng điểm cần tập trung đôn đốc phê duyệt: {top_units_clean_str}

Nhờ anh/chị tiếp tục đôn đốc các đơn vị rà soát và hoàn thiện phê duyệt các báo cáo còn thiếu.

Thời hạn: {deadline_str}

Trân trọng cảm ơn anh/chị.

Tài liệu hướng dẫn: {guideline_url}"""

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
            padding-bottom: 10px;
        }}

        .msg-box {{
            background-color: #f1f5f9;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            padding: 16px;
            font-size: 13px;
            white-space: pre-wrap;
            color: #334155;
            position: relative;
        }}

        .copy-btn {{
            background-color: var(--primary-color);
            color: white;
            border: none;
            padding: 6px 14px;
            border-radius: 6px;
            font-size: 12px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s;
        }}

        .copy-btn:hover {{
            background-color: var(--primary-light);
        }}

        /* KPI Cards */
        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
            gap: 16px;
            margin-bottom: 24px;
        }}

        .kpi-card {{
            background: #ffffff;
            border: 1px solid var(--border-color);
            border-radius: 10px;
            padding: 16px;
            text-align: center;
            box-shadow: 0 1px 4px rgba(0,0,0,0.03);
        }}

        .kpi-value {{
            font-size: 26px;
            font-weight: 700;
            color: var(--primary-color);
            margin-top: 4px;
        }}

        .kpi-label {{
            font-size: 12px;
            color: var(--text-muted);
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }}

        /* Tables */
        .table-responsive {{
            width: 100%;
            overflow-x: auto;
            margin-bottom: 16px;
        }}

        table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 13px;
            text-align: left;
        }}

        th {{
            background-color: #f1f5f9;
            color: #334155;
            font-weight: 700;
            padding: 10px 12px;
            border: 1px solid var(--border-color);
        }}

        td {{
            padding: 10px 12px;
            border: 1px solid var(--border-color);
            vertical-align: top;
        }}

        tr.top-highlight {{
            background-color: #fffbe6 !important;
            font-weight: 600;
        }}

        tr:nth-child(even) {{
            background-color: #fafafa;
        }}

        /* Badge tags */
        .badge {{
            display: inline-block;
            padding: 3px 8px;
            border-radius: 4px;
            font-size: 11px;
            font-weight: 600;
            margin: 2px;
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

        .unit-cell {{
            white-space: nowrap;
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

        .btn-excel {{
            background-color: #16a34a;
            color: white;
            border: none;
            padding: 8px 16px;
            border-radius: 6px;
            font-size: 13px;
            font-weight: 600;
            cursor: pointer;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }}

        .btn-excel:hover {{
            background-color: #15803d;
        }}

        .dropdown-container {{
            position: relative;
            display: inline-block;
        }}

        .filter-btn {{
            background-color: #ffffff;
            border: 1px solid #cbd5e1;
            color: #334155;
            padding: 8px 14px;
            border-radius: 6px;
            font-size: 13px;
            font-weight: 600;
            cursor: pointer;
            display: inline-flex;
            align-items: center;
            gap: 6px;
            transition: all 0.2s;
        }}

        .filter-btn:hover {{
            background-color: #f1f5f9;
            border-color: #94a3b8;
        }}

        .dropdown-panel {{
            display: none;
            position: absolute;
            right: 0;
            top: 100%;
            margin-top: 6px;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.1), 0 4px 6px -2px rgba(0, 0, 0, 0.05);
            border-radius: 8px;
            padding: 12px 16px;
            z-index: 100;
            min-width: 210px;
        }}

        .dropdown-panel label {{
            display: flex;
            align-items: center;
            gap: 8px;
            margin-bottom: 8px;
            font-size: 13px;
            cursor: pointer;
            color: #334155;
        }}

        .dropdown-panel label:last-child {{
            margin-bottom: 0;
        }}

        .dropdown-panel input[type="checkbox"] {{
            cursor: pointer;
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
        <div class="msg-box" id="msgContent">{message_text}</div>
    </div>

    <!-- PHẦN 2: BÁO CÁO CHI TIẾT CÁC ĐƠN VỊ -->
    <div class="section-card">
        <div class="section-title">
            <span>PHẦN 2: BÁO CÁO CHI TIẾT TIẾN ĐỘ CÁC ĐƠN VỊ</span>
        </div>

        <!-- KPI Grid -->
        <div class="kpi-grid">
            <div class="kpi-card">
                <div class="kpi-label">Tổng số đơn vị đơn lẻ</div>
                <div class="kpi-value">{total_units}</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Tổng số BC & Thuyết minh</div>
                <div class="kpi-value">{total_expected_reports}</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Đã hoàn thành phê duyệt</div>
                <div class="kpi-value" style="color: #166534;">{total_approved_all} ({overall_completion_rate:.1f}%)</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Đơn vị chưa xong 100%</div>
                <div class="kpi-value" style="color: #991b1b;">{uncompleted_units_count}</div>
            </div>
        </div>

        <!-- Table Group 1: BCTC Chính -->
        <h3 style="font-size: 15px; color: var(--primary-color); margin: 20px 0 10px 0;">I. Nhóm Báo cáo Tài chính chính (BS, PL, CF, BS_OPEN)</h3>
        <div class="table-responsive">
            <table>
                <thead>
                    <tr>
                        <th style="width: 25%;">Đơn vị</th>
                        <th style="width: 15%; text-align: center;">Số BC chưa duyệt</th>
                        <th style="width: 30%;">Danh sách BC chưa phê duyệt</th>
                        <th style="width: 30%;">Danh sách BC đã phê duyệt</th>
                    </tr>
                </thead>
                <tbody>
"""

    # Generate rows for Group 1
    for u in units_data:
        is_top = u["com_code"] in top_5_codes
        row_class = ' class="top-highlight"' if is_top else ''
        icon_str = '⭐&nbsp;' if is_top else ''
        
        unapp_badges = "".join([f'<span class="badge badge-danger">{item}</span>' for item in u["unapproved_main"]]) or '<span class="badge badge-success">Đã hoàn thành</span>'
        app_badges = "".join([f'<span class="badge badge-success">{item}</span>' for item in u["approved_main"]]) or '<span class="text-muted" style="font-size:11px;">Chưa có</span>'
        
        html_content += f"""
                    <tr{row_class}>
                        <td class="unit-cell">{icon_str}{u['com_name']} ({u['com_code']})</td>
                        <td style="text-align: center; font-weight: bold; color: {'#991b1b' if len(u['unapproved_main']) > 0 else '#166534'};">{len(u['unapproved_main'])}/4</td>
                        <td>{unapp_badges}</td>
                        <td>{app_badges}</td>
                    </tr>"""

    html_content += """
                </tbody>
            </table>
        </div>
        <div class="rec-box">
            📌 <strong>Khuyến nghị Nhóm I:</strong> Các đơn vị chưa phê duyệt đủ BCTC chính (BS, PL, CF) cần ưu tiên kiểm tra cân đối số dư và trình ký phê duyệt trước để làm cơ sở cho BCTC hợp nhất.
        </div>

        <!-- Table Group 2: Thuyết minh BS -->
        <h3 style="font-size: 15px; color: var(--primary-color); margin: 24px 0 10px 0;">II. Nhóm Thuyết minh Bảng cân đối kế toán (NOTE BS-*)</h3>
        <div class="table-responsive">
            <table>
                <thead>
                    <tr>
                        <th style="width: 25%;">Đơn vị</th>
                        <th style="width: 15%; text-align: center;">Số TM chưa duyệt</th>
                        <th style="width: 30%;">Danh sách TM chưa phê duyệt</th>
                        <th style="width: 30%;">Danh sách TM đã phê duyệt</th>
                    </tr>
                </thead>
                <tbody>
"""

    # Generate rows for Group 2
    for u in units_data:
        is_top = u["com_code"] in top_5_codes
        row_class = ' class="top-highlight"' if is_top else ''
        icon_str = '⭐&nbsp;' if is_top else ''
        
        unapp_badges = "".join([f'<span class="badge badge-danger">{item}</span>' for item in u["unapproved_bs"]]) or '<span class="badge badge-success">Đã hoàn thành</span>'
        app_badges = "".join([f'<span class="badge badge-success">{item}</span>' for item in u["approved_bs"]]) or '<span class="text-muted" style="font-size:11px;">Chưa có</span>'
        
        html_content += f"""
                    <tr{row_class}>
                        <td class="unit-cell">{icon_str}{u['com_name']} ({u['com_code']})</td>
                        <td style="text-align: center; font-weight: bold; color: {'#991b1b' if len(u['unapproved_bs']) > 0 else '#166534'};">{len(u['unapproved_bs'])}/{len(group_bs)}</td>
                        <td>{unapp_badges}</td>
                        <td>{app_badges}</td>
                    </tr>"""

    html_content += f"""
                </tbody>
            </table>
        </div>
        <div class="rec-box">
            📌 <strong>Khuyến nghị Nhóm II:</strong> Đối soát kỹ số liệu Thuyết minh BS với Bảng cân đối kế toán chi tiết, đảm bảo tổng các khoản mục thuyết minh khớp với chỉ tiêu trên BS.
        </div>

        <!-- Table Group 3: Thuyết minh PL -->
        <h3 style="font-size: 15px; color: var(--primary-color); margin: 24px 0 10px 0;">III. Nhóm Thuyết minh Báo cáo Kết quả kinh doanh (NOTE PL-*)</h3>
        <div class="table-responsive">
            <table>
                <thead>
                    <tr>
                        <th style="width: 25%;">Đơn vị</th>
                        <th style="width: 15%; text-align: center;">Số TM chưa duyệt</th>
                        <th style="width: 30%;">Danh sách TM chưa phê duyệt</th>
                        <th style="width: 30%;">Danh sách TM đã phê duyệt</th>
                    </tr>
                </thead>
                <tbody>
"""

    # Generate rows for Group 3
    for u in units_data:
        is_top = u["com_code"] in top_5_codes
        row_class = ' class="top-highlight"' if is_top else ''
        icon_str = '⭐&nbsp;' if is_top else ''
        
        unapp_badges = "".join([f'<span class="badge badge-danger">{item}</span>' for item in u["unapproved_pl"]]) or '<span class="badge badge-success">Đã hoàn thành</span>'
        app_badges = "".join([f'<span class="badge badge-success">{item}</span>' for item in u["approved_pl"]]) or '<span class="text-muted" style="font-size:11px;">Chưa có</span>'
        
        html_content += f"""
                    <tr{row_class}>
                        <td class="unit-cell">{icon_str}{u['com_name']} ({u['com_code']})</td>
                        <td style="text-align: center; font-weight: bold; color: {'#991b1b' if len(u['unapproved_pl']) > 0 else '#166534'};">{len(u['unapproved_pl'])}/{len(group_pl)}</td>
                        <td>{unapp_badges}</td>
                        <td>{app_badges}</td>
                    </tr>"""

    html_content += f"""
                </tbody>
            </table>
        </div>
        <div class="rec-box">
            📌 <strong>Khuyến nghị Nhóm III:</strong> Đôn đốc các đơn vị cập nhật đầy đủ các chi tiết doanh thu, chi phí, thuế TNDN để hoàn tất phê duyệt gói Thuyết minh PL.
        </div>
    </div>

    <!-- PHẦN 3: THỐNG KÊ ĐƠN VỊ CHẬM TIẾN ĐỘ -->
    <div class="section-card">
        <div class="section-title">
            <span>PHẦN 3: THỐNG KÊ ĐƠN VỊ CHẬM TIẾN ĐỘ PHÊ DUYỆT NHẤT</span>
            <div style="display: flex; gap: 10px; align-items: center;">
                <div class="dropdown-container">
                    <button class="filter-btn" onclick="toggleColumnPanel(event)">⚙️ Ẩn/Hiện cột ▼</button>
                    <div id="columnPanel" class="dropdown-panel" onclick="event.stopPropagation()">
                        <div style="font-weight: bold; margin-bottom: 10px; font-size: 13px; color: #1e293b; border-bottom: 1px solid #e2e8f0; padding-bottom: 6px;">Tùy chọn cột trình bày:</div>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(0, this.checked)"> STT</label>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(1, this.checked)"> Tên Đơn vị</label>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(2, this.checked)"> Mã Đơn vị</label>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(3, this.checked)"> Số BC Chưa Duyệt</label>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(4, this.checked)"> Số BC Đã Duyệt</label>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(5, this.checked)"> Tỷ lệ Hoàn thành</label>
                        <label><input type="checkbox" checked onchange="toggleTableColumn(6, this.checked)"> Trạng thái</label>
                    </div>
                </div>
                <button class="btn-excel" onclick="exportExcel()">📊 Xuất Excel (CSV)</button>
            </div>
        </div>

        <div class="table-responsive">
            <table id="statsTable">
                <thead>
                    <tr>
                        <th style="width: 6%; text-align: center;">STT</th>
                        <th style="width: 28%;">Tên Đơn vị</th>
                        <th style="width: 14%;">Mã Đơn vị</th>
                        <th style="width: 14%; text-align: center;">Số BC Chưa Duyệt</th>
                        <th style="width: 14%; text-align: center;">Số BC Đã Duyệt</th>
                        <th style="width: 12%; text-align: center;">Tỷ lệ Hoàn thành</th>
                        <th style="width: 12%; text-align: center;">Trạng thái</th>
                    </tr>
                </thead>
                <tbody>
"""

    for idx, u in enumerate(units_data, 1):
        is_top = u["com_code"] in top_5_codes
        row_class = ' class="top-highlight"' if is_top else ''
        status_badge = '<span class="badge badge-danger">⚠️ Cần đôn đốc</span>' if is_top else (
            '<span class="badge badge-warning">Chưa hoàn thành</span>' if u["total_unapproved"] > 0 else '<span class="badge badge-success">✓ Hoàn thành</span>'
        )
        
        html_content += f"""
                    <tr{row_class}>
                        <td style="text-align: center;">{idx}</td>
                        <td class="unit-cell">{'⭐&nbsp;' if is_top else ''}{u['com_name']}</td>
                        <td style="font-family: monospace;">{u['com_code']}</td>
                        <td style="text-align: center; font-weight: bold; color: {'#991b1b' if u['total_unapproved'] > 0 else '#166534'}; mso-number-format:'\\@';">{u['total_unapproved']}/{total_eval_count}</td>
                        <td style="text-align: center; color: #166534; mso-number-format:'\\@';">{u['total_approved']}/{total_eval_count}</td>
                        <td style="text-align: center; font-weight: bold;">{u['completion_rate']:.1f}%</td>
                        <td style="text-align: center;">{status_badge}</td>
                    </tr>"""

    html_content += f"""
                </tbody>
            </table>
        </div>

        <div class="rec-box" style="background-color: #fffbe6; border-left-color: #f59e0b; color: #b45309;">
            💡 <strong>Ghi chú:</strong> Danh sách trên được sắp xếp giảm dần theo số lượng báo cáo/thuyết minh chưa phê duyệt. Các đơn vị thuộc Top 5 chậm nhất được đánh dấu icon ⭐ để Tập đoàn tập trung đôn đốc xử lý.
        </div>
    </div>

{img_section_html}

</div>

<script>
function copyMessage() {{
    const msgText = document.getElementById('msgContent').innerText;
    navigator.clipboard.writeText(msgText).then(() => {{
        alert('Đã sao chép nội dung tin nhắn gửi Tập đoàn!');
    }}).catch(err => {{
        alert('Không thể sao chép tự động. Vui lòng chọn và sao chép thủ công.');
    }});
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
                alert('Trình duyệt không cho phép sao chép tự động qua nút bấm. Bạn vui lòng nhấp chuột phải lên hình ảnh bên dưới và chọn "Copy Image" (Sao chép hình ảnh) để gửi khách hàng.');
            }}
        }}, 'image/png');
    }} catch (err) {{
        alert('Lỗi sao chép ảnh: ' + err.message);
    }}
}}

function toggleColumnPanel(e) {{
    if (e) e.stopPropagation();
    const panel = document.getElementById('columnPanel');
    if (panel) {{
        panel.style.display = panel.style.display === 'block' ? 'none' : 'block';
    }}
}}

document.addEventListener('click', function() {{
    const panel = document.getElementById('columnPanel');
    if (panel) panel.style.display = 'none';
}});

function toggleTableColumn(colIndex, isChecked) {{
    const table = document.getElementById('statsTable');
    if (!table) return;
    
    const headers = table.querySelectorAll('thead th');
    if (headers[colIndex]) {{
        headers[colIndex].style.display = isChecked ? '' : 'none';
    }}
    
    const rows = table.querySelectorAll('tbody tr');
    rows.forEach(row => {{
        const cells = row.querySelectorAll('td');
        if (cells[colIndex]) {{
            cells[colIndex].style.display = isChecked ? '' : 'none';
        }}
    }});
}}

function exportExcel() {{
    const table = document.getElementById('statsTable');
    if (!table) return;
    
    let htmlContent = `<html xmlns:o="urn:schemas-microsoft-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head>
    <meta charset="utf-8">
    <style>
        table {{ border-collapse: collapse; width: 100%; font-family: Arial, sans-serif; font-size: 12px; }}
        th {{ background-color: #1E3A8A; color: white; font-weight: bold; padding: 8px; border: 1px solid #CBD5E1; text-align: center; }}
        td {{ padding: 8px; border: 1px solid #CBD5E1; text-align: center; }}
    </style>
</head>
<body>
    <h3 style="color: #1E3A8A;">BÁO CÁO TIẾN ĐỘ PHÊ DUYỆT BÁO CÁO TÀI CHÍNH & THUYẾT MINH - {proj_name}</h3>
    <p>Ngày xuất báo cáo: {report_date_str}</p>
    <table>
        <thead>
            <tr>
                <th style="width: 50px;">STT</th>
                <th style="width: 250px; text-align: left;">Tên Đơn vị</th>
                <th style="width: 120px;">Mã Đơn vị</th>
                <th style="width: 130px;">Số BC Chưa Duyệt</th>
                <th style="width: 130px;">Số BC Đã Duyệt</th>
                <th style="width: 130px;">Tỷ lệ Hoàn thành</th>
                <th style="width: 160px;">Trạng thái</th>
            </tr>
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
    link.setAttribute('download', 'Tien_do_phe_duyet_{proj_name}_{report_date_str.replace("/", "_")}.xls');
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

from PIL import Image, ImageDraw, ImageFont

def generate_progress_png_image(units_data, total_eval_count, proj_name, output_png_path):
    cols = [
        ("STT", 50, "center"),
        ("Tên Đơn vị", 520, "left"),
        ("Mã Đơn vị", 130, "center"),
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
    
    font_bold_13 = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 13)
    font_bold_12 = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 12)
    font_bold_11 = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 11)
    font_regular = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 13)
    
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
            (str(idx), cols[0][1], cols[0][2], True),
            (u["com_name"], cols[1][1], cols[1][2], True),
            (u["com_code"], cols[2][1], cols[2][2], True),
            (f"{u['total_approved']}/{total_eval_count}", cols[3][1], cols[3][2], True),
            (f"{rate:.1f}%", cols[4][1], cols[4][2], True),
            (status_text, cols[5][1], cols[5][2], True)
        ]
        
        cell_x = 0
        for col_idx, (val_str, col_w, align, is_bld) in enumerate(row_values):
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
        
    units_data, total_eval_count, group_main, group_bs, group_pl = load_data(input_path)
    
    # 1. Generate PNG image table
    output_png_path = os.path.join(output_dir, f"Tien_do_phe_duyet_{proj_name}.png")
    generate_progress_png_image(units_data, total_eval_count, proj_name, output_png_path)
    
    # 2. Encode PNG to Base64
    img_base64 = None
    if os.path.exists(output_png_path):
        with open(output_png_path, "rb") as img_f:
            encoded_str = base64.b64encode(img_f.read()).decode("utf-8")
            img_base64 = f"data:image/png;base64,{encoded_str}"
            
    # 3. Generate HTML report with PHẦN 4
    generate_html_report(units_data, total_eval_count, group_main, group_bs, group_pl, proj_name, output_filepath, deadline=args.deadline, img_base64=img_base64)

if __name__ == "__main__":
    main()
