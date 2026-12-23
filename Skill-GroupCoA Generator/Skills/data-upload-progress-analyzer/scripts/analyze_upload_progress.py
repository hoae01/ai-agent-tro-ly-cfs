#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Script phân tích tiến độ Upload dữ liệu của các đơn vị dự án SGC (Saigon Co.op).
Đọc file Status_Company.xlsx từ thư mục Input, phân loại 5 phân hệ dữ liệu (TB, AP, AR, SAL, PUR),
đánh giá 130 đơn vị đơn lẻ theo 3 khối (A, B, C) và xuất báo cáo HTML gộp 3 phần chuẩn CFS UI/UX.
"""

import os
import sys
import io
import argparse
from datetime import datetime
import openpyxl

# Thiết lập UTF-8 output cho console
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

def parse_args():
    parser = argparse.ArgumentParser(description="Phân tích tiến độ Upload dữ liệu dự án SGC")
    parser.add_argument("--project", type=str, default="SGC", help="Mã dự án (vd: SGC)")
    parser.add_argument("--input", type=str, default=None, help="Đường dẫn file Status_Company.xlsx")
    parser.add_argument("--output-dir", type=str, default=None, help="Thư mục xuất báo cáo")
    parser.add_argument("--deadline", type=str, default="09/10/2026", help="Thời hạn hoàn thành upload (vd: 09/10/2026)")
    parser.add_argument("--report-date", type=str, default=None, help="Ngày lập báo cáo (YYYY-MM-DD)")
    parser.add_argument("--export-excel", action="store_true", default=False, help="Tùy chọn xuất file Excel độc lập (mặc định: Không xuất, chỉ xuất HTML)")
    return parser.parse_args()

def get_block_info(code):
    """
    Phân loại khối đơn vị dựa theo tiền tố mã đơn vị:
    - Khối A: Chi nhánh Văn phòng Liên hiệp (Co.opMart nội đô & Đông Nam Bộ)
    - Khối B: Chi nhánh Co.opMart các tỉnh / thành
    - Khối C: Các Công ty con / Liên kết trong hệ sinh thái Saigon Co.op
    """
    code_upper = str(code).strip().upper()
    if code_upper.startswith("A"):
        return "Khối A", "Chi nhánh VP Liên hiệp"
    elif code_upper.startswith("B"):
        return "Khối B", "Chi nhánh Co.opMart tỉnh"
    elif code_upper.startswith("C"):
        return "Khối C", "Công ty con & Liên kết"
    return "Khối khác", "Đơn vị thành viên"

def load_data(file_path):
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Không tìm thấy tệp đầu vào: {file_path}")

    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb["Data"] if "Data" in wb.sheetnames else wb.active

    # Thu thập metadata nếu có
    metadata = {}
    if "Info" in wb.sheetnames:
        info_ws = wb["Info"]
        for r in range(1, info_ws.max_row + 1):
            k = info_ws.cell(r, 1).value
            v = info_ws.cell(r, 2).value
            if k:
                metadata[str(k).strip().rstrip(":")] = str(v).strip() if v else ""

    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    # Headers: Code, Name, TB, AP, AR, SAL, PUR

    all_units = []
    cs_nodes = []

    for r in range(2, ws.max_row + 1):
        code = ws.cell(r, 1).value
        name = ws.cell(r, 2).value
        if not code:
            continue
        code_str = str(code).strip()
        name_str = str(name).strip() if name else code_str

        # Đọc 5 phân hệ
        tb_val = str(ws.cell(r, 3).value or '').strip()
        ap_val = str(ws.cell(r, 4).value or '').strip()
        ar_val = str(ws.cell(r, 5).value or '').strip()
        sal_val = str(ws.cell(r, 6).value or '').strip()
        pur_val = str(ws.cell(r, 7).value or '').strip()

        # Kiểm tra .CS (bộ sổ hợp nhất)
        if code_str.upper().endswith(".CS") or ".CS" in code_str.upper():
            cs_nodes.append({
                "code": code_str,
                "name": name_str
            })
            continue

        tb_num = 1 if tb_val == '1' else 0
        ap_num = 1 if ap_val == '1' else 0
        ar_num = 1 if ar_val == '1' else 0
        sal_num = 1 if sal_val == '1' else 0
        pur_num = 1 if pur_val == '1' else 0

        uploaded_count = tb_num + ap_num + ar_num + sal_num + pur_num
        rate_pct = round(uploaded_count / 5.0 * 100, 1)

        if uploaded_count == 5:
            status = "Hoàn thành (100%)"
            status_code = "COMPLETED"
        elif uploaded_count > 0:
            status = f"Đang thực hiện ({uploaded_count}/5)"
            status_code = "IN_PROGRESS"
        else:
            status = "Chưa thực hiện (0%)"
            status_code = "NOT_STARTED"

        block_code, block_name = get_block_info(code_str)

        all_units.append({
            "code": code_str,
            "name": name_str,
            "block_code": block_code,
            "block_name": block_name,
            "tb": tb_num,
            "ap": ap_num,
            "ar": ar_num,
            "sal": sal_num,
            "pur": pur_num,
            "uploaded_count": uploaded_count,
            "rate_pct": rate_pct,
            "status": status,
            "status_code": status_code
        })

    wb.close()
    return all_units, cs_nodes, metadata

def calculate_statistics(units):
    total_units = len(units)
    total_required = total_units * 5

    tb_uploaded = sum(u["tb"] for u in units)
    ap_uploaded = sum(u["ap"] for u in units)
    ar_uploaded = sum(u["ar"] for u in units)
    sal_uploaded = sum(u["sal"] for u in units)
    pur_uploaded = sum(u["pur"] for u in units)

    total_uploaded = tb_uploaded + ap_uploaded + ar_uploaded + sal_uploaded + pur_uploaded
    total_not_uploaded = total_required - total_uploaded
    overall_rate = round(total_uploaded / total_required * 100, 2) if total_required > 0 else 0.0

    completed_units = [u for u in units if u["status_code"] == "COMPLETED"]
    in_progress_units = [u for u in units if u["status_code"] == "IN_PROGRESS"]
    not_started_units = [u for u in units if u["status_code"] == "NOT_STARTED"]

    # Thống kê theo khối
    block_definitions = [
        ("Khối A", "Chi nhánh VP Liên hiệp"),
        ("Khối B", "Chi nhánh Co.opMart tỉnh"),
        ("Khối C", "Công ty con & Liên kết")
    ]
    blocks = {
        b_code: {
            "name": b_name,
            "total": 0,
            "tb": 0, "ap": 0, "ar": 0, "sal": 0, "pur": 0,
            "uploaded": 0,
            "completed": 0,
            "in_progress": 0,
            "not_started": 0
        }
        for b_code, b_name in block_definitions
    }
    for u in units:
        b = u["block_code"]
        if b not in blocks:
            blocks[b] = {
                "name": u["block_name"],
                "total": 0,
                "tb": 0, "ap": 0, "ar": 0, "sal": 0, "pur": 0,
                "uploaded": 0,
                "completed": 0,
                "in_progress": 0,
                "not_started": 0
            }
        blocks[b]["total"] += 1
        blocks[b]["tb"] += u["tb"]
        blocks[b]["ap"] += u["ap"]
        blocks[b]["ar"] += u["ar"]
        blocks[b]["sal"] += u["sal"]
        blocks[b]["pur"] += u["pur"]
        blocks[b]["uploaded"] += u["uploaded_count"]
        if u["status_code"] == "COMPLETED":
            blocks[b]["completed"] += 1
        elif u["status_code"] == "IN_PROGRESS":
            blocks[b]["in_progress"] += 1
        else:
            blocks[b]["not_started"] += 1

    for b, data in blocks.items():
        req = data["total"] * 5
        data["rate_pct"] = round(data["uploaded"] / req * 100, 1) if req > 0 else 0.0

    # Thống kê theo phân hệ
    modules = [
        {
            "code": "TB",
            "name": "Bảng cân đối số phát sinh (Trial Balance)",
            "desc": "Dữ liệu cân đối phát sinh và số dư tài khoản của đơn vị",
            "uploaded": tb_uploaded,
            "not_uploaded": total_units - tb_uploaded,
            "rate_pct": round(tb_uploaded / total_units * 100, 1),
            "units_uploaded": [u["code"] for u in units if u["tb"] == 1],
            "recommendation": f"Đôn đốc {total_units - tb_uploaded} đơn vị còn lại kết xuất và upload Bảng cân đối phát sinh kịp thời hạn."
        },
        {
            "code": "AP",
            "name": "Công nợ Phải trả nội bộ (Intercompany AP)",
            "desc": "Chi tiết số dư và phát sinh công nợ phải trả giữa các đơn vị thành viên",
            "uploaded": ap_uploaded,
            "not_uploaded": total_units - ap_uploaded,
            "rate_pct": round(ap_uploaded / total_units * 100, 1),
            "units_uploaded": [u["code"] for u in units if u["ap"] == 1],
            "recommendation": f"Yêu cầu {total_units - ap_uploaded} đơn vị còn lại đối chiếu và tải dữ liệu công nợ phải trả nội bộ để phục vụ khử trùng AP."
        },
        {
            "code": "AR",
            "name": "Công nợ Phải thu nội bộ (Intercompany AR)",
            "desc": "Chi tiết số dư và phát sinh công nợ phải thu giữa các đơn vị thành viên",
            "uploaded": ar_uploaded,
            "not_uploaded": total_units - ar_uploaded,
            "rate_pct": round(ar_uploaded / total_units * 100, 1),
            "units_uploaded": [u["code"] for u in units if u["ar"] == 1],
            "recommendation": f"Đôn đốc {total_units - ar_uploaded} đơn vị còn lại tải lên dữ liệu phải thu nội bộ để đối chiếu chéo AR vs AP giữa các cặp đơn vị."
        },
        {
            "code": "SAL",
            "name": "Doanh thu bán hàng nội bộ (Intercompany Sales)",
            "desc": "Chi tiết hóa đơn, chứng từ bán hàng và cung cấp dịch vụ nội bộ",
            "uploaded": sal_uploaded,
            "not_uploaded": total_units - sal_uploaded,
            "rate_pct": round(sal_uploaded / total_units * 100, 1),
            "units_uploaded": [u["code"] for u in units if u["sal"] == 1],
            "recommendation": f"Đẩy nhanh tiến độ upload doanh thu nội bộ cho {total_units - sal_uploaded} đơn vị phục vụ đối soát Sales vs Purchase."
        },
        {
            "code": "PUR",
            "name": "Chi phí mua hàng nội bộ (Intercompany Purchase)",
            "desc": "Chi tiết hóa đơn mua hàng hóa, vật tư và sử dụng dịch vụ nội bộ",
            "uploaded": pur_uploaded,
            "not_uploaded": total_units - pur_uploaded,
            "rate_pct": round(pur_uploaded / total_units * 100, 1),
            "units_uploaded": [u["code"] for u in units if u["pur"] == 1],
            "recommendation": f"Hoàn tất upload chi phí mua hàng nội bộ cho {total_units - pur_uploaded} đơn vị để khử trùng doanh thu - giá vốn hợp nhất."
        }
    ]

    return {
        "total_units": total_units,
        "total_required": total_required,
        "total_uploaded": total_uploaded,
        "total_not_uploaded": total_not_uploaded,
        "overall_rate": overall_rate,
        "completed_count": len(completed_units),
        "in_progress_count": len(in_progress_units),
        "not_started_count": len(not_started_units),
        "completed_units": completed_units,
        "in_progress_units": in_progress_units,
        "not_started_units": not_started_units,
        "blocks": blocks,
        "modules": modules
    }

def generate_html_report(units, cs_nodes, stats, metadata, deadline, report_date_str, project_name="SGC"):
    total_units = stats["total_units"]
    total_required = stats["total_required"]
    total_uploaded = stats["total_uploaded"]
    overall_rate = stats["overall_rate"]

    completed_units = stats["completed_units"]
    in_progress_units = stats["in_progress_units"]
    not_started_count = stats["not_started_count"]

    completed_count = len(completed_units)
    in_progress_count = len(in_progress_units)

    block_a_comp = stats['blocks'].get('Khối A', {}).get('completed', 0)
    block_a_inp = stats['blocks'].get('Khối A', {}).get('in_progress', 0)
    block_a_not = stats['blocks'].get('Khối A', {}).get('not_started', 0)
    block_a_tot = stats['blocks'].get('Khối A', {}).get('total', 0)

    block_b_comp = stats['blocks'].get('Khối B', {}).get('completed', 0)
    block_b_inp = stats['blocks'].get('Khối B', {}).get('in_progress', 0)
    block_b_not = stats['blocks'].get('Khối B', {}).get('not_started', 0)
    block_b_tot = stats['blocks'].get('Khối B', {}).get('total', 0)

    block_c_comp = stats['blocks'].get('Khối C', {}).get('completed', 0)
    block_c_inp = stats['blocks'].get('Khối C', {}).get('in_progress', 0)
    block_c_not = stats['blocks'].get('Khối C', {}).get('not_started', 0)
    block_c_tot = stats['blocks'].get('Khối C', {}).get('total', 0)

    # Link tài liệu hướng dẫn
    trialbal_url = "https://drive.google.com/file/d/1kX0aV0F7AojDDcdkpdRQdjNVNxi38DFY/view?usp=drive_link"
    pmkt_export_url = "https://docs.google.com/spreadsheets/d/1uchjyP3gik0zmqyKIKhXQACjdcKe6Rsi/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true"
    arap_url = "https://drive.google.com/file/d/1d6VDxxppTiNET-JEzVuAXobePYHI1Klm/view?usp=drive_link"
    manual_url = "https://drive.google.com/drive/u/0/folders/1IAnzf99Nyc_TjVvFlBsdzHq6BKm7r0tE"

    # Tin nhắn Phần 1 gửi Tập đoàn (Plain text formatted for Clipboard Copy Sanitization)
    raw_message = (
        f"Kính gửi anh/chị,\n"
        f"Em xin gửi cập nhật tiến độ Upload dữ liệu tài chính phục vụ CFS ngày {report_date_str}:\n"
        f"📊 Tổng quan: {completed_count + in_progress_count}/{total_units} đơn vị đã bắt đầu upload (Đã nộp: {total_uploaded}/{total_required} chỉ tiêu - Đạt {overall_rate}%).\n"
        f"✅ Đã hoàn thành 100% (5/5 phân hệ): {completed_count}/{total_units} đơn vị (Khối A: {block_a_comp}/{block_a_tot} ĐV, Khối B: {block_b_comp}/{block_b_tot} ĐV, Khối C: {block_c_comp}/{block_c_tot} ĐV).\n"
        f"⏳ Đang thực hiện: {in_progress_count}/{total_units} đơn vị (Khối A: {block_a_inp}/{block_a_tot} ĐV, Khối B: {block_b_inp}/{block_b_tot} ĐV, Khối C: {block_c_inp}/{block_c_tot} ĐV).\n"
        f"⚠️ Chưa thực hiện (0/5 phân hệ): {not_started_count}/{total_units} đơn vị (Khối A: {block_a_not}/{block_a_tot} ĐV, Khối B: {block_b_not}/{block_b_tot} ĐV, Khối C: {block_c_not}/{block_c_tot} ĐV).\n"
        f"⏰ Thời hạn hoàn thành upload dự kiến: {deadline}\n"
        f"Nhờ anh/chị tiếp tục rà soát, đôn đốc các đơn vị khẩn trương upload đầy đủ 5 phân hệ dữ liệu (TB, AP, AR, SAL, PUR) để kịp tiến độ đối soát giao dịch nội bộ và hợp nhất BCTC.\n"
        f"Trân trọng cảm ơn anh/chị.\n\n"
        f"Tài liệu hướng dẫn:\n"
        f"- Hướng dẫn điền dữ liệu TrialBal vào Template: {trialbal_url}\n"
        f"- Hướng dẫn xuất dữ liệu từ PMKT để điền vào Template: {pmkt_export_url}\n"
        f"- Hướng dẫn thu thập dữ liệu AR AP Sales Purchase: {arap_url}\n"
        f"- Thư viện hướng dẫn: {manual_url}"
    )
    # Mã hóa ngắt dòng cho data-raw-msg
    encoded_raw_msg = raw_message.replace("\r\n", "\n").replace("\n", "&#10;").replace('"', '&quot;')

    html_display_msg = (
        f"Kính gửi anh/chị,\n"
        f"Em xin gửi cập nhật tiến độ Upload dữ liệu tài chính phục vụ CFS ngày {report_date_str}:\n"
        f"📊 Tổng quan: {completed_count + in_progress_count}/{total_units} đơn vị đã bắt đầu upload (Đã nộp: {total_uploaded}/{total_required} chỉ tiêu - Đạt {overall_rate}%).\n"
        f"✅ Đã hoàn thành 100% (5/5 phân hệ): {completed_count}/{total_units} đơn vị (Khối A: {block_a_comp}/{block_a_tot} ĐV, Khối B: {block_b_comp}/{block_b_tot} ĐV, Khối C: {block_c_comp}/{block_c_tot} ĐV).\n"
        f"⏳ Đang thực hiện: {in_progress_count}/{total_units} đơn vị (Khối A: {block_a_inp}/{block_a_tot} ĐV, Khối B: {block_b_inp}/{block_b_tot} ĐV, Khối C: {block_c_inp}/{block_c_tot} ĐV).\n"
        f"⚠️ Chưa thực hiện (0/5 phân hệ): {not_started_count}/{total_units} đơn vị (Khối A: {block_a_not}/{block_a_tot} ĐV, Khối B: {block_b_not}/{block_b_tot} ĐV, Khối C: {block_c_not}/{block_c_tot} ĐV).\n"
        f"⏰ Thời hạn hoàn thành upload dự kiến: {deadline}\n"
        f"Nhờ anh/chị tiếp tục rà soát, đôn đốc các đơn vị khẩn trương upload đầy đủ 5 phân hệ dữ liệu (TB, AP, AR, SAL, PUR) để kịp tiến độ đối soát giao dịch nội bộ và hợp nhất BCTC.\n"
        f"Trân trọng cảm ơn anh/chị.\n\n"
        f"<strong>Tài liệu hướng dẫn:</strong>\n"
        f"- Hướng dẫn điền dữ liệu TrialBal vào Template: <a href=\"{trialbal_url}\" target=\"_blank\" style=\"color: #2563eb; text-decoration: underline;\">{trialbal_url}</a>\n"
        f"- Hướng dẫn xuất dữ liệu từ PMKT để điền vào Template: <a href=\"{pmkt_export_url}\" target=\"_blank\" style=\"color: #2563eb; text-decoration: underline;\">{pmkt_export_url}</a>\n"
        f"- Hướng dẫn thu thập dữ liệu AR AP Sales Purchase: <a href=\"{arap_url}\" target=\"_blank\" style=\"color: #2563eb; text-decoration: underline;\">{arap_url}</a>\n"
        f"- Thư viện hướng dẫn: <a href=\"{manual_url}\" target=\"_blank\" style=\"color: #2563eb; text-decoration: underline; font-weight: bold;\">CFS_MANUAL - Google Drive</a>"
    )

    # HTML code
    html = f"""<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Báo cáo Tiến độ Upload Dữ liệu - Saigon Co.op ({project_name})</title>
    <style>
        :root {{
            --primary-color: #1e3a8a;
            --primary-light: #2563eb;
            --primary-hover: #1d4ed8;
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
            padding: 24px;
        }}

        .container {{
            max-width: 1400px;
            margin: 0 auto;
        }}

        /* Header Card */
        .header {{
            background: linear-gradient(135deg, #1e3a8a 0%, #2563eb 100%);
            color: white;
            padding: 28px;
            border-radius: 12px;
            margin-bottom: 24px;
            box-shadow: 0 4px 14px rgba(30, 58, 138, 0.18);
            position: relative;
        }}

        .header-top {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 12px;
        }}

        .header h1 {{
            font-size: 24px;
            font-weight: 700;
            letter-spacing: -0.3px;
            display: flex;
            align-items: center;
            gap: 10px;
        }}

        .project-badge {{
            background-color: rgba(255, 255, 255, 0.22);
            padding: 4px 10px;
            border-radius: 6px;
            font-size: 13px;
            font-weight: 600;
            letter-spacing: 0.5px;
            text-transform: uppercase;
        }}

        .header-meta {{
            margin-top: 10px;
            font-size: 13px;
            opacity: 0.92;
            display: flex;
            gap: 20px;
            flex-wrap: wrap;
        }}

        .header-meta span {{
            display: flex;
            align-items: center;
            gap: 6px;
        }}

        /* Section Card */
        .section-card {{
            background: var(--card-bg);
            border-radius: 12px;
            border: 1px solid var(--border-color);
            padding: 24px;
            margin-bottom: 24px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.04);
        }}

        .section-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            border-bottom: 2px solid #eff6ff;
            padding-bottom: 14px;
            margin-bottom: 18px;
            flex-wrap: wrap;
            gap: 10px;
        }}

        .section-title {{
            font-size: 18px;
            font-weight: 700;
            color: var(--primary-color);
            display: flex;
            align-items: center;
            gap: 8px;
        }}

        /* Message Box */
        .msg-box {{
            background-color: #f8fafc;
            border: 1px solid #cbd5e1;
            border-left: 5px solid var(--primary-light);
            border-radius: 8px;
            padding: 18px;
            font-size: 13.5px;
            line-height: 1.6;
            white-space: pre-wrap;
            color: #334155;
            margin-bottom: 12px;
        }}

        .btn-copy {{
            background-color: var(--primary-color);
            color: white;
            border: none;
            padding: 8px 16px;
            border-radius: 6px;
            font-size: 13px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }}

        .btn-copy:hover {{
            background-color: var(--primary-hover);
        }}

        /* KPI Cards Grid */
        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
            gap: 16px;
            margin-bottom: 24px;
        }}

        .kpi-card {{
            background: #ffffff;
            border: 1px solid var(--border-color);
            border-radius: 10px;
            padding: 18px 14px;
            text-align: center;
            box-shadow: 0 1px 4px rgba(0,0,0,0.03);
            border-top: 4px solid var(--primary-color);
            transition: transform 0.2s;
        }}

        .kpi-card:hover {{
            transform: translateY(-2px);
            box-shadow: 0 4px 10px rgba(0,0,0,0.06);
        }}

        .kpi-card.success {{ border-top-color: #16a34a; }}
        .kpi-card.warning {{ border-top-color: #f59e0b; }}
        .kpi-card.danger {{ border-top-color: #dc2626; }}
        .kpi-card.info {{ border-top-color: #0284c7; }}

        .kpi-value {{
            font-size: 26px;
            font-weight: 700;
            color: var(--primary-color);
            margin: 6px 0 2px 0;
        }}

        .kpi-card.success .kpi-value {{ color: #16a34a; }}
        .kpi-card.warning .kpi-value {{ color: #d97706; }}
        .kpi-card.danger .kpi-value {{ color: #dc2626; }}
        .kpi-card.info .kpi-value {{ color: #0284c7; }}

        .kpi-label {{
            font-size: 11.5px;
            color: var(--text-muted);
            text-transform: uppercase;
            font-weight: 600;
            letter-spacing: 0.5px;
        }}

        .kpi-subtext {{
            font-size: 11px;
            color: #94a3b8;
            margin-top: 4px;
        }}

        /* Tables */
        .table-responsive {{
            width: 100%;
            overflow-x: auto;
            margin-bottom: 16px;
            border-radius: 8px;
            border: 1px solid var(--border-color);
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
            white-space: nowrap;
        }}

        td {{
            padding: 9px 12px;
            border: 1px solid var(--border-color);
            vertical-align: middle;
        }}

        tr:nth-child(even) {{
            background-color: #fafbfc;
        }}

        tr:hover {{
            background-color: #f1f5f9;
        }}

        /* Highlights */
        tr.completed-row {{
            background-color: #f0fdf4 !important;
        }}
        tr.in-progress-row {{
            background-color: #fffbe6 !important;
        }}

        /* Badge Tags */
        .badge {{
            display: inline-block;
            padding: 3px 8px;
            border-radius: 4px;
            font-size: 11.5px;
            font-weight: 600;
            white-space: nowrap;
            font-family: Arial, sans-serif;
        }}

        .badge-success {{
            background-color: #dcfce7;
            color: #166534;
            border: 1px solid #86efac;
        }}

        .badge-danger {{
            background-color: #fee2e2;
            color: #991b1b;
            border: 1px solid #fca5a5;
        }}

        .badge-warning {{
            background-color: #fef3c7;
            color: #92400e;
            border: 1px solid #fde68a;
        }}

        .badge-info {{
            background-color: #e0f2fe;
            color: #0369a1;
            border: 1px solid #bae6fd;
        }}

        .badge-gray {{
            background-color: #f1f5f9;
            color: #475569;
            border: 1px solid #cbd5e1;
        }}

        .unit-cell {{
            white-space: nowrap;
            font-weight: 600;
        }}

        /* Progress Bar */
        .progress-container {{
            width: 100%;
            background-color: #e2e8f0;
            border-radius: 9999px;
            height: 9px;
            overflow: hidden;
            display: inline-block;
            vertical-align: middle;
            margin-right: 8px;
        }}

        .progress-bar {{
            height: 100%;
            border-radius: 9999px;
            background: linear-gradient(90deg, #3b82f6, #16a34a);
        }}

        .progress-bar.low {{
            background: #ef4444;
        }}

        .progress-bar.mid {{
            background: #f59e0b;
        }}

        .progress-bar.high {{
            background: #10b981;
        }}

        /* Buttons & Filter Controls */
        .toolbar {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 12px;
            margin-bottom: 16px;
        }}

        .filters-group {{
            display: flex;
            align-items: center;
            gap: 10px;
            flex-wrap: wrap;
        }}

        .filter-select, .search-box {{
            padding: 7px 12px;
            border: 1px solid #cbd5e1;
            border-radius: 6px;
            font-size: 13px;
            font-family: Arial, sans-serif;
            background-color: #ffffff;
            color: #334155;
            outline: none;
        }}

        .filter-select:focus, .search-box:focus {{
            border-color: var(--primary-light);
            box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.2);
        }}

        .search-box {{
            min-width: 220px;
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

        .btn-excel {{
            background-color: #16a34a;
            color: white;
            border: none;
            padding: 8px 18px;
            border-radius: 6px;
            font-size: 13px;
            font-weight: 600;
            cursor: pointer;
            display: inline-flex;
            align-items: center;
            gap: 6px;
            transition: background-color 0.2s;
        }}

        .btn-excel:hover {{
            background-color: #15803d;
        }}

        /* Recommendation Box */
        .rec-box {{
            background-color: #eff6ff;
            border-left: 4px solid var(--primary-light);
            padding: 14px 18px;
            border-radius: 0 8px 8px 0;
            font-size: 13px;
            color: #1e40af;
            margin-top: 14px;
            line-height: 1.5;
        }}

        .rec-box strong {{
            color: #1e3a8a;
        }}

        .footer-note {{
            text-align: center;
            font-size: 12px;
            color: var(--text-muted);
            margin-top: 24px;
            padding-top: 16px;
            border-top: 1px solid var(--border-color);
        }}
    </style>
</head>
<body>

<div class="container">

    <!-- Header Section -->
    <div class="header">
        <div class="header-top">
            <h1>
                <span>📊 BÁO CÁO TIẾN ĐỘ UPLOAD DỮ LIỆU TÀI CHÍNH</span>
                <span class="project-badge">{project_name} - Saigon Co.op</span>
            </h1>
        </div>
        <div class="header-meta">
            <span>📅 <strong>Ngày lập báo cáo:</strong> {report_date_str}</span>
            <span>⏰ <strong>Thời hạn hoàn thành:</strong> {deadline} (Dự kiến)</span>
            <span>🏢 <strong>Phạm vi đánh giá:</strong> {total_units} đơn vị thành viên</span>
            <span>📌 <strong>Hệ thống:</strong> CFS Consolidation Assistant</span>
        </div>
    </div>

    <!-- PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN -->
    <div class="section-card">
        <div class="section-header">
            <div class="section-title">
                <span>💬 PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN (Zalo / Viber / Teams)</span>
            </div>
            <button class="btn-copy" onclick="copyMessage()" id="copyBtn">
                <span>📋 Sao chép tin nhắn</span>
            </button>
        </div>
        
        <div class="msg-box" id="msgContent" data-raw-msg="{encoded_raw_msg}">{html_display_msg}</div>
        
        <div style="font-size: 12px; color: #64748b; font-style: italic;">
            * Mẹo: Nhấn nút <strong>Sao chép tin nhắn</strong> để dán trực tiếp vào Zalo, Teams hoặc Viber mà không bị lỗi nhảy nhiều dòng trống.
        </div>
    </div>

    <!-- PHẦN 2: BÁO CÁO TỔNG QUAN & CHI TIẾT THEO PHÂN HỆ VÀ KHỐI -->
    <div class="section-card">
        <div class="section-header">
            <div class="section-title">
                <span>📈 PHẦN 2: TỔNG QUAN TIẾN ĐỘ THEO PHÂN HỆ VÀ KHỐI ĐƠN VỊ</span>
            </div>
        </div>

        <!-- KPI Grid -->
        <div class="kpi-grid">
            <div class="kpi-card info">
                <div class="kpi-label">Tổng số đơn vị</div>
                <div class="kpi-value">{total_units}</div>
                <div class="kpi-subtext">Đơn vị đơn lẻ đánh giá</div>
            </div>
            <div class="kpi-card info">
                <div class="kpi-label">Tổng chỉ tiêu cần Upload</div>
                <div class="kpi-value">{total_required:,}</div>
                <div class="kpi-subtext">5 phân hệ / đơn vị</div>
            </div>
            <div class="kpi-card success">
                <div class="kpi-label">Đã Upload hoàn tất</div>
                <div class="kpi-value">{total_uploaded} <span style="font-size: 16px; font-weight: normal;">({overall_rate}%)</span></div>
                <div class="kpi-subtext">Chỉ tiêu đã tải lên hệ thống</div>
            </div>
            <div class="kpi-card danger">
                <div class="kpi-label">Còn phải Upload</div>
                <div class="kpi-value">{stats['total_not_uploaded']}</div>
                <div class="kpi-subtext">Chỉ tiêu chưa thực hiện</div>
            </div>
            <div class="kpi-card success">
                <div class="kpi-label">Đạt 100% (5/5)</div>
                <div class="kpi-value">{stats['completed_count']}</div>
                <div class="kpi-subtext">Đơn vị hoàn thành toàn bộ</div>
            </div>
            <div class="kpi-card warning">
                <div class="kpi-label">Thời hạn hoàn thành</div>
                <div class="kpi-value" style="font-size: 20px; line-height: 38px;">{deadline}</div>
                <div class="kpi-subtext">Kế hoạch triển khai CFS</div>
            </div>
        </div>

        <!-- Bảng 1: Tiến độ theo 5 Phân hệ dữ liệu -->
        <h3 style="font-size: 15px; color: var(--primary-color); margin-bottom: 10px; font-weight: 700;">
            1. Tiến độ Upload theo từng Phân hệ Dữ liệu (TB, AP, AR, SAL, PUR)
        </h3>
        <div class="table-responsive">
            <table>
                <thead>
                    <tr>
                        <th style="width: 50px; text-align: center;">STT</th>
                        <th style="width: 90px; text-align: center;">Mã Phân hệ</th>
                        <th style="width: 300px;">Tên Phân hệ & Nội dung dữ liệu</th>
                        <th style="width: 100px; text-align: center;">Đã Upload</th>
                        <th style="width: 100px; text-align: center;">Chưa Upload</th>
                        <th style="width: 200px; text-align: center;">Tỷ lệ Hoàn thành</th>
                        <th>Đơn vị đã hoàn thành</th>
                    </tr>
                </thead>
                <tbody>"""

    for idx, mod in enumerate(stats["modules"], 1):
        units_up = mod["units_uploaded"]
        badge_list = " ".join([f"<span class='badge badge-success' style=\"mso-number-format:'\\@';\">{u}</span>" for u in units_up]) if units_up else "<span style='color: #94a3b8; font-style: italic;'>Chưa có đơn vị</span>"
        pct = mod["rate_pct"]
        bar_color_class = "high" if pct >= 80 else ("mid" if pct >= 20 else "low")
        
        html += f"""
                    <tr>
                        <td style="text-align: center; mso-number-format:'\\@';">{idx}</td>
                        <td style="text-align: center; font-weight: bold; color: var(--primary-color); mso-number-format:'\\@';">
                            <span class="badge badge-info">{mod['code']}</span>
                        </td>
                        <td>
                            <strong>{mod['name']}</strong>
                            <div style="font-size: 11.5px; color: var(--text-muted); margin-top: 2px;">{mod['desc']}</div>
                        </td>
                        <td style="text-align: center; font-weight: bold; color: #166534; mso-number-format:'\\@';">{mod['uploaded']}/{total_units}</td>
                        <td style="text-align: center; font-weight: bold; color: #991b1b; mso-number-format:'\\@';">{mod['not_uploaded']}/{total_units}</td>
                        <td style="text-align: center;">
                            <div style="display: flex; align-items: center; justify-content: center; gap: 8px;">
                                <div class="progress-container" style="width: 110px;">
                                    <div class="progress-bar {bar_color_class}" style="width: {pct}%;"></div>
                                </div>
                                <span style="font-weight: bold; min-width: 45px; text-align: right; mso-number-format:'\\@';">{pct}%</span>
                            </div>
                        </td>
                        <td>{badge_list}</td>
                    </tr>"""

    html += f"""
                </tbody>
            </table>
        </div>

        <!-- Bảng 2: Tiến độ Upload theo Khối đơn vị -->
        <h3 style="font-size: 15px; color: var(--primary-color); margin: 20px 0 10px 0; font-weight: 700;">
            2. Thống kê Tiến độ Upload theo từng Khối Đơn vị
        </h3>
        <div class="table-responsive">
            <table>
                <thead>
                    <tr>
                        <th style="width: 50px; text-align: center;">STT</th>
                        <th style="width: 110px;">Khối Đơn vị</th>
                        <th style="width: 260px;">Mô tả Khối</th>
                        <th style="width: 90px; text-align: center;">Tổng ĐV</th>
                        <th style="width: 70px; text-align: center;">TB</th>
                        <th style="width: 70px; text-align: center;">AP</th>
                        <th style="width: 70px; text-align: center;">AR</th>
                        <th style="width: 70px; text-align: center;">SAL</th>
                        <th style="width: 70px; text-align: center;">PUR</th>
                        <th style="width: 110px; text-align: center;">Đã Upload</th>
                        <th style="width: 140px; text-align: center;">Tỷ lệ Khối</th>
                        <th style="width: 140px; text-align: center;">Tình trạng ĐV (100% / >0% / 0%)</th>
                    </tr>
                </thead>
                <tbody>"""

    for b_idx, (b_code, b_data) in enumerate(stats["blocks"].items(), 1):
        b_pct = b_data["rate_pct"]
        b_req = b_data["total"] * 5
        bar_color_class = "high" if b_pct >= 80 else ("mid" if b_pct >= 20 else "low")
        html += f"""
                    <tr>
                        <td style="text-align: center; mso-number-format:'\\@';">{b_idx}</td>
                        <td style="font-weight: bold; color: var(--primary-color); mso-number-format:'\\@';">{b_code}</td>
                        <td>{b_data['name']}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{b_data['total']}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{b_data['tb']}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{b_data['ap']}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{b_data['ar']}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{b_data['sal']}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{b_data['pur']}</td>
                        <td style="text-align: center; font-weight: bold; color: #166534; mso-number-format:'\\@';">{b_data['uploaded']}/{b_req}</td>
                        <td style="text-align: center;">
                            <div style="display: flex; align-items: center; justify-content: center; gap: 8px;">
                                <div class="progress-container" style="width: 80px;">
                                    <div class="progress-bar {bar_color_class}" style="width: {b_pct}%;"></div>
                                </div>
                                <span style="font-weight: bold; mso-number-format:'\\@';">{b_pct}%</span>
                            </div>
                        </td>
                        <td style="text-align: center; font-size: 12px; mso-number-format:'\\@';">
                            <span class="badge badge-success" title="Đạt 100%">{b_data['completed']}</span>
                            <span class="badge badge-warning" title="Đang thực hiện">{b_data['in_progress']}</span>
                            <span class="badge badge-danger" title="Chưa làm">{b_data['not_started']}</span>
                        </td>
                    </tr>"""

    html += f"""
                </tbody>
            </table>
        </div>

        <div class="rec-box">
            <strong>💡 Khuyến nghị hành động đôn đốc:</strong><br>
            • <strong>Ưu tiên 1 (Khối A - Chi nhánh VP Liên hiệp):</strong> Còn {block_a_not}/{block_a_tot} đơn vị chưa upload dữ liệu. Cần tiếp tục đôn đốc sát sao để các chi nhánh đẩy dữ liệu lên hệ thống.<br>
            • <strong>Ưu tiên 2 (Bảng cân đối phát sinh - TB):</strong> Là dữ liệu nền tảng quan trọng nhất để chạy kiểm tra chéo và đối soát số dư. Cần đôn đốc {stats['modules'][0]['not_uploaded']} đơn vị còn lại tải lên TB trước tiên.<br>
            • <strong>Ưu tiên 3 (Giao dịch nội bộ AP, AR, SAL, PUR):</strong> Đã có {len(completed_units)} đơn vị hoàn thành 100%. Cần hướng dẫn và nhắc nhở {total_units - len(completed_units)} đơn vị còn lại hoàn tất trước thời hạn <strong>{deadline}</strong>.
        </div>
    </div>

    <!-- PHẦN 3: BẢNG TIẾN ĐỘ CHI TIẾT TOÀN BỘ 130 ĐƠN VỊ -->
    <div class="section-card">
        <div class="section-header">
            <div class="section-title">
                <span>📋 PHẦN 3: TIẾN ĐỘ UPLOAD CHI TIẾT CỦA TỪNG ĐƠN VỊ (130 ĐƠN VỊ)</span>
            </div>
            <button class="btn-excel" onclick="exportExcel()">
                <span>📥 Xuất Excel (Phần 3)</span>
            </button>
        </div>

        <!-- Filter & Search Toolbar -->
        <div class="toolbar">
            <div class="filters-group">
                <label style="font-size: 13px; font-weight: bold; color: var(--text-main);">Bộ lọc:</label>
                <select id="filterStatus" class="filter-select" onchange="filterTable()">
                    <option value="ALL">-- Tất cả Trạng thái ({total_units}) --</option>
                    <option value="NOT_COMPLETED" style="font-weight: bold; color: #b91c1c;">⏳⚠️ Chưa hoàn thành (Đang làm & Chưa làm) ({stats['in_progress_count'] + stats['not_started_count']})</option>
                    <option value="IN_PROGRESS">⏳ Đang thực hiện ({stats['in_progress_count']})</option>
                    <option value="NOT_STARTED">⚠️ Chưa thực hiện ({stats['not_started_count']})</option>
                    <option value="COMPLETED">✅ Hoàn thành 100% ({stats['completed_count']})</option>
                </select>

                <select id="filterBlock" class="filter-select" onchange="filterTable()">
                    <option value="ALL">-- Tất cả Khối --</option>
                    <option value="Khối A">Khối A (Chi nhánh VPLH - {block_a_tot})</option>
                    <option value="Khối B">Khối B (Co.opMart tỉnh - {block_b_tot})</option>
                    <option value="Khối C">Khối C (Công ty con & LK - {block_c_tot})</option>
                </select>
            </div>

            <div class="quick-filter-pills">
                <button type="button" class="btn-pill active" onclick="setQuickFilter('ALL')" id="pill-ALL">Tất cả ({total_units})</button>
                <button type="button" class="btn-pill pill-danger" onclick="setQuickFilter('NOT_COMPLETED')" id="pill-NOT_COMPLETED">⏳⚠️ Chưa hoàn thành ({stats['in_progress_count'] + stats['not_started_count']})</button>
                <button type="button" class="btn-pill pill-warning" onclick="setQuickFilter('IN_PROGRESS')" id="pill-IN_PROGRESS">⏳ Đang làm ({stats['in_progress_count']})</button>
                <button type="button" class="btn-pill pill-notstarted" onclick="setQuickFilter('NOT_STARTED')" id="pill-NOT_STARTED">⚠️ Chưa làm ({stats['not_started_count']})</button>
                <button type="button" class="btn-pill pill-success" onclick="setQuickFilter('COMPLETED')" id="pill-COMPLETED">✅ Đạt 100% ({stats['completed_count']})</button>
            </div>

            <div>
                <input type="text" id="searchBox" class="search-box" placeholder="🔍 Tìm kiếm mã hoặc tên đơn vị..." onkeyup="filterTable()">
            </div>
        </div>

        <div style="font-size: 12px; color: var(--text-muted); margin-bottom: 8px;">
            Hiển thị: <strong id="rowCountDisplay">{total_units}</strong> / {total_units} đơn vị | Ký hiệu: <strong>1</strong>: Đã Upload (✔) | <strong>0</strong>: Chưa Upload (✖)
        </div>

        <div class="table-responsive" style="max-height: 700px; overflow-y: auto;">
            <table id="unitsTable">
                <thead style="position: sticky; top: 0; z-index: 10;">
                    <tr>
                        <th style="width: 45px; text-align: center;">STT</th>
                        <th style="width: 140px; text-align: left;">Mã Đơn vị</th>
                        <th style="min-width: 260px; text-align: left;">Tên Đơn vị</th>
                        <th style="width: 85px; text-align: center;">Khối</th>
                        <th style="width: 60px; text-align: center;">TB</th>
                        <th style="width: 60px; text-align: center;">AP</th>
                        <th style="width: 60px; text-align: center;">AR</th>
                        <th style="width: 60px; text-align: center;">SAL</th>
                        <th style="width: 60px; text-align: center;">PUR</th>
                        <th style="width: 95px; text-align: center;">Đã nộp</th>
                        <th style="width: 90px; text-align: center;">Tỷ lệ %</th>
                        <th style="width: 150px; text-align: center;">Trạng thái</th>
                    </tr>
                </thead>
                <tbody>"""

    for idx, u in enumerate(units, 1):
        row_class = ""
        if u["status_code"] == "COMPLETED":
            row_class = "completed-row"
        elif u["status_code"] == "IN_PROGRESS":
            row_class = "in-progress-row"

        # Badge helper
        def get_val_badge(val):
            if val == 1:
                return "<span class=\"badge badge-success\">✔ 1</span>"
            return "<span class=\"badge badge-danger\">✖ 0</span>"

        # Trạng thái badge
        if u["status_code"] == "COMPLETED":
            status_badge = "<span class=\"badge badge-success\">✔ Hoàn thành (100%)</span>"
        elif u["status_code"] == "IN_PROGRESS":
            status_badge = f"<span class=\"badge badge-warning\">⏳ Đang thực hiện ({u['uploaded_count']}/5)</span>"
        else:
            status_badge = "<span class=\"badge badge-danger\">✖ Chưa thực hiện (0%)</span>"

        unit_display_name = u['name']
        if u["status_code"] == "COMPLETED":
            unit_display_name = f"⭐&nbsp;{unit_display_name}"

        html += f"""
                    <tr class="{row_class}" data-block="{u['block_code']}" data-status="{u['status_code']}">
                        <td style="text-align: center; mso-number-format:'\\@';">{idx}</td>
                        <td class="unit-cell" style="mso-number-format:'\\@';">
                            <span style="font-weight: bold; color: var(--primary-color);">{u['code']}</span>
                        </td>
                        <td style="mso-number-format:'\\@';">{unit_display_name}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">
                            <span class="badge badge-gray">{u['block_code']}</span>
                        </td>
                        <td style="text-align: center; mso-number-format:'\\@';">{get_val_badge(u['tb'])}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{get_val_badge(u['ap'])}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{get_val_badge(u['ar'])}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{get_val_badge(u['sal'])}</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{get_val_badge(u['pur'])}</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{u['uploaded_count']}/5</td>
                        <td style="text-align: center; font-weight: bold; mso-number-format:'\\@';">{u['rate_pct']}%</td>
                        <td style="text-align: center; mso-number-format:'\\@';">{status_badge}</td>
                    </tr>"""

    html += f"""
                </tbody>
            </table>
        </div>
    </div>

    <div class="footer-note">
        Báo cáo được khởi tạo tự động bởi Hệ thống AI Agent - Trợ lý CFS | Dự án: {project_name} - Saigon Co.op | Dữ liệu cập nhật: {report_date_str}
    </div>

</div>

<script>
// Hàm sao chép tin nhắn chuẩn hóa chống nhảy dòng liên tiếp
function copyMessage() {{
    const msgBox = document.getElementById('msgContent');
    const btn = document.getElementById('copyBtn');
    if (!msgBox || !btn) return;

    // Lấy nội dung gốc từ attribute data-raw-msg
    let rawText = msgBox.getAttribute('data-raw-msg');
    if (!rawText) {{
        rawText = msgBox.innerText;
    }}

    // Chuẩn hóa xuống dòng, loại bỏ \\r, giới hạn tối đa 1 dòng trống liên tiếp
    let cleanText = rawText.replace(/\\r\\n/g, '\\n').replace(/\\r/g, '\\n');
    cleanText = cleanText.replace(/\\n{{3,}}/g, '\\n\\n').trim();

    navigator.clipboard.writeText(cleanText).then(() => {{
        const originalText = btn.innerHTML;
        btn.innerHTML = '<span>✅ Đã sao chép!</span>';
        btn.style.backgroundColor = '#16a34a';
        setTimeout(() => {{
            btn.innerHTML = originalText;
            btn.style.backgroundColor = '';
        }}, 2500);
    }}).catch(err => {{
        console.error('Lỗi khi sao chép:', err);
        // Fallback chọn text
        const range = document.createRange();
        range.selectNodeContents(msgBox);
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
        document.execCommand('copy');
        alert('Đã sao chép nội dung tin nhắn!');
    }});
}}

// Hàm lọc nhanh qua nút bấm (Pills)
function setQuickFilter(status) {{
    document.getElementById('filterStatus').value = status;
    updatePillActive(status);
    filterTable();
}}

function updatePillActive(status) {{
    const pills = document.querySelectorAll('.btn-pill');
    pills.forEach(p => p.classList.remove('active'));
    const activePill = document.getElementById('pill-' + status);
    if (activePill) {{
        activePill.classList.add('active');
    }}
}}

// Hàm lọc dữ liệu bảng
function filterTable() {{
    const statusVal = document.getElementById('filterStatus').value;
    const blockVal = document.getElementById('filterBlock').value;
    const searchVal = document.getElementById('searchBox').value.toLowerCase().trim();

    updatePillActive(statusVal);

    const rows = document.querySelectorAll('#unitsTable tbody tr');
    let visibleCount = 0;

    rows.forEach(row => {{
        const rowStatus = row.getAttribute('data-status');
        const rowBlock = row.getAttribute('data-block');
        const rowText = row.innerText.toLowerCase();

        let matchStatus = false;
        if (statusVal === 'ALL') {{
            matchStatus = true;
        }} else if (statusVal === 'NOT_COMPLETED' || statusVal === 'INCOMPLETE') {{
            matchStatus = (rowStatus === 'IN_PROGRESS' || rowStatus === 'NOT_STARTED');
        }} else {{
            matchStatus = (rowStatus === statusVal);
        }}

        let matchBlock = (blockVal === 'ALL' || rowBlock === blockVal);
        let matchSearch = (searchVal === '' || rowText.includes(searchVal));

        if (matchStatus && matchBlock && matchSearch) {{
            row.style.display = '';
            visibleCount++;
        }} else {{
            row.style.display = 'none';
        }}
    }});

    const counter = document.getElementById('rowCountDisplay');
    if (counter) {{
        counter.innerText = visibleCount;
    }}
}}

// Hàm xuất file Excel (Phần 3) với màu sắc trực quan và UTF-8 BOM
function exportExcel() {{
    const table = document.getElementById('unitsTable');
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
    <h3 style="color: #1E3A8A;">BÁO CÁO TIẾN ĐỘ UPLOAD DỮ LIỆU TÀI CHÍNH - SAIGON CO.OP ({project_name})</h3>
    <p>Ngày xuất báo cáo: {report_date_str} | Thời hạn: {deadline}</p>
    <table>
        <thead>
            <tr>
                <th style="width: 50px;">STT</th>
                <th style="width: 140px; text-align: left;">Mã Đơn vị</th>
                <th style="width: 320px; text-align: left;">Tên Đơn vị</th>
                <th style="width: 100px;">Khối</th>
                <th style="width: 70px;">TB</th>
                <th style="width: 70px;">AP</th>
                <th style="width: 70px;">AR</th>
                <th style="width: 70px;">SAL</th>
                <th style="width: 70px;">PUR</th>
                <th style="width: 90px;">Đã nộp</th>
                <th style="width: 90px;">Tỷ lệ %</th>
                <th style="width: 160px;">Trạng thái</th>
            </tr>
        </thead>
        <tbody>`;

    const rows = table.querySelectorAll('tbody tr');
    let stt = 1;

    rows.forEach(row => {{
        if (row.style.display === 'none') return;
        const cells = row.querySelectorAll('td');
        if (cells.length < 12) return;

        const code = cells[1].innerText.trim();
        const name = cells[2].innerText.replace(/⭐\\s*/g, '').trim();
        const block = cells[3].innerText.trim();
        const tb = cells[4].innerText.includes('1') ? '1' : '0';
        const ap = cells[5].innerText.includes('1') ? '1' : '0';
        const ar = cells[6].innerText.includes('1') ? '1' : '0';
        const sal = cells[7].innerText.includes('1') ? '1' : '0';
        const pur = cells[8].innerText.includes('1') ? '1' : '0';
        const uploaded = cells[9].innerText.trim();
        const rate = cells[10].innerText.trim();
        const statusText = cells[11].innerText.replace(/[✔⏳✖]/g, '').trim();

        const rateVal = parseFloat(rate.replace('%', ''));
        let bgStyle = '';
        if (rateVal >= 100) {{
            bgStyle = 'background-color: #DCFCE7; color: #166534; font-weight: bold;';
        }} else if (rateVal > 0) {{
            bgStyle = 'background-color: #FEF3C7; color: #92400E; font-weight: bold;';
        }} else {{
            bgStyle = 'background-color: #FEE2E2; color: #991B1B;';
        }}

        htmlContent += `
            <tr style="${{bgStyle}}">
                <td style="mso-number-format:'\\@'; text-align: center;">${{stt++}}</td>
                <td style="mso-number-format:'\\@'; text-align: left; font-weight: bold;">${{code}}</td>
                <td style="mso-number-format:'\\@'; text-align: left;">${{name}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{block}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{tb}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{ap}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{ar}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{sal}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{pur}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{uploaded}}</td>
                <td style="mso-number-format:'\\@'; text-align: center;">${{rate}}</td>
                <td style="mso-number-format:'\\@'; text-align: center; font-weight: bold;">${{statusText}}</td>
            </tr>`;
    }});

    htmlContent += `
        </tbody>
    </table>
</body>
</html>`;

    // Xuất Blob với UTF-8 BOM
    const blob = new Blob(['\\uFEFF' + htmlContent], {{ type: 'application/vnd.ms-excel;charset=utf-8;' }});
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.setAttribute('href', url);
    link.setAttribute('download', 'Tien_do_upload_du_lieu_SGC_{report_date_str.replace("/", "_")}.xls');
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}}
</script>

</body>
</html>
"""
    return html

def generate_excel_report(units, cs_nodes, stats, deadline, report_date_str, output_filepath, project_name="SGC"):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    # Sheet 1: Tong_Quan
    ws_kpi = wb.active
    ws_kpi.title = "Tong_Quan"
    ws_kpi.views.sheetView[0].showGridLines = True

    # Palette
    font_family = "Arial"
    navy_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    blue_header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    light_blue_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    yellow_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    red_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    gray_header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    font_title = Font(name=font_family, size=14, bold=True, color="FFFFFF")
    font_sub = Font(name=font_family, size=10, italic=True, color="E0E7FF")
    font_sec = Font(name=font_family, size=11, bold=True, color="1E3A8A")
    font_bold = Font(name=font_family, size=10, bold=True, color="1E293B")
    font_regular = Font(name=font_family, size=10, color="1E293B")
    font_white_bold = Font(name=font_family, size=10, bold=True, color="FFFFFF")

    thin_border_side = Side(border_style="thin", color="CBD5E1")
    thin_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    thick_bottom = Border(bottom=Side(border_style="medium", color="1E3A8A"))

    # Title Banner
    ws_kpi.merge_cells("A1:G1")
    ws_kpi["A1"] = f"BÁO CÁO TIẾN ĐỘ UPLOAD DỮ LIỆU TÀI CHÍNH - SAIGON CO.OP ({project_name})"
    ws_kpi["A1"].font = font_title
    ws_kpi["A1"].fill = navy_fill
    ws_kpi["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_kpi.row_dimensions[1].height = 35

    ws_kpi.merge_cells("A2:G2")
    ws_kpi["A2"] = f"Ngày lập: {report_date_str} | Thời hạn hoàn thành: {deadline} (Dự kiến) | Phạm vi: {stats['total_units']} đơn vị"
    ws_kpi["A2"].font = font_sub
    ws_kpi["A2"].fill = blue_header_fill
    ws_kpi["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_kpi.row_dimensions[2].height = 22

    # KPI Block
    ws_kpi.cell(4, 1, "CHỈ SỐ TIẾN ĐỘ TỔNG QUAN").font = font_sec
    kpi_items = [
        ("Tổng số đơn vị", stats["total_units"], "Đơn vị đơn lẻ"),
        ("Tổng chỉ tiêu cần nộp", stats["total_required"], "5 phân hệ / ĐV"),
        ("Đã Upload hoàn tất", f"{stats['total_uploaded']} ({stats['overall_rate']}%)", "Chỉ tiêu hoàn tất"),
        ("Còn phải Upload", stats["total_not_uploaded"], "Chỉ tiêu chưa xong"),
        ("Hoàn thành 100% (5/5)", stats["completed_count"], "Đơn vị"),
        ("Thời hạn hoàn thành", deadline, "Kế hoạch")
    ]
    for idx, (lbl, val, sub) in enumerate(kpi_items, 1):
        col = idx
        c_lbl = ws_kpi.cell(5, col, lbl)
        c_lbl.font = Font(name=font_family, size=9, bold=True, color="64748B")
        c_lbl.alignment = Alignment(horizontal="center", vertical="center")
        c_lbl.fill = gray_header_fill
        c_lbl.border = thin_border

        c_val = ws_kpi.cell(6, col, val)
        c_val.font = Font(name=font_family, size=12, bold=True, color="1E3A8A")
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.border = thin_border
        if "100%" in lbl or idx == 3:
            c_val.fill = green_fill
        elif idx == 4:
            c_val.fill = red_fill
        else:
            c_val.fill = light_blue_fill

    ws_kpi.row_dimensions[5].height = 20
    ws_kpi.row_dimensions[6].height = 28

    # Table 1: Modules
    curr_r = 9
    ws_kpi.cell(curr_r, 1, "1. TIẾN ĐỘ UPLOAD THEO TỪNG PHÂN HỆ DỮ LIỆU").font = font_sec
    curr_r += 1

    headers_mod = ["STT", "Mã", "Tên Phân hệ Dữ liệu", "Đã Upload", "Chưa Upload", "Tỷ lệ %", "Đơn vị đã nộp"]
    for c_i, h in enumerate(headers_mod, 1):
        cell = ws_kpi.cell(curr_r, c_i, h)
        cell.font = font_white_bold
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws_kpi.row_dimensions[curr_r].height = 24

    for m_idx, mod in enumerate(stats["modules"], 1):
        curr_r += 1
        ws_kpi.cell(curr_r, 1, m_idx).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 2, mod["code"]).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 2).font = font_bold
        ws_kpi.cell(curr_r, 3, mod["name"]).alignment = Alignment(horizontal="left")
        ws_kpi.cell(curr_r, 4, f"{mod['uploaded']}/{stats['total_units']}").alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 4).font = Font(name=font_family, size=10, bold=True, color="166534")
        ws_kpi.cell(curr_r, 5, f"{mod['not_uploaded']}/{stats['total_units']}").alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 5).font = Font(name=font_family, size=10, bold=True, color="991B1B")
        
        c_rate = ws_kpi.cell(curr_r, 6, mod['rate_pct'] / 100.0)
        c_rate.number_format = "0.0%"
        c_rate.alignment = Alignment(horizontal="center")
        c_rate.font = font_bold

        ws_kpi.cell(curr_r, 7, ", ".join(mod["units_uploaded"]) if mod["units_uploaded"] else "Chưa có").alignment = Alignment(horizontal="left")

        for col_i in range(1, 8):
            ws_kpi.cell(curr_r, col_i).border = thin_border
            if curr_r % 2 == 1:
                ws_kpi.cell(curr_r, col_i).fill = light_blue_fill

    # Table 2: Blocks
    curr_r += 3
    ws_kpi.cell(curr_r, 1, "2. THỐNG KÊ TIẾN ĐỘ UPLOAD THEO KHỐI ĐƠN VỊ").font = font_sec
    curr_r += 1

    headers_blk = ["STT", "Khối Đơn vị", "Mô tả Khối", "Tổng ĐV", "TB", "AP", "AR", "SAL", "PUR", "Tổng nộp", "Tỷ lệ %"]
    for c_i, h in enumerate(headers_blk, 1):
        cell = ws_kpi.cell(curr_r, c_i, h)
        cell.font = font_white_bold
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws_kpi.row_dimensions[curr_r].height = 24

    for b_idx, (b_code, b_data) in enumerate(stats["blocks"].items(), 1):
        curr_r += 1
        ws_kpi.cell(curr_r, 1, b_idx).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 2, b_code).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 2).font = font_bold
        ws_kpi.cell(curr_r, 3, b_data["name"]).alignment = Alignment(horizontal="left")
        ws_kpi.cell(curr_r, 4, b_data["total"]).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 4).font = font_bold
        ws_kpi.cell(curr_r, 5, b_data["tb"]).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 6, b_data["ap"]).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 7, b_data["ar"]).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 8, b_data["sal"]).alignment = Alignment(horizontal="center")
        ws_kpi.cell(curr_r, 9, b_data["pur"]).alignment = Alignment(horizontal="center")
        
        req = b_data["total"] * 5
        c_up_blk = ws_kpi.cell(curr_r, 10, f"{b_data['uploaded']}/{req}")
        c_up_blk.alignment = Alignment(horizontal="center")
        c_up_blk.font = font_bold
        c_up_blk.number_format = "@"
        
        c_rate = ws_kpi.cell(curr_r, 11, b_data["rate_pct"] / 100.0)
        c_rate.number_format = "0.0%"
        c_rate.alignment = Alignment(horizontal="center")
        c_rate.font = font_bold

        for col_i in range(1, 12):
            ws_kpi.cell(curr_r, col_i).border = thin_border
            if curr_r % 2 == 1:
                ws_kpi.cell(curr_r, col_i).fill = light_blue_fill

    # Sheet 2: Chi_Tiet_Don_Vi
    ws_detail = wb.create_sheet(title="Chi_Tiet_Don_Vi")
    ws_detail.views.sheetView[0].showGridLines = True

    # Title
    ws_detail.merge_cells("A1:L1")
    ws_detail["A1"] = f"DANH SÁCH CHI TIẾT TIẾN ĐỘ UPLOAD DỮ LIỆU - 130 ĐƠN VỊ SAIGON CO.OP"
    ws_detail["A1"].font = font_title
    ws_detail["A1"].fill = navy_fill
    ws_detail["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_detail.row_dimensions[1].height = 32

    headers_detail = ["STT", "Mã Đơn vị", "Tên Đơn vị", "Khối", "TB", "AP", "AR", "SAL", "PUR", "Đã nộp", "Tỷ lệ %", "Trạng thái"]
    ws_detail.row_dimensions[3].height = 24
    for c_i, h in enumerate(headers_detail, 1):
        cell = ws_detail.cell(3, c_i, h)
        cell.font = font_white_bold
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for idx, u in enumerate(units, 1):
        r = idx + 3
        ws_detail.cell(r, 1, idx).alignment = Alignment(horizontal="center")
        ws_detail.cell(r, 1).number_format = "@"

        c_code = ws_detail.cell(r, 2, u["code"])
        c_code.alignment = Alignment(horizontal="left")
        c_code.font = font_bold
        c_code.number_format = "@"

        c_name = ws_detail.cell(r, 3, u["name"])
        c_name.alignment = Alignment(horizontal="left")
        c_name.number_format = "@"

        c_block = ws_detail.cell(r, 4, u["block_code"])
        c_block.alignment = Alignment(horizontal="center")
        c_block.number_format = "@"

        # 5 modules
        for m_i, k in enumerate(["tb", "ap", "ar", "sal", "pur"], 5):
            c_val = ws_detail.cell(r, m_i, u[k])
            c_val.alignment = Alignment(horizontal="center")
            c_val.number_format = "0"
            if u[k] == 1:
                c_val.font = Font(name=font_family, size=10, bold=True, color="166534")

        c_up = ws_detail.cell(r, 10, f"{u['uploaded_count']}/5")
        c_up.alignment = Alignment(horizontal="center")
        c_up.font = font_bold
        c_up.number_format = "@"

        c_pct = ws_detail.cell(r, 11, u["rate_pct"] / 100.0)
        c_pct.alignment = Alignment(horizontal="center")
        c_pct.font = font_bold
        c_pct.number_format = "0.0%"

        c_st = ws_detail.cell(r, 12, u["status"])
        c_st.alignment = Alignment(horizontal="center")
        c_st.font = font_bold
        c_st.number_format = "@"

        # Fill color based on completion
        if u["status_code"] == "COMPLETED":
            for col_i in range(1, 13):
                ws_detail.cell(r, col_i).fill = green_fill
        elif u["status_code"] == "IN_PROGRESS":
            for col_i in range(1, 13):
                ws_detail.cell(r, col_i).fill = yellow_fill
        else:
            if idx % 2 == 1:
                for col_i in range(1, 13):
                    ws_detail.cell(r, col_i).fill = light_blue_fill

        for col_i in range(1, 13):
            ws_detail.cell(r, col_i).border = thin_border

    # Sheet 3: Nhom_Hop_Nhat_CS
    ws_cs = wb.create_sheet(title="Nhom_Hop_Nhat_CS")
    ws_cs.views.sheetView[0].showGridLines = True

    ws_cs.merge_cells("A1:C1")
    ws_cs["A1"] = "DANH SÁCH BỘ SỔ HỢP NHẤT (.CS) - LOẠI TRỪ KHỎI ĐƠN VỊ ĐƠN LẺ"
    ws_cs["A1"].font = font_title
    ws_cs["A1"].fill = navy_fill
    ws_cs["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cs.row_dimensions[1].height = 32

    headers_cs = ["STT", "Mã Bộ sổ .CS", "Tên Bộ sổ Hợp nhất"]
    for c_i, h in enumerate(headers_cs, 1):
        cell = ws_cs.cell(3, c_i, h)
        cell.font = font_white_bold
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for idx, cs in enumerate(cs_nodes, 1):
        r = idx + 3
        ws_cs.cell(r, 1, idx).alignment = Alignment(horizontal="center")
        ws_cs.cell(r, 2, cs["code"]).alignment = Alignment(horizontal="left")
        ws_cs.cell(r, 2).font = font_bold
        ws_cs.cell(r, 3, cs["name"]).alignment = Alignment(horizontal="left")
        for col_i in range(1, 4):
            ws_cs.cell(r, col_i).border = thin_border
            ws_cs.cell(r, col_i).number_format = "@"

    # Ghi chú nghiệp vụ
    r_note = len(cs_nodes) + 5
    ws_cs.cell(r_note, 1, "Ghi chú:").font = font_bold
    ws_cs.cell(r_note + 1, 1, "• Các mã kết thúc bằng .CS là bộ sổ hợp nhất cấp trên, không phải là đơn vị cơ sở phát sinh nghiệp vụ upload trực tiếp.").font = font_regular
    ws_cs.cell(r_note + 2, 1, "• Dữ liệu đánh giá tiến độ chỉ tính cho 130 đơn vị thành viên cấp dưới (Khối A, B, C).").font = font_regular

    # Auto-fit columns for all sheets
    for ws in [ws_kpi, ws_detail, ws_cs]:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row in [1, 2]: # Ignore merged title
                    continue
                v = str(cell.value or '')
                if v:
                    max_len = max(max_len, len(v))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 11)

    ws_detail.column_dimensions["C"].width = 45 # Unit name
    ws_cs.column_dimensions["C"].width = 55

    wb.save(output_filepath)
    wb.close()
    print(f"    -> Đã tạo tệp Excel báo cáo: {output_filepath}")

def main():
    args = parse_args()
    
    # Xác định đường dẫn input
    base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    if args.input:
        input_file = os.path.abspath(args.input)
    else:
        # Ưu tiên tệp mới nhất giữa Input/Status_Company.xlsx và Status_Company.xlsx
        candidate_1 = os.path.join(base_dir, "Input", "Status_Company.xlsx")
        candidate_2 = os.path.join(base_dir, "Status_Company.xlsx")
        if os.path.exists(candidate_1) and os.path.exists(candidate_2):
            if os.path.getmtime(candidate_2) > os.path.getmtime(candidate_1):
                input_file = candidate_2
                import shutil
                shutil.copy2(candidate_2, candidate_1)
            else:
                input_file = candidate_1
        elif os.path.exists(candidate_1):
            input_file = candidate_1
        elif os.path.exists(candidate_2):
            input_file = candidate_2
            import shutil
            os.makedirs(os.path.join(base_dir, "Input"), exist_ok=True)
            shutil.copy2(candidate_2, candidate_1)
        else:
            print(f"[SKIP] Bỏ qua: Không tìm thấy file dữ liệu đầu vào Status_Company.xlsx tại {base_dir}")
            sys.exit(1)

    # Xác định thư mục output
    if args.output_dir:
        output_dir = os.path.abspath(args.output_dir)
    else:
        output_dir = os.path.join(base_dir, "Output")
    os.makedirs(output_dir, exist_ok=True)

    # Ngày lập báo cáo
    now = datetime.now()
    if args.report_date:
        report_dt = datetime.strptime(args.report_date, "%Y-%m-%d")
    else:
        report_dt = now

    report_date_iso = report_dt.strftime("%Y-%m-%d")
    report_date_str = report_dt.strftime("%d/%m/%Y")
    deadline = args.deadline

    print(f"================================================================")
    print(f" BÁO CÁO TIẾN ĐỘ UPLOAD DỮ LIỆU - DỰ ÁN {args.project} (SAIGON CO.OP)")
    print(f"================================================================")
    print(f"- File dữ liệu đầu vào: {input_file}")
    print(f"- Ngày lập báo cáo: {report_date_str} (ISO: {report_date_iso})")
    print(f"- Thời hạn hoàn thành dự kiến: {deadline}")
    print(f"- Thư mục đầu ra: {output_dir}")

    # Đọc dữ liệu
    units, cs_nodes, metadata = load_data(input_file)
    print(f"\n[1] Đọc thành công dữ liệu:")
    print(f"    • Số đơn vị đơn lẻ đánh giá: {len(units)}")
    print(f"    • Số nút hợp nhất (.CS) loại trừ: {len(cs_nodes)}")

    # Tính toán thống kê
    stats = calculate_statistics(units)
    print(f"\n[2] Tổng hợp chỉ số tiến độ:")
    print(f"    • Tổng chỉ tiêu yêu cầu: {stats['total_required']}")
    print(f"    • Đã Upload: {stats['total_uploaded']} ({stats['overall_rate']}%)")
    print(f"    • Chưa Upload: {stats['total_not_uploaded']}")
    print(f"    • Đơn vị hoàn thành 100% (5/5): {stats['completed_count']}")
    for u in stats['completed_units']:
        print(f"      - {u['code']}: {u['name']}")
    print(f"    • Đơn vị đang thực hiện ({stats['in_progress_count']}):")
    for u in stats['in_progress_units']:
        sub_mods = []
        if u['tb']: sub_mods.append('TB')
        if u['ap']: sub_mods.append('AP')
        if u['ar']: sub_mods.append('AR')
        if u['sal']: sub_mods.append('SAL')
        if u['pur']: sub_mods.append('PUR')
        mods_str = '+'.join(sub_mods)
        print(f"      - {u['code']}: {u['name']} (Đã nộp {u['uploaded_count']}/5: {mods_str})")
    print(f"    • Đơn vị chưa thực hiện (0/5): {stats['not_started_count']}")

    # Sinh HTML
    html_content = generate_html_report(
        units=units,
        cs_nodes=cs_nodes,
        stats=stats,
        metadata=metadata,
        deadline=deadline,
        report_date_str=report_date_str,
        project_name=args.project
    )

    # Lưu file HTML
    out_filename_html = f"Bao_cao_tien_do_upload_du_lieu_{report_date_iso}.html"
    out_filepath_html = os.path.join(output_dir, out_filename_html)
    with open(out_filepath_html, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"\n[3] Đã lưu tệp HTML báo cáo:")
    print(f"    -> {out_filepath_html}")

    # Sinh file Excel (.xlsx) nếu có cờ --export-excel
    if args.export_excel:
        out_filename_xlsx = f"Bao_cao_tien_do_upload_du_lieu_{report_date_iso}.xlsx"
        out_filepath_xlsx = os.path.join(output_dir, out_filename_xlsx)
        generate_excel_report(
            units=units,
            cs_nodes=cs_nodes,
            stats=stats,
            deadline=deadline,
            report_date_str=report_date_str,
            output_filepath=out_filepath_xlsx,
            project_name=args.project
        )

    # Đồng bộ sang Output/SGC/ nếu có
    alt_output_dir = os.path.abspath(os.path.join(base_dir, "..", "..", "Output", args.project))
    if os.path.exists(alt_output_dir):
        alt_filepath_html = os.path.join(alt_output_dir, out_filename_html)
        with open(alt_filepath_html, "w", encoding="utf-8") as f:
            f.write(html_content)
        print(f"    -> Đồng bộ sang: {alt_filepath_html}")
        if args.export_excel:
            alt_filepath_xlsx = os.path.join(alt_output_dir, out_filename_xlsx)
            import shutil
            shutil.copy2(out_filepath_xlsx, alt_filepath_xlsx)
            print(f"    -> Đồng bộ sang: {alt_filepath_xlsx}")

    print(f"\n================================================================")
    print(f" HOÀN TẤT XỬ LÝ THÀNH CÔNG!")
    print(f"================================================================")

if __name__ == "__main__":
    main()
