import os
import sys
import argparse
import pandas as pd
import openpyxl
from datetime import datetime

# Configure sys.stdout/stderr to handle UTF-8 console print on Windows
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

DEFAULT_GUIDELINE_URL = "https://docs.google.com/spreadsheets/d/1GWuKwjLA61xXwfQgfpjHWRJSjO4uJwdH/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true"

PROJECT_GUIDELINE_MAP = {
    "SGC": "https://docs.google.com/spreadsheets/d/1V87wJxT0uqkQixCUp9KNcvdq3zR4yisNENnPwysDa0s/edit?usp=drive_link",
    "BCons": DEFAULT_GUIDELINE_URL,
    "OAG": DEFAULT_GUIDELINE_URL,
    "VIMC": DEFAULT_GUIDELINE_URL,
}

DEFAULT_DEADLINE = "30/10/2026 (Đã quá hạn)"

PROJECT_DEADLINE_MAP = {
    "SGC": "30/10/2026 (Đã quá hạn)",
    "BCons": "22/8/2026 (Đã quá hạn)",
    "OAG": "17/7/2026 (Đã quá hạn)",
    "VIMC": "30/10/2026 (Đã quá hạn)",
}

GROUPS_ORDER = [
    "I. Nhóm [Sale vs AR nội bộ]",
    "II. Nhóm [Purchase vs AP nội bộ]",
    "III. Nhóm [BS, PL, CF]",
    "IV. Nhóm [CF Check]",
    "V. Biến động vốn chủ sở hữu",
    "VI. Nhóm [Phải thu phải trả]"
]

GROUP_SHORT_MAP = {
    "I. Nhóm [Sale vs AR nội bộ]": "I",
    "II. Nhóm [Purchase vs AP nội bộ]": "II",
    "III. Nhóm [BS, PL, CF]": "III",
    "IV. Nhóm [CF Check]": "IV",
    "V. Biến động vốn chủ sở hữu": "V",
    "VI. Nhóm [Phải thu phải trả]": "VI"
}

GROUP_READABLE_MAP = {
    "I. Nhóm [Sale vs AR nội bộ]": "Sale vs AR nội bộ",
    "II. Nhóm [Purchase vs AP nội bộ]": "Purchase vs AP nội bộ",
    "III. Nhóm [BS, PL, CF]": "Cân đối BS, PL, CF",
    "IV. Nhóm [CF Check]": "CF Check",
    "V. Biến động vốn chủ sở hữu": "Biến động vốn chủ sở hữu",
    "VI. Nhóm [Phải thu phải trả]": "Phải thu phải trả"
}

GROUP_RECOMMENDATIONS = {
    "I. Nhóm [Sale vs AR nội bộ]": "Đơn vị bán rà soát lại ghi nhận doanh thu và đối chiếu với số dư TK 131/138/128 phía bên mua.",
    "II. Nhóm [Purchase vs AP nội bộ]": "Đơn vị mua kiểm tra các khoản chi phí phát sinh và số dư TK 331/335/338 tương ứng.",
    "III. Nhóm [BS, PL, CF]": "Rà soát Bảng cân đối số phát sinh (TB) xem đã cân giữa Tổng Tài sản và Tổng Nguồn vốn, đồng thời đối chiếu tiền mặt/tiền gửi trên BS và CF.",
    "IV. Nhóm [CF Check]": "Kiểm tra sơ đồ hạch toán và công thức tính lưu chuyển tiền tệ, lãi tiền gửi/cho vay, chi phí lãi vay.",
    "V. Biến động vốn chủ sở hữu": "Đối chiếu số dư đầu kỳ, tăng/giảm trong kỳ và số dư cuối kỳ của Vốn chủ sở hữu giữa Thuyết minh và Bảng cân đối kế toán.",
    "VI. Nhóm [Phải thu phải trả]": "Đối chiếu chi tiết công nợ phải thu, phải trả, trả trước, vay nợ giữa Bảng cân đối kế toán và các phụ lục Thuyết minh báo cáo tài chính."
}

def format_company_code(code, project_name):
    if pd.isna(code) or code is None:
        return ""
    code_str = str(code).strip()
    try:
        val = float(code_str)
        if val.is_integer():
            if project_name == "BCons":
                return f"{int(val):03d}"
            else:
                return str(int(val))
    except ValueError:
        pass
    return code_str

def format_currency_vn(value):
    if pd.isna(value) or value is None or value == "":
        return "-"
    try:
        val = float(value)
        if val.is_integer():
            ival = int(val)
            if ival < 0:
                return f"-{abs(ival):,}"
            else:
                return f"{ival:,}"
        else:
            return f"{val:,.2f}"
    except (ValueError, TypeError):
        return str(value)

def map_bcons_group(raw_group, item_name):
    raw_g = str(raw_group).strip()
    item = str(item_name).strip()
    
    if "Sale vs AR" in raw_g:
        return "I. Nhóm [Sale vs AR nội bộ]"
    elif "Purchase vs AP" in raw_g:
        return "II. Nhóm [Purchase vs AP nội bộ]"
    elif "BS, PL, CF" in raw_g:
        return "III. Nhóm [BS, PL, CF]"
    elif "CF Check" in raw_g:
        return "IV. Nhóm [CF Check]"
    elif "BS vs Note" in raw_g or "Biến động vốn" in item or "vốn chủ sở hữu" in item:
        return "V. Biến động vốn chủ sở hữu"
    elif "Phải thu phải trả" in raw_g or "người mua" in item.lower() or "trả tiền trước" in item.lower():
        return "VI. Nhóm [Phải thu phải trả]"
    elif "Zero Balance" in raw_g:
        return "ZERO_BALANCE"
    return "VI. Nhóm [Phải thu phải trả]"

def map_project_group(raw_group, item_name, project_name="OAG"):
    raw_g = str(raw_group).strip()
    item = str(item_name).strip()
    
    if "Zero Balance" in raw_g:
        return "ZERO_BALANCE"
    if "Sale vs AR" in raw_g:
        return "I. Nhóm [Sale vs AR nội bộ]"
    elif "Purchase vs AP" in raw_g:
        return "II. Nhóm [Purchase vs AP nội bộ]"
    elif "BS, PL, CF" in raw_g or "Báo cáo quản trị" in raw_g or "BS Equation" in item or "PBT/CF vs. PBT/PnL" in item or "Cash/CF vs. Cash/BS" in item:
        return "III. Nhóm [BS, PL, CF]"
    elif "CF Check" in raw_g or "CF vs Note" in raw_g or "Dòng tiền số 02" in item:
        if "người mua" in item.lower() or "trả tiền trước" in item.lower():
            return "VI. Nhóm [Phải thu phải trả]"
        return "IV. Nhóm [CF Check]"
    elif "BS vs Note" in raw_g or "Biến động vốn chủ sở hữu" in item or "Đầu tư vốn" in raw_g or "Vốn điều lệ" in item:
        return "V. Biến động vốn chủ sở hữu"
    elif "Phải thu phải trả" in raw_g or "người mua" in item.lower() or "trả tiền trước" in item.lower():
        return "VI. Nhóm [Phải thu phải trả]"
    return "VI. Nhóm [Phải thu phải trả]"

def process_project_cross_check(project_name, report_date_str=None, deadline_str=None, export_excel=False, guideline_url=None):
    if not report_date_str:
        report_date_str = datetime.now().strftime("%Y-%m-%d")
    if not guideline_url:
        guideline_url = PROJECT_GUIDELINE_MAP.get(project_name, DEFAULT_GUIDELINE_URL)
    if not deadline_str:
        deadline_str = PROJECT_DEADLINE_MAP.get(project_name, DEFAULT_DEADLINE)
    base_dir = f"Project/{project_name}/Input"
    cc_file = os.path.join(base_dir, "cross-check-diff.xlsx")
    sa_file = os.path.join(base_dir, "sale-ar-diff.xlsx")
    
    if not os.path.exists(cc_file) and not os.path.exists(sa_file):
        print(f"[SKIP] Bỏ qua dự án {project_name} do không tìm thấy file Excel đầu vào tại {base_dir}")
        return
        
    records = []
    
    # 1. Read sale-ar-diff.xlsx if exists
    if os.path.exists(sa_file):
        df_sa = pd.read_excel(sa_file, sheet_name="Data")
        for idx, row in df_sa.iterrows():
            g_raw = row.get("Nhóm", "")
            item = row.get("Các khoản so sánh", "")
            com = format_company_code(row.get("Công ty", ""), project_name)
            v1 = row.get("G.tri khoản 1", None)
            v2 = row.get("G.tri khoản 2", None)
            diff = row.get("Chênh lệch", None)
            
            mapped_g = map_bcons_group(g_raw, item)
            if mapped_g != "ZERO_BALANCE":
                records.append({
                    "Group": mapped_g,
                    "Item": item,
                    "ComCode": com,
                    "Compare": f"Khoản 1 vs Khoản 2",
                    "Value1": v1,
                    "Value2": v2,
                    "DiffValue": diff,
                    "AbsDiff": abs(float(diff)) if pd.notna(diff) else 0
                })

    # 2. Read cross-check-diff.xlsx if exists
    if os.path.exists(cc_file):
        df_cc = pd.read_excel(cc_file, sheet_name="Data")
        for idx, row in df_cc.iterrows():
            g_raw = row.get("Group", "")
            item = row.get("Item", "")
            attr = str(row.get("Attributes", "")).strip()
            com = format_company_code(row.get("ComCode", ""), project_name)
            comp = row.get("Compare", "")
            v1 = row.get("Value1", None)
            v2 = row.get("Value2", None)
            diff = row.get("DiffValue", None)
            if project_name == "BCons":
                mapped_g = map_bcons_group(g_raw, item)
            else:
                mapped_g = map_project_group(g_raw, item, project_name)
                
            is_cs = str(com).strip().upper().endswith(".CS") and not str(com).strip().upper().startswith("ADJ@")
            if mapped_g != "ZERO_BALANCE" and attr != "CS" and not is_cs:
                records.append({
                    "Group": mapped_g,
                    "Item": item,
                    "ComCode": com,
                    "Compare": comp,
                    "Value1": v1,
                    "Value2": v2,
                    "DiffValue": diff,
                    "AbsDiff": abs(float(diff)) if pd.notna(diff) else 0
                })

    df_all = pd.DataFrame(records)
    if df_all.empty:
        print(f"No records found for {project_name}")
        return
        
    # Group extraction per company
    unit_groups = df_all.groupby("ComCode")["Group"].unique().reset_index()
    unit_tot_diff = df_all.groupby("ComCode")["AbsDiff"].sum().reset_index()
    unit_item_count = df_all.groupby("ComCode")["Item"].count().reset_index().rename(columns={"Item": "ItemCount"})
    unit_stats = unit_groups.merge(unit_tot_diff, on="ComCode").merge(unit_item_count, on="ComCode")
    unit_stats["GroupCount"] = unit_stats["Group"].apply(len)
    
    # Sort groups in order of GROUPS_ORDER for display
    def sort_groups(g_list):
        sorted_g = [g for g in GROUPS_ORDER if g in g_list]
        return sorted_g
        
    unit_stats["SortedGroups"] = unit_stats["Group"].apply(sort_groups)
    unit_stats["GroupsReadableStr"] = unit_stats["SortedGroups"].apply(lambda gl: "; ".join([GROUP_READABLE_MAP[g] for g in gl if g in GROUP_READABLE_MAP]))
    unit_stats["GroupsFullCodes"] = unit_stats["SortedGroups"].apply(lambda gl: ",".join([GROUP_SHORT_MAP[g] for g in gl if g in GROUP_SHORT_MAP]))
    
    # Top 5 units by overall total discrepancy (for highlighting)
    top_5_by_absdiff = unit_stats.sort_values(by="AbsDiff", ascending=False).head(5)["ComCode"].tolist()
    
    # DEFAULT SORTING RULES FOR PART 3:
    # a) ADJ@ books always at the very bottom (IsADJ = 1)
    # b) GroupCount descending (many discrepancy groups first)
    # c) AbsDiff descending (higher absolute difference value first)
    unit_stats["IsADJ"] = unit_stats["ComCode"].apply(lambda x: 1 if str(x).startswith("ADJ@") else 0)
    unit_stats = unit_stats.sort_values(by=["IsADJ", "ItemCount", "AbsDiff"], ascending=[True, False, False])
    
    # Top 5 units for Section 1 message
    top_5_units_sec1 = unit_stats[unit_stats["IsADJ"] == 0]["ComCode"].head(5).tolist()
    top_units_clean_str = ", ".join(top_5_units_sec1)
    
    actual_groups = [g for g in GROUPS_ORDER if g in df_all["Group"].unique()]
    total_groups_count = len(actual_groups)
    
    if project_name == "BCons":
        display_proj_name = "BCons"
    elif project_name == "OAG":
        display_proj_name = "OpenAsia"
    elif project_name == "VIMC":
        display_proj_name = "VIMC"
    elif project_name == "SGC":
        display_proj_name = "Saigon Co.op"
    else:
        display_proj_name = project_name
    
    # BUILD HTML CONTENT
    html = []
    html.append("<!DOCTYPE html>")
    html.append("<html>")
    html.append("<head>")
    html.append('    <meta charset="utf-8">')
    html.append(f'    <title>Báo cáo Kiểm tra Chéo BCTC - {display_proj_name}</title>')
    html.append('    <style>')
    html.append('        th.sortable { cursor: pointer; user-select: none; position: relative; }')
    html.append('        th.sortable:hover { background-color: #163C5E; }')
    html.append('        .sort-icon { font-size: 10px; margin-left: 4px; opacity: 0.6; }')
    html.append('        .top-row { background-color: #FFF7ED !important; font-weight: bold; }')
    html.append('        .top-row td { color: #C2410C !important; }')
    html.append('        .dropdown-panel { display: none; position: absolute; background: #FFFFFF; border: 1px solid #CBD5E1; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 6px; padding: 12px; z-index: 100; min-width: 220px; }')
    html.append('        .dropdown-panel label { display: block; margin-bottom: 6px; font-size: 12px; cursor: pointer; color: #334155; }')
    html.append('        .filter-btn { background-color: #FFFFFF; border: 1px solid #CBD5E1; color: #334155; padding: 6px 12px; border-radius: 4px; font-size: 12px; font-weight: bold; cursor: pointer; font-family: Arial, sans-serif; display: flex; align-items: center; gap: 5px; }')
    html.append('        .filter-btn:hover { background-color: #F1F5F9; }')
    html.append('    </style>')
    html.append('</head>')
    html.append('<body style="background-color: #F1F5F9; padding: 20px; font-family: Arial, sans-serif;">')
    html.append('<div style="max-width: 1050px; margin: 0 auto;">')
    
    # -------------------------------------------------------------
    # PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN
    # -------------------------------------------------------------
    html.append('    <div style="background-color: #E2E8F0; padding: 10px 16px; border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: bold; color: #1E293B; border: 1px solid #CBD5E1; border-bottom: none; font-size: 14px; display: flex; justify-content: space-between; align-items: center;">')
    html.append('        <span>✂️ PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN (Dành để Copy-Paste nhanh)</span>')
    html.append('        <button onclick="copyMessage()" style="background-color: #1F4E78; color: #FFFFFF; border: 1px solid #102A43; padding: 5px 14px; border-radius: 4px; font-weight: bold; cursor: pointer; font-size: 12px; font-family: Arial, sans-serif; display: flex; align-items: center; gap: 5px;">📋 Sao chép tin nhắn</button>')
    html.append('    </div>')
    html.append('    <div style="margin-bottom: 30px; border: 2px dashed #3B82F6; border-bottom-left-radius: 8px; border-bottom-right-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1);">')
    try:
        report_date_display = datetime.strptime(report_date_str, "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        report_date_display = report_date_str

    raw_message_text = f"""Kính gửi anh/chị kế toán Tập đoàn {display_proj_name},
Em xin gửi cập nhật tiến độ kiểm tra chéo ngày {report_date_display}:
⚠️ Đơn vị trọng điểm cần tập trung xử lý: {top_units_clean_str}
Nhờ anh/chị tiếp tục rà soát, điều chỉnh số liệu sổ sách.
Thời hạn: {deadline_str}
Trân trọng cảm ơn anh/chị.
Tài liệu hướng dẫn: {guideline_url}"""

    import html as html_lib
    escaped_raw_msg = html_lib.escape(raw_message_text, quote=True).replace("\r\n", "&#10;").replace("\n", "&#10;")

    html.append(f'        <div id="msgContent" data-raw-msg="{escaped_raw_msg}" style="font-family: Arial, sans-serif; font-size: 13.5px; color: #000000; line-height: 1.5; padding: 18px; background-color: #FFFFFF;">')
    html.append(f'            <p style="margin: 4px 0;">Kính gửi anh/chị kế toán Tập đoàn <strong>{display_proj_name}</strong>,</p>')
    html.append(f'            <p style="margin: 4px 0;">Em xin gửi cập nhật tiến độ kiểm tra chéo ngày <strong>{report_date_display}</strong>:</p>')
    html.append(f'            <p style="margin: 6px 0; background-color: #FFF7ED; padding: 8px 12px; border-left: 4px solid #F97316; color: #7C2D12; font-size: 13px;">')
    html.append(f'                ⚠️ <strong>Đơn vị trọng điểm cần tập trung xử lý:</strong> {top_units_clean_str}')
    html.append('            </p>')
    html.append('            <p style="margin: 4px 0;">Nhờ anh/chị tiếp tục rà soát, điều chỉnh số liệu sổ sách.</p>')
    html.append(f'            <p style="margin: 4px 0;"><strong>Thời hạn:</strong> {deadline_str}</p>')
    html.append('            <p style="margin: 4px 0;">Trân trọng cảm ơn anh/chị.</p>')
    html.append(f'            <p style="margin: 4px 0;"><strong>Tài liệu hướng dẫn:</strong> <a href="{guideline_url}" target="_blank" style="color: #1F4E78; text-decoration: underline;">{guideline_url}</a></p>')
    html.append('        </div>')
    html.append('    </div>')

    # -------------------------------------------------------------
    # PHẦN 2: BÁO CÁO CHI TIẾT CÁC ĐƠN VỊ
    # -------------------------------------------------------------
    html.append('    <div style="background-color: #E2E8F0; padding: 10px 16px; border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: bold; color: #1E293B; border: 1px solid #CBD5E1; border-bottom: none; font-size: 14px; display: flex; justify-content: space-between; align-items: center;">')
    html.append('        <span>📊 PHẦN 2: BÁO CÁO CHI TIẾT CÁC ĐƠN VỊ (Chi tiết theo 6 Nhóm Kiểm Tra Chéo)</span>')
    html.append('        <button onclick="exportPart2ToExcel()" style="background-color: #1F4E78; color: #FFFFFF; border: 1px solid #102A43; padding: 5px 14px; border-radius: 4px; font-weight: bold; cursor: pointer; font-size: 12px; font-family: Arial, sans-serif; display: flex; align-items: center; gap: 5px;">')
    html.append('            📥 Xuất Excel Chi Tiết (Phần 2)')
    html.append('        </button>')
    html.append('    </div>')
    html.append('    <div style="border: 1px solid #CBD5E1; border-bottom-left-radius: 8px; border-bottom-right-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1); background-color: #FFFFFF; padding: 20px; margin-bottom: 30px;">')
    
    # Executive Summary Card
    total_disc_rows = len(df_all)
    total_disc_units = len(unit_stats)
    
    html.append('        <div style="margin-bottom: 20px; background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; padding: 15px;">')
    html.append(f'            <h3 style="margin-top:0; margin-bottom: 10px; color: #1F4E78; font-size: 15px;">TÓM TẮT CHỈ SỐ KIỂM TRA CHÉO - {display_proj_name}</h3>')
    html.append('            <div style="display: flex; gap: 15px; flex-wrap: wrap;">')
    html.append(f'                <div style="flex: 1; min-width: 180px; background-color: #EFF6FF; border: 1px solid #BFDBFE; padding: 10px; border-radius: 6px; text-align: center;">')
    html.append(f'                    <div style="font-size: 11px; color: #1E40AF; font-weight: bold;">TỔNG SỐ DÒNG CHÊNH LỆCH</div>')
    html.append(f'                    <div style="font-size: 20px; font-weight: bold; color: #1E3A8A; margin-top: 4px;">{total_disc_rows}</div>')
    html.append('                </div>')
    html.append(f'                <div style="flex: 1; min-width: 180px; background-color: #FEF3C7; border: 1px solid #FDE68A; padding: 10px; border-radius: 6px; text-align: center;">')
    html.append(f'                    <div style="font-size: 11px; color: #92400E; font-weight: bold;">SỐ ĐƠN VỊ CÓ CHÊNH LỆCH</div>')
    html.append(f'                    <div style="font-size: 20px; font-weight: bold; color: #78350F; margin-top: 4px;">{total_disc_units}</div>')
    html.append('                </div>')
    html.append(f'                <div style="flex: 1; min-width: 180px; background-color: #FEE2E2; border: 1px solid #FCA5A5; padding: 10px; border-radius: 6px; text-align: center;">')
    html.append(f'                    <div style="font-size: 11px; color: #991B1B; font-weight: bold;">SỐ NHÓM CHECK THỰC TẾ</div>')
    html.append(f'                    <div style="font-size: 20px; font-weight: bold; color: #7F1D1D; margin-top: 4px;">{total_groups_count}</div>')
    html.append('                </div>')
    html.append('            </div>')
    html.append('        </div>')
    
    # Detail Tables for each group
    for grp in GROUPS_ORDER:
        df_grp = df_all[df_all["Group"] == grp].copy()
        if df_grp.empty:
            continue
            
        df_grp = df_grp.sort_values(by="AbsDiff", ascending=False)
        
        # Identify top 5 units in this group
        group_unit_counts = df_grp.groupby("ComCode")["AbsDiff"].sum().reset_index()
        top_5_in_grp = group_unit_counts.sort_values(by="AbsDiff", ascending=False).head(5)["ComCode"].tolist()
        
        html.append(f'        <div class="part2-group-block" data-group-name="{grp}" style="margin-top: 25px; margin-bottom: 15px;">')
        html.append(f'            <div style="background-color: #1F4E78; color: #FFFFFF; padding: 8px 12px; font-weight: bold; font-size: 13.5px; border-radius: 4px 4px 0 0; display: flex; justify-content: space-between; align-items: center;">')
        html.append(f'                <span>{grp}</span>')
        html.append(f'                <span style="font-family: Arial, sans-serif; font-size: 11px; background-color: #3B82F6; padding: 2px 8px; border-radius: 10px;">{len(df_grp)} chỉ tiêu</span>')
        html.append('            </div>')
        
        html.append('            <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; font-family:Arial, sans-serif; font-size:12px; border: 1px solid #CBD5E1;">')
        html.append('                <thead>')
        html.append('                    <tr style="background-color:#E2E8F0; color:#1E293B;">')
        html.append('                        <th style="width: 14%; padding: 8px 12px; text-align:left; border-right: 1px solid #CBD5E1;">Đơn vị</th>')
        html.append('                        <th style="width: 32%; padding: 8px 12px; text-align:left; border-right: 1px solid #CBD5E1;">Chỉ tiêu / Nguồn đối chiếu</th>')
        html.append('                        <th style="width: 18%; padding: 8px 12px; text-align:right; border-right: 1px solid #CBD5E1;">Giá trị A</th>')
        html.append('                        <th style="width: 18%; padding: 8px 12px; text-align:right; border-right: 1px solid #CBD5E1;">Giá trị B</th>')
        html.append('                        <th style="width: 18%; padding: 8px 12px; text-align:right;">Chênh lệch</th>')
        html.append('                    </tr>')
        html.append('                </thead>')
        html.append('                <tbody>')
        
        for idx, r in df_grp.iterrows():
            com_code = r["ComCode"]
            is_top = com_code in top_5_in_grp
            
            row_style = "background-color: #FFF7ED;" if is_top else ("background-color: #F8FAFC;" if idx % 2 == 1 else "background-color: #FFFFFF;")
            cell_bold = "font-weight: bold;" if is_top else ""
            com_display = com_code
            com_color = "color: #C2410C;" if is_top else "color: #0F172A;"
            
            val_a_str = format_currency_vn(r["Value1"])
            val_b_str = format_currency_vn(r["Value2"])
            diff_str = format_currency_vn(r["DiffValue"])
            
            # Guideline link badge HD
            hd_badge = f' <a href="{guideline_url}" target="_blank" style="text-decoration:none;"><span style="font-family: Arial, sans-serif; font-size: 10px; font-weight: bold; background-color: #0EA5E9; color: #FFFFFF; padding: 1px 4px; border-radius: 3px; vertical-align: middle;">HD</span></a>'
            
            html.append(f'                    <tr style="{row_style}">')
            html.append(f'                        <td style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:6px 12px; white-space:nowrap; {com_color} {cell_bold}">{com_display}</td>')
            html.append(f'                        <td style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:6px 12px; color: #334155; {cell_bold}">{r["Item"]}{hd_badge}<br><span style="font-size: 10.5px; color: #64748B;">({r["Compare"]})</span></td>')
            html.append(f'                        <td style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:6px 12px; text-align:right; white-space:nowrap; color: #334155; {cell_bold}">{val_a_str}</td>')
            html.append(f'                        <td style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:6px 12px; text-align:right; white-space:nowrap; color: #334155; {cell_bold}">{val_b_str}</td>')
            html.append(f'                        <td style="border-bottom:1px solid #E2E8F0; padding:6px 12px; text-align:right; white-space:nowrap; color: #DC2626; {cell_bold}">{diff_str}</td>')
            html.append('                    </tr>')
            
        html.append('                </tbody>')
        html.append('            </table>')
        
        # General recommendation box below table
        rec_text = GROUP_RECOMMENDATIONS.get(grp, "Rà soát lại số liệu sổ sách chi tiết giữa hai hệ thống.")
        html.append('            <div style="margin-top: 8px; padding: 8px 12px; background-color: #F0F9FF; border-left: 3px solid #0284C7; font-size: 11.5px; color: #0369A1;">')
        html.append(f'                💡 <strong>Khuyến nghị hành động chung:</strong> {rec_text}')
        html.append('            </div>')
        html.append('        </div>')
        
    html.append('    </div>')

    # -------------------------------------------------------------
    # PHẦN 3: THỐNG KÊ ĐƠN VỊ LỆCH TẠI NHIỀU PHÉP KIỂM TRA NHẤT
    # -------------------------------------------------------------
    html.append('    <div style="background-color: #E2E8F0; padding: 10px 16px; border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: bold; color: #1E293B; border: 1px solid #CBD5E1; border-bottom: none; font-size: 14px;">')
    html.append('        PHẦN 3: THỐNG KÊ ĐƠN VỊ LỆCH TẠI NHIỀU PHÉP KIỂM TRA NHẤT')
    html.append('    </div>')
    html.append('    <div style="border: 1px solid #CBD5E1; border-bottom-left-radius: 8px; border-bottom-right-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1); background-color: #FFFFFF; padding: 20px;">')
    
    html.append('        <div style="margin-bottom: 8px; font-size: 13px; color: #334155; font-weight: bold;">')
    html.append('            Bảng tổng hợp thống kê chênh lệch theo đơn vị (Thứ tự mặc định: Đơn vị trực thuộc → Số nhóm lệch giảm dần → Giá trị tuyệt đối giảm dần → Bộ sổ ADJ@ ở cuối)')
    html.append('        </div>')
    
    # Enhanced Filter and Sort Control Bar
    html.append('        <div style="display: flex; gap: 10px; flex-wrap: wrap; align-items: center; justify-content: space-between; margin-bottom: 14px; background-color: #F8FAFC; padding: 12px; border: 1px solid #E2E8F0; border-radius: 6px;">')
    
    # Left Filter Group
    html.append('            <div style="display: flex; gap: 8px; flex-wrap: wrap; align-items: center;">')
    html.append('                <input type="text" id="searchInput" onkeyup="filterTable()" placeholder="🔍 Tìm theo mã đơn vị..." style="padding: 6px 10px; border: 1px solid #CBD5E1; border-radius: 4px; font-size: 12px; width: 150px; font-family: Arial, sans-serif;">')
    
    html.append('                <select id="typeFilter" onchange="filterTable()" style="padding: 6px 8px; border: 1px solid #CBD5E1; border-radius: 4px; font-size: 12px; font-family: Arial, sans-serif;">')
    html.append('                    <option value="ALL">Tất cả bộ sổ</option>')
    html.append('                    <option value="UNIT">Chỉ đơn vị trực thuộc</option>')
    html.append('                    <option value="ADJ">Chỉ bộ sổ điều chỉnh (ADJ@)</option>')
    html.append('                </select>')
    
    # Multi-select Group Filter Button & Dropdown Panel
    html.append('                <div style="position: relative; display: inline-block;">')
    html.append('                    <button class="filter-btn" type="button" onclick="toggleDropdown(\'groupFilterPanel\')">')
    html.append('                        🏷️ Lọc theo Nhóm <span id="groupFilterCount" style="background: #3B82F6; color: white; padding: 1px 6px; border-radius: 10px; font-size: 10px;">Tất cả</span> ▾')
    html.append('                    </button>')
    html.append('                    <div id="groupFilterPanel" class="dropdown-panel" style="min-width: 250px;">')
    html.append('                        <div style="font-weight: bold; margin-bottom: 8px; border-bottom: 1px solid #E2E8F0; padding-bottom: 4px;">Chọn nhóm chênh lệch:</div>')
    for g_full in GROUPS_ORDER:
        g_code = GROUP_SHORT_MAP[g_full]
        g_read = GROUP_READABLE_MAP[g_full]
        html.append(f'                        <label><input type="checkbox" class="grp-checkbox" value="{g_code}" onchange="filterTable()" checked> {g_read}</label>')
    html.append('                        <div style="margin-top: 8px; pt: 4px; border-top: 1px solid #E2E8F0; display: flex; justify-content: space-between;">')
    html.append('                            <a href="javascript:void(0)" onclick="selectAllGroups(true)" style="font-size: 11px; color: #0284C7; text-decoration: none;">Chọn tất cả</a>')
    html.append('                            <a href="javascript:void(0)" onclick="selectAllGroups(false)" style="font-size: 11px; color: #DC2626; text-decoration: none;">Bỏ chọn hết</a>')
    html.append('                        </div>')
    html.append('                    </div>')
    html.append('                </div>')

    # Column Visibility Toggle Button & Dropdown Panel
    html.append('                <div style="position: relative; display: inline-block;">')
    html.append('                    <button class="filter-btn" type="button" onclick="toggleDropdown(\'colTogglePanel\')">')
    html.append('                        👁️ Hiện/Ẩn Cột ▾')
    html.append('                    </button>')
    html.append('                    <div id="colTogglePanel" class="dropdown-panel">')
    html.append('                        <div style="font-weight: bold; margin-bottom: 8px; border-bottom: 1px solid #E2E8F0; padding-bottom: 4px;">Hiển thị cột trong bảng:</div>')
    html.append('                        <label><input type="checkbox" onchange="toggleColumn(0, this.checked)" checked> Cột 1: Mã đơn vị / Bộ sổ</label>')
    html.append('                        <label><input type="checkbox" onchange="toggleColumn(1, this.checked)" checked> Cột 2: Tên các nhóm chênh lệch</label>')
    html.append('                        <label><input type="checkbox" onchange="toggleColumn(2, this.checked)" checked> Cột 3: Số chênh lệch</label>')
    html.append('                        <label><input type="checkbox" onchange="toggleColumn(3, this.checked)" checked> Cột 4: Tổng giá trị chênh lệch</label>')
    html.append('                        <label><input type="checkbox" onchange="toggleColumn(4, this.checked)" checked> Cột 5: Đánh giá ưu tiên</label>')
    html.append('                    </div>')
    html.append('                </div>')

    # Reset Sort & Default Priority Sort Button
    html.append('                <button onclick="resetDefaultSort()" style="background-color: #0284C7; color: #FFFFFF; border: none; padding: 6px 12px; border-radius: 4px; font-weight: bold; cursor: pointer; font-size: 12px; font-family: Arial, sans-serif;" title="Sắp xếp lại theo Ưu tiên: Đơn vị trực thuộc -> Số chênh lệch giảm dần -> Giá trị giảm dần -> ADJ@ ở cuối">')
    html.append('                    ↻ Sort Ưu Tiên Mặc Định')
    html.append('                </button>')
    html.append('            </div>')
    
    # Right Export Button
    html.append('            <button onclick="exportToExcel()" style="background-color: #1F4E78; color: #FFFFFF; border: 1px solid #102A43; padding: 6px 14px; border-radius: 4px; font-weight: bold; cursor: pointer; font-size: 12px; font-family: Arial, sans-serif;">')
    html.append('                Xuất Excel (.csv)')
    html.append('            </button>')
    html.append('        </div>')
    
    # PART 3 TABLE WITH 5 COLUMNS
    html.append('        <table id="statsTable" cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; font-family:Arial, sans-serif; font-size:12px; border: 1px solid #CBD5E1;">')
    html.append('            <thead>')
    html.append('                <tr style="background-color:#1F4E78; color:#FFFFFF;">')
    html.append('                    <th class="sortable col-0" onclick="sortTable(0)" style="width: 15%; padding: 10px 12px; text-align:left; border-right: 1px solid #334155;">Mã đơn vị / Bộ sổ <span id="sortCol0" class="sort-icon">⇅</span></th>')
    html.append('                    <th class="sortable col-1" onclick="sortTable(1)" style="width: 30%; padding: 10px 12px; text-align:left; border-right: 1px solid #334155;">Các nhóm chênh lệch <span id="sortCol1" class="sort-icon">⇅</span></th>')
    html.append('                    <th class="sortable col-2" onclick="sortTable(2)" style="width: 15%; padding: 10px 12px; text-align:center; border-right: 1px solid #334155;">Số chênh lệch <span id="sortCol2" class="sort-icon">⇅</span></th>')
    html.append('                    <th class="sortable col-3" onclick="sortTable(3)" style="width: 22%; padding: 10px 12px; text-align:right; border-right: 1px solid #334155;">Tổng giá trị chênh lệch (VND) <span id="sortCol3" class="sort-icon">⇅</span></th>')
    html.append('                    <th class="sortable col-4" onclick="sortTable(4)" style="width: 18%; padding: 10px 12px; text-align:center;">Đánh giá ưu tiên <span id="sortCol4" class="sort-icon">⇅</span></th>')
    html.append('                </tr>')
    html.append('            </thead>')
    html.append('            <tbody id="statsBody">')
    
    row_idx = 0
    for idx, r in unit_stats.iterrows():
        com_code = str(r["ComCode"]).strip()
        g_count = int(r["GroupCount"])
        item_count = int(r["ItemCount"])
        tot_diff = float(r["AbsDiff"])
        g_readable_str = r["GroupsReadableStr"]
        g_full_codes = r["GroupsFullCodes"]
        
        is_multi = g_count >= 2
        is_adj = com_code.startswith("ADJ@")
        is_top5 = com_code in top_5_units_sec1
        
        com_display = com_code
        
        row_class = "top-row" if is_top5 else ""
        row_style = "background-color: #FFF7ED;" if is_top5 else ("background-color: #F8FAFC;" if row_idx % 2 == 1 else "background-color: #FFFFFF;")
        cell_bold = "font-weight: bold;" if (is_top5 or is_multi) else ""
        com_color = "color: #C2410C;" if is_top5 else "color: #0F172A;"
        
        row_idx += 1
        
        priority_label = f"Ưu tiên cao ({g_count}/{total_groups_count} nhóm)" if is_multi else f"Thông thường (1/{total_groups_count} nhóm)"
        if is_adj:
            priority_label += " - Điều chỉnh CS"
            
        # Priority Rank Score for sorting: lower rank score = higher priority
        priority_rank = (1000 if is_adj else 0) + (1000 - item_count) * 10 + (1.0 / (tot_diff + 1.0))
        
        html.append(f'                <tr class="{row_class}" style="{row_style}" data-comcode="{com_code}" data-isadj="{1 if is_adj else 0}" data-itemcount="{item_count}" data-groupcount="{g_count}" data-absdiff="{tot_diff}" data-groups="{g_full_codes}" data-groupsread="{g_readable_str}" data-priority="{priority_label}" data-priorityrank="{priority_rank}">')
        html.append(f'                    <td class="col-0" style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:8px 12px; white-space:nowrap; mso-number-format:\'\\@\'; {com_color} {cell_bold}">{com_display}</td>')
        html.append(f'                    <td class="col-1" style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:8px 12px; text-align:left; color: #334155; {cell_bold}">{g_readable_str}</td>')
        html.append(f'                    <td class="col-2" style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:8px 12px; text-align:center; white-space:nowrap; mso-number-format:\'\\@\'; {cell_bold}"><strong>{item_count} chỉ tiêu</strong><br><span style="font-size:10.5px; color:#64748B;">({g_count}/{total_groups_count} nhóm)</span></td>')
        html.append(f'                    <td class="col-3" style="border-bottom:1px solid #E2E8F0; border-right:1px solid #E2E8F0; padding:8px 12px; text-align:right; white-space:nowrap; {com_color} {cell_bold}">{format_currency_vn(tot_diff)}</td>')
        html.append(f'                    <td class="col-4" style="border-bottom:1px solid #E2E8F0; padding:8px 12px; text-align:center; white-space:nowrap; color: #334155; {cell_bold}">{priority_label}</td>')
        html.append('                </tr>')
        
    html.append('            </tbody>')
    html.append('        </table>')
    
    html.append('        <div style="margin-top: 15px; padding: 10px 14px; background-color: #F8FAFC; border-left: 4px solid #1F4E78; font-size: 12px; color: #334155;">')
    html.append('            <strong>Hướng dẫn tương tác:</strong> Nhấp vào tiêu đề bất kỳ cột nào để sắp xếp (Tăng/Giảm hoặc Sort theo Thứ tự Ưu tiên). Sử dụng nút Lọc theo Nhóm để chọn các đơn vị có phát sinh chênh lệch ở các nhóm tương ứng. Sử dụng nút Hiện/Ẩn Cột để tùy chỉnh giao diện xem.')
    html.append('        </div>')
    
    html.append('    </div>')
    
    # Javascript for Table Sorting, Filtering, Group Multi-select, Column Toggling & Excel Export
    html.append('    <script>')
    html.append('    function copyMessage() {')
    html.append('        var msgElement = document.getElementById("msgContent");')
    html.append('        if (!msgElement) return;')
    html.append('        var textToCopy = msgElement.getAttribute("data-raw-msg");')
    html.append('        if (!textToCopy) {')
    html.append('            textToCopy = msgElement.innerText || msgElement.textContent || "";')
    html.append('        }')
    html.append('        var lines = textToCopy.replace(/\\r\\n/g, "\\n").replace(/\\r/g, "\\n").split("\\n").map(function(l) { return l.trim(); }).filter(function(l) { return l.length > 0; });')
    html.append('        var finalText = lines.join("\\n");')
    html.append('        if (navigator.clipboard && navigator.clipboard.writeText) {')
    html.append('            navigator.clipboard.writeText(finalText).then(function() {')
    html.append('                alert("Đã sao chép nội dung tin nhắn gửi Tập đoàn!");')
    html.append('            }).catch(function(err) {')
    html.append('                fallbackCopy(finalText);')
    html.append('            });')
    html.append('        } else {')
    html.append('            fallbackCopy(finalText);')
    html.append('        }')
    html.append('    }')
    html.append('')
    html.append('    function fallbackCopy(text) {')
    html.append('        var textarea = document.createElement("textarea");')
    html.append('        textarea.value = text;')
    html.append('        textarea.style.position = "fixed";')
    html.append('        textarea.style.opacity = "0";')
    html.append('        document.body.appendChild(textarea);')
    html.append('        textarea.select();')
    html.append('        try {')
    html.append('            document.execCommand("copy");')
    html.append('            alert("Đã sao chép nội dung tin nhắn gửi Tập đoàn!");')
    html.append('        } catch (e) {')
    html.append('            alert("Không thể sao chép tự động. Vui lòng chọn và sao chép thủ công.");')
    html.append('        }')
    html.append('        document.body.removeChild(textarea);')
    html.append('    }')
    html.append('    var currentSortCol = -1;')
    html.append('    var sortAsc = false;')
    
    html.append('    function toggleDropdown(panelId) {')
    html.append('        var panel = document.getElementById(panelId);')
    html.append('        var isVisible = panel.style.display === "block";')
    html.append('        document.querySelectorAll(".dropdown-panel").forEach(function(p) { p.style.display = "none"; });')
    html.append('        if (!isVisible) panel.style.display = "block";')
    html.append('    }')
    
    # Close dropdowns when clicking outside
    html.append('    document.addEventListener("click", function(e) {')
    html.append('        if (!e.target.closest(".dropdown-panel") && !e.target.closest(".filter-btn")) {')
    html.append('            document.querySelectorAll(".dropdown-panel").forEach(function(p) { p.style.display = "none"; });')
    html.append('        }')
    html.append('    });')
    
    html.append('    function selectAllGroups(selectState) {')
    html.append('        document.querySelectorAll(".grp-checkbox").forEach(function(cb) { cb.checked = selectState; });')
    html.append('        filterTable();')
    html.append('    }')
    
    html.append('    function filterTable() {')
    html.append('        var search = document.getElementById("searchInput").value.toLowerCase().trim();')
    html.append('        var type = document.getElementById("typeFilter").value;')
    html.append('        ')
    html.append('        // Get checked group checkboxes')
    html.append('        var selectedGroups = [];')
    html.append('        document.querySelectorAll(".grp-checkbox:checked").forEach(function(cb) { selectedGroups.push(cb.value); });')
    html.append('        ')
    html.append('        var totalGrpCheckboxes = document.querySelectorAll(".grp-checkbox").length;')
    html.append('        var countBadge = document.getElementById("groupFilterCount");')
    html.append('        if (selectedGroups.length === totalGrpCheckboxes) {')
    html.append('            countBadge.innerText = "Tất cả";')
    html.append('        } else if (selectedGroups.length === 0) {')
    html.append('            countBadge.innerText = "Không chọn";')
    html.append('        } else {')
    html.append('            countBadge.innerText = selectedGroups.length + " nhóm";')
    html.append('        }')
    html.append('        ')
    html.append('        var tbody = document.getElementById("statsBody");')
    html.append('        var rows = tbody.getElementsByTagName("tr");')
    html.append('        ')
    html.append('        for (var i = 0; i < rows.length; i++) {')
    html.append('            var row = rows[i];')
    html.append('            var comCode = row.getAttribute("data-comcode").toLowerCase();')
    html.append('            var isAdj = row.getAttribute("data-isadj") === "1";')
    html.append('            var rowGroups = (row.getAttribute("data-groups") || "").split(",");')
    html.append('            ')
    html.append('            var matchSearch = comCode.indexOf(search) !== -1;')
    html.append('            var matchType = true;')
    html.append('            if (type === "UNIT") matchType = !isAdj;')
    html.append('            if (type === "ADJ") matchType = isAdj;')
    html.append('            ')
    html.append('            var matchGroup = false;')
    html.append('            if (selectedGroups.length === 0) {')
    html.append('                matchGroup = false;')
    html.append('            } else if (selectedGroups.length === totalGrpCheckboxes) {')
    html.append('                matchGroup = true;')
    html.append('            } else {')
    html.append('                for (var g = 0; g < rowGroups.length; g++) {')
    html.append('                    if (selectedGroups.indexOf(rowGroups[g].trim()) !== -1) {')
    html.append('                        matchGroup = true;')
    html.append('                        break;')
    html.append('                    }')
    html.append('                }')
    html.append('            }')
    html.append('            ')
    html.append('            if (matchSearch && matchType && matchGroup) {')
    html.append('                row.style.display = "";')
    html.append('            } else {')
    html.append('                row.style.display = "none";')
    html.append('            }')
    html.append('        }')
    html.append('    }')
    
    html.append('    function toggleColumn(colIdx, isChecked) {')
    html.append('        var displayVal = isChecked ? "" : "none";')
    html.append('        document.querySelectorAll(".col-" + colIdx).forEach(function(el) {')
    html.append('            el.style.display = displayVal;')
    html.append('        });')
    html.append('    }')
    
    html.append('    function sortTable(colIdx) {')
    html.append('        var tbody = document.getElementById("statsBody");')
    html.append('        var rows = Array.from(tbody.getElementsByTagName("tr"));')
    html.append('        ')
    html.append('        if (currentSortCol === colIdx) {')
    html.append('            sortAsc = !sortAsc;')
    html.append('        } else {')
    html.append('            currentSortCol = colIdx;')
    html.append('            sortAsc = (colIdx === 0 || colIdx === 1); // Alphabetical asc for col 0 & 1, desc for numbers')
    html.append('        }')
    html.append('        ')
    html.append('        // Update icons')
    html.append('        for (var c = 0; c < 5; c++) {')
    html.append('            var icon = document.getElementById("sortCol" + c);')
    html.append('            if (c === colIdx) {')
    html.append('                icon.innerText = sortAsc ? "▲" : "▼";')
    html.append('                icon.style.opacity = "1";')
    html.append('            } else {')
    html.append('                icon.innerText = "⇅";')
    html.append('                icon.style.opacity = "0.6";')
    html.append('            }')
    html.append('        }')
    html.append('        ')
    html.append('        rows.sort(function(a, b) {')
    html.append('            var valA, valB;')
    html.append('            if (colIdx === 0) {')
    html.append('                valA = a.getAttribute("data-comcode").toLowerCase();')
    html.append('                valB = b.getAttribute("data-comcode").toLowerCase();')
    html.append('                return sortAsc ? valA.localeCompare(valB) : valB.localeCompare(valA);')
    html.append('            } else if (colIdx === 1) {')
    html.append('                valA = a.getAttribute("data-groupsread").toLowerCase();')
    html.append('                valB = b.getAttribute("data-groupsread").toLowerCase();')
    html.append('                return sortAsc ? valA.localeCompare(valB) : valB.localeCompare(valA);')
    html.append('            } else if (colIdx === 2) {')
    html.append('                valA = parseInt(a.getAttribute("data-itemcount") || a.getAttribute("data-groupcount"));')
    html.append('                valB = parseInt(b.getAttribute("data-itemcount") || b.getAttribute("data-groupcount"));')
    html.append('                return sortAsc ? valA - valB : valB - valA;')
    html.append('            } else if (colIdx === 3) {')
    html.append('                valA = parseFloat(a.getAttribute("data-absdiff"));')
    html.append('                valB = parseFloat(b.getAttribute("data-absdiff"));')
    html.append('                return sortAsc ? valA - valB : valB - valA;')
    html.append('            } else if (colIdx === 4) {')
    html.append('                valA = parseFloat(a.getAttribute("data-priorityrank"));')
    html.append('                valB = parseFloat(b.getAttribute("data-priorityrank"));')
    html.append('                return sortAsc ? valA - valB : valB - valA;')
    html.append('            }')
    html.append('        });')
    html.append('        ')
    html.append('        rows.forEach(function(row) { tbody.appendChild(row); });')
    html.append('    }')
    
    html.append('    function resetDefaultSort() {')
    html.append('        document.getElementById("searchInput").value = "";')
    html.append('        document.getElementById("typeFilter").value = "ALL";')
    html.append('        selectAllGroups(true);')
    html.append('        currentSortCol = 4; // Priority rank column')
    html.append('        sortAsc = true;')
    html.append('        for (var c = 0; c < 5; c++) {')
    html.append('            var icon = document.getElementById("sortCol" + c);')
    html.append('            if (c === 4) {')
    html.append('                icon.innerText = "▲";')
    html.append('                icon.style.opacity = "1";')
    html.append('            } else {')
    html.append('                icon.innerText = "⇅";')
    html.append('                icon.style.opacity = "0.6";')
    html.append('            }')
    html.append('        }')
    html.append('        var tbody = document.getElementById("statsBody");')
    html.append('        var rows = Array.from(tbody.getElementsByTagName("tr"));')
    html.append('        rows.sort(function(a, b) {')
    html.append('            var rankA = parseFloat(a.getAttribute("data-priorityrank"));')
    html.append('            var rankB = parseFloat(b.getAttribute("data-priorityrank"));')
    html.append('            return rankA - rankB;')
    html.append('        });')
    html.append('        rows.forEach(function(row) {')
    html.append('            row.style.display = "";')
    html.append('            tbody.appendChild(row);')
    html.append('        });')
    html.append('    }')
    
    html.append('    function exportToExcel() {')
    html.append('        var table = document.getElementById("statsTable");')
    html.append('        var csv = [];')
    html.append('        for (var i = 0; i < table.rows.length; i++) {')
    html.append('            var row = [], cols = table.rows[i].querySelectorAll("td, th");')
    html.append('            if (table.rows[i].style.display === "none") continue;')
    html.append('            for (var j = 0; j < cols.length; j++) {')
    html.append('                if (cols[j].style.display === "none") continue;')
    html.append('                var text = cols[j].innerText.replace(/⇅|▲|▼/g, "").replace(/\\n/g, " ").trim();')
    html.append('                if (j === 0 || j === 2) {')
    html.append('                    row.push(\'="\' + text.replace(/"/g, \'""\') + \'"\');')
    html.append('                } else {')
    html.append('                    row.push(\'"\' + text.replace(/"/g, \'""\') + \'"\');')
    html.append('                }')
    html.append('            }')
    html.append('            csv.push(row.join(","));')
    html.append('        }')
    html.append('        var csvString = "\\uFEFF" + csv.join("\\n");')
    html.append('        var blob = new Blob([csvString], { type: "text/csv;charset=utf-8;" });')
    html.append('        var link = document.createElement("a");')
    html.append('        var url = URL.createObjectURL(blob);')
    html.append(f'       link.setAttribute("href", url);')
    html.append(f'       link.setAttribute("download", "Thong_ke_don_vi_lech_cross_check_{project_name}_{report_date_str}.csv");')
    html.append('        document.body.appendChild(link);')
    html.append('        link.click();')
    html.append('        document.body.removeChild(link);')
    html.append('    }')
    html.append('')
    html.append('    function exportPart2ToExcel() {')
    html.append('        var csv = [];')
    html.append('        csv.push([\'"Nhóm kiểm tra"\', \'"Đơn vị"\', \'"Chỉ tiêu / Nguồn đối chiếu"\', \'"Giá trị A"\', \'"Giá trị B"\', \'"Chênh lệch"\' ].join(","));')
    html.append('        var blocks = document.querySelectorAll(".part2-group-block");')
    html.append('        blocks.forEach(function(block) {')
    html.append('            var grpName = block.getAttribute("data-group-name") || "";')
    html.append('            var rows = block.querySelectorAll("table tbody tr");')
    html.append('            rows.forEach(function(tr) {')
    html.append('                var cols = tr.querySelectorAll("td");')
    html.append('                if (cols.length >= 5) {')
    html.append('                    var unit = cols[0].innerText.replace(/\\n/g, " ").trim();')
    html.append('                    var item = cols[1].innerText.replace(/HD/g, "").replace(/\\n/g, " ").replace(/\\s+/g, " ").trim();')
    html.append('                    var valA = cols[2].innerText.replace(/\\n/g, " ").trim();')
    html.append('                    var valB = cols[3].innerText.replace(/\\n/g, " ").trim();')
    html.append('                    var diff = cols[4].innerText.replace(/\\n/g, " ").trim();')
    html.append('                    var rowData = [')
    html.append('                        \'"\' + grpName.replace(/"/g, \'""\') + \'"\',')
    html.append('                        \'="\' + unit.replace(/"/g, \'""\') + \'"\',')
    html.append('                        \'"\' + item.replace(/"/g, \'""\') + \'"\',')
    html.append('                        \'"\' + valA.replace(/"/g, \'""\') + \'"\',')
    html.append('                        \'"\' + valB.replace(/"/g, \'""\') + \'"\',')
    html.append('                        \'"\' + diff.replace(/"/g, \'""\') + \'"\'')
    html.append('                    ];')
    html.append('                    csv.push(rowData.join(","));')
    html.append('                }')
    html.append('            });')
    html.append('        });')
    html.append('        var csvString = "\\uFEFF" + csv.join("\\n");')
    html.append('        var blob = new Blob([csvString], { type: "text/csv;charset=utf-8;" });')
    html.append('        var link = document.createElement("a");')
    html.append('        var url = URL.createObjectURL(blob);')
    html.append('        link.setAttribute("href", url);')
    html.append(f'       link.setAttribute("download", "Chi_tiet_cross_check_Phan_2_{project_name}_{report_date_str}.csv");')
    html.append('        document.body.appendChild(link);')
    html.append('        link.click();')
    html.append('        document.body.removeChild(link);')
    html.append('    }')
    html.append('    </script>')
    html.append('</div>')
    html.append('</body>')
    html.append('</html>')
    
    # Save HTML file
    out_dir = f"Output/{project_name}/Kiểm tra chéo"
    os.makedirs(out_dir, exist_ok=True)
    out_html_path = os.path.join(out_dir, f"Bao_cao_cross_check_{report_date_str}.html")
    
    html_content = "\n".join(html)
    with open(out_html_path, "w", encoding="utf-8") as f:
        f.write(html_content)
        
    print(f"Đã xuất thành công báo cáo HTML kiểm tra chéo tại: {out_html_path}")
    
    # Also save HTML report & Excel analysis report in Project/<Project>/Output/
    proj_out_dir = f"Project/{project_name}/Output"
    os.makedirs(proj_out_dir, exist_ok=True)
    
    proj_html_path = os.path.join(proj_out_dir, f"Bao_cao_cross_check_{report_date_str}.html")
    with open(proj_html_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"Đã xuất thành công báo cáo HTML kiểm tra chéo tại: {proj_html_path}")

    if export_excel:
        excel_path = os.path.join(proj_out_dir, "cross-check-analysis.xlsx")
        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            df_all.to_excel(writer, sheet_name="CrossCheckDetails", index=False)
            unit_stats[["ComCode", "GroupsReadableStr", "GroupCount", "AbsDiff"]].to_excel(writer, sheet_name="UnitSummary", index=False)
            
        print(f"Đã xuất thành công file Excel tại: {excel_path}")
        import shutil
        out_excel_path = os.path.join(out_dir, "cross-check-analysis.xlsx")
        shutil.copy2(excel_path, out_excel_path)
        print(f"Đã đồng bộ file Excel sang: {out_excel_path}")

def main():
    parser = argparse.ArgumentParser(description="Tạo báo cáo kiểm tra chéo (Cross-check) HTML cho BCons, OAG...")
    parser.add_argument("--project", "-p", type=str, default="all", help="Tên dự án cần xử lý (BCons, OAG, hoặc all).")
    parser.add_argument("--date", "-d", type=str, default=datetime.now().strftime("%Y-%m-%d"), help="Ngày lập báo cáo (YYYY-MM-DD).")
    parser.add_argument("--deadline", type=str, default=None, help="Thời hạn xử lý kiểm tra chéo.")
    parser.add_argument("--export-excel", action="store_true", default=False, help="Tùy chọn xuất file Excel độc lập (mặc định: Không xuất, chỉ xuất HTML).")
    parser.add_argument("--guideline-url", type=str, default=None, help="Tùy chọn ghi đè URL tài liệu hướng dẫn.")
    parser.add_argument("pos_date", nargs="?", default=None, help="Ngày lập báo cáo dạng positional (backward compatibility).")
    
    args = parser.parse_args()
    report_date = args.pos_date if args.pos_date else args.date
    
    projects = ["BCons", "OAG", "VIMC", "SGC"] if args.project.lower() == "all" else [args.project]
    for proj in projects:
        print(f"--- Đang xử lý Cross-check cho {proj} (Ngày: {report_date}) ---")
        process_project_cross_check(proj, report_date_str=report_date, deadline_str=args.deadline, export_excel=args.export_excel, guideline_url=args.guideline_url)

if __name__ == "__main__":
    main()

