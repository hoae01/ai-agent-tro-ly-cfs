import os
import sys
import json
import openpyxl
import pandas as pd
import argparse
from datetime import datetime

# Configure sys.stdout/stderr to handle UTF-8 console print on Windows
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

DEFAULT_GUIDELINE_URL = "https://docs.google.com/spreadsheets/d/1DKL59xJ1i8ULhXiKKnqzQshf2V4X2PSC/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true"

PROJECT_GUIDELINE_MAP = {
    "SGC": "https://docs.google.com/spreadsheets/d/1ak12949d7I13qmYXUkPUpDb455TPN5wdGfLc9LE5s4E/edit?usp=drive_link",
    "BCons": DEFAULT_GUIDELINE_URL,
    "OAG": DEFAULT_GUIDELINE_URL,
    "VIMC": DEFAULT_GUIDELINE_URL,
}

DEFAULT_DEADLINE = "30/10/2026 (Đã quá hạn)"

PROJECT_DEADLINE_MAP = {
    "SGC": "30/10/2026 (Đã quá hạn)",
    "BCons": "22/8/2026 (Đã quá hạn)",
    "OAG": "15/7/2026 (Đã quá hạn)",
    "VIMC": "30/10/2026 (Đã quá hạn)",
}

def format_company_code(code, project_name):
    if pd.isna(code):
        return ""
    try:
        val = float(code)
        if val.is_integer():
            if project_name == "BCons":
                return f"{int(val):03d}"
            else:
                return str(int(val))
        else:
            return str(code)
    except ValueError:
        return str(code)

def format_currency(value):
    if pd.isna(value):
        return "0"
    try:
        val = int(round(value))
        if val < 0:
            return f"({abs(val):,})"
        else:
            return f"{val:,}"
    except (ValueError, TypeError):
        return str(value)

def get_company_name(project_folder):
    mapping = {
        "BCons": "BCons",
        "OAG": "OpenAsia",
        "VIMC": "VIMC",
        "SGC": "Saigon Co.op"
    }
    return mapping.get(project_folder, project_folder)

def append_history_row(file_path, row_data):
    wb = openpyxl.load_workbook(file_path)
    if "Report_History" not in wb.sheetnames:
        ws = wb.create_sheet("Report_History")
        headers = ["ReportDateISO", "ReportDate", "Unmatched", "Unbooked", "Invalid", "AR_Unmatched", "AP_Unmatched", "SourceCreatedTime", "Company"]
        ws.append(headers)
    else:
        ws = wb["Report_History"]
        
    headers = [cell.value for cell in ws[1]]
    
    is_duplicate = False
    for r in range(max(2, ws.max_row - 20), ws.max_row + 1):
        row_vals = {}
        for col_idx, header in enumerate(headers, 1):
            row_vals[header] = ws.cell(row=r, column=col_idx).value
            
        date_val = row_vals.get("ReportDate")
        time_val = row_vals.get("SourceCreatedTime")
        if date_val and time_val:
            norm_hist_date = date_val.strftime("%Y-%m-%d") if hasattr(date_val, "strftime") else str(date_val)[:10]
            norm_curr_date = row_data["ReportDate"].strftime("%Y-%m-%d") if hasattr(row_data["ReportDate"], "strftime") else str(row_data["ReportDate"])[:10]
            
            # Normalize times: change 'T' to space, keep only YYYY-MM-DD HH:MM:SS (19 chars)
            norm_hist_time = time_val.strftime("%Y-%m-%d %H:%M:%S") if hasattr(time_val, "strftime") else str(time_val).replace("T", " ")
            if len(norm_hist_time) > 19: norm_hist_time = norm_hist_time[:19]
            
            norm_curr_time = row_data["SourceCreatedTime"].replace("T", " ")
            if len(norm_curr_time) > 19: norm_curr_time = norm_curr_time[:19]
            
            if norm_hist_date == norm_curr_date and norm_hist_time == norm_curr_time:
                is_duplicate = True
                break
                
    if is_duplicate:
        print(f"Dữ liệu ngày {row_data['ReportDate'].strftime('%Y-%m-%d') if hasattr(row_data['ReportDate'], 'strftime') else row_data['ReportDate']} với thời gian tạo {row_data['SourceCreatedTime']} đã tồn tại. Bỏ qua ghi đè.")
        wb.close()
        return False
        
    row_to_append = []
    for header in headers:
        val = row_data.get(header, "")
        row_to_append.append(val)
        
    ws.append(row_to_append)
    wb.save(file_path)
    wb.close()
    print(f"Đã cập nhật lịch sử đối soát trong {file_path}")
    return True

def analyze_project(project_name, project_dir, use_system_date=False, custom_date=None, custom_deadline=None, hide_change=False, guideline_url=None):
    input_dir = os.path.join(project_dir, "Input")
    control_dir = os.path.join(project_dir, "Control")
    
    ar_ap_file = os.path.join(input_dir, "inter-ar-ap.xlsx")
    sale_pur_file = os.path.join(input_dir, "inter-sale-pur.xlsx")
    control_file = os.path.join(control_dir, "Daily_Reconciliation_Control.xlsx")
    
    has_ar_ap = os.path.exists(ar_ap_file)
    has_sale_pur = os.path.exists(sale_pur_file)
    has_control = os.path.exists(control_file)
    
    if not has_control:
        os.makedirs(control_dir, exist_ok=True)
        wb_init = openpyxl.Workbook()
        ws_init = wb_init.active
        ws_init.title = "Report_History"
        headers = ["ReportDateISO", "ReportDate", "Unmatched", "Unbooked", "Invalid", "AR_Unmatched", "AP_Unmatched", "SourceCreatedTime", "Company"]
        ws_init.append(headers)
        wb_init.save(control_file)
        wb_init.close()
        has_control = True
        print(f"Đã tự động khởi tạo file Control tại: {control_file}")
        
    if not has_ar_ap and not has_sale_pur:
        return {
            "project_name": project_name,
            "status": "ERROR",
            "error_msg": "Thiếu cả 2 file inter-ar-ap.xlsx và inter-sale-pur.xlsx trong thư mục Input"
        }
        
    try:
        # Read info (prefer sale_pur_file first, fall back to ar_ap_file)
        created_time_str = None
        if custom_date:
            try:
                dt_custom = datetime.strptime(custom_date, "%Y-%m-%d")
                now_time = datetime.now().time()
                dt = datetime.combine(dt_custom.date(), now_time)
                created_time_str = dt.strftime("%m/%d/%Y %H:%M:%S")
            except Exception as e:
                print(f"Lỗi phân tích custom_date: {e}. Sử dụng thời gian hệ thống.")
                created_time_str = datetime.now().strftime("%m/%d/%Y %H:%M:%S")
        elif use_system_date:
            created_time_str = datetime.now().strftime("%m/%d/%Y %H:%M:%S")
        else:
            info_files_to_check = []
            if has_sale_pur:
                info_files_to_check.append(sale_pur_file)
            if has_ar_ap:
                info_files_to_check.append(ar_ap_file)
                
            for info_file in info_files_to_check:
                try:
                    df_info = pd.read_excel(info_file, sheet_name='Info')
                    for col in df_info.columns:
                        rows = df_info[df_info[col] == "Created time:"]
                        if not rows.empty:
                            val_col = df_info.columns[list(df_info.columns).index(col) + 1]
                            created_time_str = str(rows[val_col].values[0]).strip()
                            break
                    if created_time_str:
                        break
                except Exception:
                    pass
                
        if not created_time_str:
            created_time_str = datetime.now().strftime("%m/%d/%Y %H:%M:%S")
            
        try:
            dt = datetime.strptime(created_time_str, "%m/%d/%Y %H:%M:%S")
        except ValueError:
            try:
                dt = datetime.strptime(created_time_str, "%Y-%m-%d %H:%M:%S")
            except ValueError:
                dt = datetime.now()
                
        report_date_str = dt.strftime("%Y-%m-%d")
        report_date_dt = pd.to_datetime(report_date_str)
        report_date_iso = f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d}"
        source_created_time = dt.strftime("%Y-%m-%d %H:%M:%S")
        
        # Read Data
        rename_cols = {
            'Loại nhóm': 'ConsolidateStatus.GroupType',
            'Kiểu dữ liệu': 'ConsolidateStatus.DataType'
        }
        
        if has_aa := has_ar_ap:
            df_aa = pd.read_excel(ar_ap_file, sheet_name='Data')
            df_aa = df_aa.rename(columns=rename_cols)
        else:
            df_aa = pd.DataFrame(columns=['Công ty', 'N.bộ C.ty', 'ConsolidateStatus.GroupType', 'ConsolidateStatus.DataType', 'Giao dịch', 'Giá trị'])
            
        if has_sp := has_sale_pur:
            df_sp = pd.read_excel(sale_pur_file, sheet_name='Data')
            df_sp = df_sp.rename(columns=rename_cols)
        else:
            df_sp = pd.DataFrame(columns=['Công ty', 'N.bộ C.ty', 'ConsolidateStatus.GroupType', 'ConsolidateStatus.DataType', 'Giao dịch', 'Giá trị'])
        
        # 5 Metrics
        ap_unmatched = 0
        ar_unmatched = 0
        if not df_aa.empty and 'ConsolidateStatus.GroupType' in df_aa.columns and 'ConsolidateStatus.DataType' in df_aa.columns:
            ap_unmatched = int(df_aa[(df_aa['ConsolidateStatus.GroupType'] == 'AP') & (df_aa['ConsolidateStatus.DataType'] == 'UNMATCHED')]['Giao dịch'].sum())
            ar_unmatched = int(df_aa[(df_aa['ConsolidateStatus.GroupType'] == 'AR') & (df_aa['ConsolidateStatus.DataType'] == 'UNMATCHED')]['Giao dịch'].sum())
            
        unmatched = 0
        unbooked = 0
        invalid = 0
        if not df_sp.empty and 'ConsolidateStatus.DataType' in df_sp.columns:
            unmatched = int(df_sp[df_sp['ConsolidateStatus.DataType'] == 'UNMATCHED']['Giao dịch'].sum())
            unbooked = int(df_sp[df_sp['ConsolidateStatus.DataType'] == 'UNBOOKED']['Giao dịch'].sum())
            invalid = int(df_sp[df_sp['ConsolidateStatus.DataType'] == 'INVALID']['Giao dịch'].sum())
            
        company_name = get_company_name(project_name)
        row_data = {
            "ReportDateISO": report_date_iso,
            "ReportDate": report_date_dt,
            "Unmatched": unmatched,
            "Unbooked": unbooked,
            "Invalid": invalid,
            "AR_Unmatched": ar_unmatched,
            "AP_Unmatched": ap_unmatched,
            "SourceCreatedTime": source_created_time,
            "Company": company_name
        }
        
        # Read History BEFORE appending today's data
        df_history = pd.read_excel(control_file, sheet_name="Report_History")
        df_history = df_history.fillna("")
        
        prev_row = None
        if not df_history.empty:
            # Filter history by Company to ensure we compare with same company
            comp_hist = df_history[df_history['Company'] == company_name]
            if comp_hist.empty:
                comp_hist = df_history
                
            # Parse ReportDate column
            comp_hist = comp_hist.copy()
            comp_hist['ParsedDate'] = pd.to_datetime(comp_hist['ReportDate'], errors='coerce')
            comp_hist = comp_hist.dropna(subset=['ParsedDate'])
            
            # Sort by date and source time
            comp_hist = comp_hist.sort_values(by=['ParsedDate', 'SourceCreatedTime'], ascending=True)
            
            # Get latest date before today
            comp_hist_before = comp_hist[comp_hist['ParsedDate'] < report_date_dt]
            if not comp_hist_before.empty:
                prev_row = comp_hist_before.iloc[-1].to_dict()
            else:
                # If no date before, check if there's any row at all that is not today's duplicate
                # We want the last entry in the sorted list that has a different timestamp
                non_today = comp_hist[comp_hist['SourceCreatedTime'] != source_created_time]
                if not non_today.empty:
                    prev_row = non_today.iloc[-1].to_dict()
        
        # Append history to file
        appended = append_history_row(control_file, row_data)
        
        # Priority Lists
        priority_data = {
            "Sales chưa khớp": [],
            "Sales chưa ghi sổ": [],
            "Purchase chưa khớp": [],
            "Purchase chưa ghi sổ": [],
            "AR chưa khớp": [],
            "AP chưa khớp": []
        }
        
        # Group SALE & PUR non-matched
        if not df_sp.empty:
            for gt, display_gt in [("SALE", "Sales"), ("PUR", "Purchase")]:
                for dt_type, display_dt in [("UNMATCHED", "chưa khớp"), ("UNBOOKED", "chưa ghi sổ")]:
                    key = f"{display_gt} {display_dt}"
                    sub = df_sp[(df_sp['ConsolidateStatus.GroupType'] == gt) & (df_sp['ConsolidateStatus.DataType'] == dt_type)]
                    if not sub.empty:
                        grouped = sub.groupby('Công ty')['Giao dịch'].sum().reset_index()
                        grouped = grouped.sort_values(by='Giao dịch', ascending=False)
                        for _, r in grouped.iterrows():
                            c_code = format_company_code(r['Công ty'], project_name)
                            priority_data[key].append(f"{c_code} ({int(r['Giao dịch'])} giao dịch)")
                            
        # Group AR & AP non-matched
        if not df_aa.empty:
            for gt, display_gt in [("AR", "AR"), ("AP", "AP")]:
                key = f"{display_gt} chưa khớp"
                sub = df_aa[(df_aa['ConsolidateStatus.GroupType'] == gt) & (df_aa['ConsolidateStatus.DataType'] == 'UNMATCHED')]
                if not sub.empty:
                    grouped = sub.groupby('Công ty')['Giao dịch'].sum().reset_index()
                    grouped = grouped.sort_values(by='Giao dịch', ascending=False)
                    for _, r in grouped.iterrows():
                        c_code = format_company_code(r['Công ty'], project_name)
                        priority_data[key].append(f"{c_code} ({int(r['Giao dịch'])} giao dịch)")
                        
        # Detail Tables
        # Unmatched in SALE-PUR
        unmatched_details = []
        sub_unmatched = df_sp[df_sp['ConsolidateStatus.DataType'] == 'UNMATCHED']
        if not sub_unmatched.empty:
            grouped = sub_unmatched.groupby('Công ty').agg(
                gd=('Giao dịch', 'sum'),
                val=('Giá trị', 'sum')
            ).reset_index().sort_values(by='gd', ascending=False)
            for _, r in grouped.iterrows():
                unmatched_details.append({
                    "company": format_company_code(r['Công ty'], project_name),
                    "count": int(r['gd']),
                    "value": float(r['val'])
                })
                
        # Unbooked in SALE-PUR
        unbooked_details = []
        sub_unbooked = df_sp[df_sp['ConsolidateStatus.DataType'] == 'UNBOOKED']
        if not sub_unbooked.empty:
            grouped = sub_unbooked.groupby('Công ty').agg(
                gd=('Giao dịch', 'sum'),
                val=('Giá trị', 'sum')
            ).reset_index().sort_values(by='gd', ascending=False)
            for _, r in grouped.iterrows():
                unbooked_details.append({
                    "company": format_company_code(r['Công ty'], project_name),
                    "count": int(r['gd']),
                    "value": float(r['val'])
                })
                
        # Invalid in SALE-PUR
        invalid_details = []
        sub_invalid = df_sp[df_sp['ConsolidateStatus.DataType'] == 'INVALID']
        if not sub_invalid.empty:
            grouped = sub_invalid.groupby('Công ty').agg(
                gd=('Giao dịch', 'sum'),
                val=('Giá trị', 'sum')
            ).reset_index().sort_values(by='gd', ascending=False)
            for _, r in grouped.iterrows():
                invalid_details.append({
                    "company": format_company_code(r['Công ty'], project_name),
                    "count": int(r['gd']),
                    "value": float(r['val'])
                })
                
        # AR unmatched
        ar_details = []
        sub_ar = df_aa[(df_aa['ConsolidateStatus.GroupType'] == 'AR') & (df_aa['ConsolidateStatus.DataType'] == 'UNMATCHED')]
        if not sub_ar.empty:
            grouped = sub_ar.groupby('Công ty').agg(
                gd=('Giao dịch', 'sum'),
                val=('Giá trị', 'sum')
            ).reset_index().sort_values(by='gd', ascending=False)
            for _, r in grouped.iterrows():
                ar_details.append({
                    "company": format_company_code(r['Công ty'], project_name),
                    "count": int(r['gd']),
                    "value": float(r['val'])
                })
                
        # AP unmatched
        ap_details = []
        sub_ap = df_aa[(df_aa['ConsolidateStatus.GroupType'] == 'AP') & (df_aa['ConsolidateStatus.DataType'] == 'UNMATCHED')]
        if not sub_ap.empty:
            grouped = sub_ap.groupby('Công ty').agg(
                gd=('Giao dịch', 'sum'),
                val=('Giá trị', 'sum')
            ).reset_index().sort_values(by='gd', ascending=False)
            for _, r in grouped.iterrows():
                ap_details.append({
                    "company": format_company_code(r['Công ty'], project_name),
                    "count": int(r['gd']),
                    "value": float(r['val'])
                })
                
        return {
            "project_name": project_name,
            "company_name": company_name,
            "status": "SUCCESS",
            "report_date": report_date_str,
            "source_created_time": source_created_time,
            "today": row_data,
            "prev": prev_row,
            "priority": priority_data,
            "deadline": custom_deadline if custom_deadline is not None else PROJECT_DEADLINE_MAP.get(project_name, DEFAULT_DEADLINE),
            "hide_change": True if (project_name == "VIMC" or hide_change) else False,
            "guideline_url": guideline_url or PROJECT_GUIDELINE_MAP.get(project_name, DEFAULT_GUIDELINE_URL),
            "details": {
                "unmatched": unmatched_details,
                "unbooked": unbooked_details,
                "invalid": invalid_details,
                "ar": ar_details,
                "ap": ap_details
            }
        }
        
    except Exception as e:
        return {
            "project_name": project_name,
            "status": "ERROR",
            "error_msg": f"Lỗi xử lý dự án: {str(e)}"
        }

def build_project_html_section(proj_data):
    if proj_data["status"] == "ERROR":
        err_html = f"""
        <div style="margin-bottom: 20px; border: 2px solid red; padding: 15px; background-color: #FFF0F0;">
            <h2 style="color: red; margin-top: 0;">DỰ ÁN: {proj_data['project_name']} - LỖI DỮ LIỆU</h2>
            <p><strong>Chi tiết lỗi:</strong> {proj_data['error_msg']}</p>
        </div>
        """
        return err_html, "", ""
        
    pname = proj_data["company_name"]
    rdate = datetime.strptime(proj_data["report_date"], "%Y-%m-%d").strftime("%d/%m/%Y")
    
    # Calculate percentage changes
    today = proj_data["today"]
    prev = proj_data["prev"]
    
    change_para = ""
    if prev:
        # unbooked change
        prev_unbooked = prev.get("Unbooked", 0)
        curr_unbooked = today["Unbooked"]
        unbooked_diff = curr_unbooked - prev_unbooked
        
        # unmatched change
        prev_unmatched = prev.get("Unmatched", 0)
        curr_unmatched = today["Unmatched"]
        unmatched_diff = curr_unmatched - prev_unmatched
        
        unbooked_pct = round(abs(unbooked_diff) / prev_unbooked * 100) if prev_unbooked and prev_unbooked != 0 else 0
        unmatched_pct = round(abs(unmatched_diff) / prev_unmatched * 100) if prev_unmatched and prev_unmatched != 0 else 0
        
        unbooked_dir = "tăng" if unbooked_diff > 0 else "giảm" if unbooked_diff < 0 else "không đổi"
        unmatched_dir = "tăng" if unmatched_diff > 0 else "giảm" if unmatched_diff < 0 else "không đổi"
        
        if unbooked_diff == 0 and unmatched_diff == 0:
            change_para = "Số lượng hóa đơn chưa ghi sổ và chưa khớp không thay đổi so với ngày hôm trước."
        elif unbooked_diff == 0:
            change_para = f"Số lượng hóa đơn chưa khớp đã {unmatched_dir} {unmatched_pct}% so với ngày hôm trước (số lượng chưa ghi sổ không đổi)."
        elif unmatched_diff == 0:
            change_para = f"Số lượng hóa đơn chưa ghi sổ đã {unbooked_dir} {unbooked_pct}% so với ngày hôm trước (số lượng chưa khớp không đổi)."
        else:
            if unbooked_dir == unmatched_dir:
                change_para = f"Số lượng hóa đơn chưa ghi sổ và chưa khớp đã {unbooked_dir} lần lượt {unbooked_pct}% và {unmatched_pct}% so với ngày hôm trước."
            else:
                change_para = f"Số lượng hóa đơn chưa ghi sổ và chưa khớp đã {unbooked_dir}/{unmatched_dir} lần lượt {unbooked_pct}% và {unmatched_pct}% so với ngày hôm trước."
    else:
        change_para = "Không có dữ liệu lịch sử đối soát ngày hôm trước để so sánh chênh lệch."

    if proj_data.get("hide_change", False) or proj_data["project_name"] in ["VIMC", "SGC"]:
        change_para = ""

    # Tính toán đơn vị trọng điểm cần chú ý (ưu tiên các đơn vị có Giao dịch Mua/Bán chưa ghi sổ nhiều nhất xếp trước, sau đó đến tổng số giao dịch lệch)
    unbooked_counts = {}
    for item in proj_data["details"].get("unbooked", []):
        u = item["company"]
        unbooked_counts[u] = unbooked_counts.get(u, 0) + item["count"]

    total_counts = {}
    for cat in ["unmatched", "unbooked", "invalid", "ar", "ap"]:
        for item in proj_data["details"].get(cat, []):
            u = item["company"]
            total_counts[u] = total_counts.get(u, 0) + item["count"]

    # Ưu tiên đơn vị có unbooked > 0 xếp trước (sắp xếp giảm dần theo unbooked), sau đó là total_counts
    all_units = list(set(list(unbooked_counts.keys()) + list(total_counts.keys())))
    sorted_units = sorted(
        all_units,
        key=lambda u: (unbooked_counts.get(u, 0), total_counts.get(u, 0)),
        reverse=True
    )
    top_units = [(u, total_counts.get(u, 0)) for u in sorted_units[:5] if total_counts.get(u, 0) > 0]
    top_units_str = ", ".join([f"<strong>{u[0]}</strong>" for u in top_units if u[1] > 0])
    
    # ----------------------------------------------------
    # PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN
    # ----------------------------------------------------
    top_units_clean_list = [u[0] for u in top_units if u[1] > 0]
    top_units_clean_str = ", ".join(top_units_clean_list)
    
    change_text = f"{change_para}<br>\n        " if change_para else ""
    tin_nhan_html = f"""
    <div style="font-family: Arial, sans-serif; font-size: 13px; color: #000000; line-height: 1.5; padding: 15px; background-color: #FFFFFF; border: 1px solid #E2E8F0;">
        <p>Kính gửi anh/chị kế toán Tập đoàn <strong>{pname}</strong>,</p>
        <p>Em xin gửi cập nhật tiến độ đối soát giao dịch và công nợ nội bộ ngày <strong>{rdate}</strong> như sau:</p>
        <p>{change_text}Số lượng chưa khớp và chưa ghi sổ còn lại lần lượt là <strong>{today['Unmatched']:,}</strong> và <strong>{today['Unbooked']:,}</strong>.</p>
    """
    
    if top_units_clean_list:
        tin_nhan_html += f"""
        <!-- Khuyến nghị trọng điểm cần tập trung xử lý -->
        <div style="
              margin: 10px 0 16px 0;
              padding: 10px 12px;
              background-color: #FFF7ED;
              border-left: 4px solid #F97316;
              font-size: 12.5px;
              color: #7C2D12;
              line-height: 1.45;
            ">
            <strong>⚠️ Đơn vị trọng điểm cần chú ý:</strong> {top_units_clean_str}
        </div>
        """
        
    tin_nhan_html += """
        <p style="margin-top: 12px;">Nhờ các chị tiếp tục thực hiện rà soát và xử lý các chênh lệch.</p>
        """
        
    dl = proj_data.get("deadline") or PROJECT_DEADLINE_MAP.get(proj_data["project_name"], DEFAULT_DEADLINE)
    tin_nhan_html += f"""
        <p style="margin-top: 12px;"><strong>Thời hạn:</strong> {dl}</p>
        """
        
    guideline_url = proj_data.get("guideline_url") or PROJECT_GUIDELINE_MAP.get(proj_data["project_name"], DEFAULT_GUIDELINE_URL)
    tin_nhan_html += f"""
        <p style="margin-top: 12px; margin-bottom: 12px;">
            <strong>Tài liệu hướng dẫn:</strong> <a href="{guideline_url}" target="_blank" style="color: #1F4E78; text-decoration: underline;">{guideline_url}</a>
        </p>
        
        <p style="margin-top: 15px;">Trân trọng cảm anh/chị.</p>
    </div>
    """

    # Build raw message for clean copy
    raw_lines = [
        f"Kính gửi anh/chị kế toán Tập đoàn {pname},",
        f"Em xin gửi cập nhật tiến độ đối soát giao dịch và công nợ nội bộ ngày {rdate} như sau:"
    ]
    if change_para:
        raw_lines.append(change_para)
    raw_lines.append(f"Số lượng chưa khớp và chưa ghi sổ còn lại lần lượt là {today['Unmatched']:,} và {today['Unbooked']:,}.")
    if top_units_clean_str:
        raw_lines.append(f"⚠️ Đơn vị trọng điểm cần chú ý: {top_units_clean_str}")
    raw_lines.append("Nhờ các anh/chị tiếp tục thực hiện rà soát và xử lý các chênh lệch.")
    raw_lines.append(f"Thời hạn: {dl}")
    raw_lines.append(f"Tài liệu hướng dẫn: {guideline_url}")
    raw_lines.append("Trân trọng cảm ơn anh/chị.")
    raw_msg_attr = "&#10;".join(raw_lines).replace('"', '&quot;')
    
    # ----------------------------------------------------
    # PHẦN 2: BÁO CÁO CHI TIẾT CÁC ĐƠN VỊ
    # ----------------------------------------------------
    # Helper to generate rows for detail tables
    def gen_table_rows(details_list):
        if not details_list:
            return '<tr style="background-color:#FFFFFF;"><td colspan="3" style="border-bottom:1px solid #D9E2E8; padding:5px 6px; text-align:center; color:green;">Không có dữ liệu chênh lệch</td></tr>'
        
        top_units_set = set([u[0] for u in top_units if u[1] > 0])
        
        html = ""
        total_cnt = 0
        total_val = 0.0
        # Sắp xếp giảm dần theo count
        sorted_list = sorted(details_list, key=lambda x: x['count'], reverse=True)
        for idx, row in enumerate(sorted_list):
            is_highlight = idx < 5 and row['count'] > 0
            bg = "#FFF7ED" if is_highlight else ("#FFFFFF" if idx % 2 == 0 else "#F8FBFD")
            
            unit_style = "color: #C2410C; font-weight: bold;" if is_highlight else "color: #000000;"
            unit_name = row['company']
            
            html += f"""
            <tr style="background-color:{bg};">
                <td style="border-bottom:1px solid #D9E2E8; padding:5px 6px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; {unit_style}" title="{unit_name}">{unit_name}</td>
                <td style="border-bottom:1px solid #D9E2E8; padding:5px 6px; text-align:right; white-space:nowrap; font-weight: {'bold' if is_highlight else 'normal'};">{row['count']:,}</td>
                <td style="border-bottom:1px solid #D9E2E8; padding:5px 8px; text-align:right; white-space:nowrap; font-weight: {'bold' if is_highlight else 'normal'};">{format_currency(row['value'])}</td>
            </tr>
            """
            total_cnt += row['count']
            total_val += row['value']
            
        html += f"""
        <tr style="background-color:#C6EAF8; font-weight:bold; border-top: 1px solid #7DD3FC;">
            <td style="padding:5px 6px;">Tổng cộng</td>
            <td style="padding:5px 6px; text-align:right; white-space:nowrap;">{total_cnt:,}</td>
            <td style="padding:5px 8px; text-align:right; white-space:nowrap;">{format_currency(total_val)}</td>
        </tr>
        """
        return html

    unmatched_rows = gen_table_rows(proj_data["details"]["unmatched"])
    unbooked_rows = gen_table_rows(proj_data["details"]["unbooked"])
    invalid_rows = gen_table_rows(proj_data["details"]["invalid"])
    ar_rows = gen_table_rows(proj_data["details"]["ar"])
    ap_rows = gen_table_rows(proj_data["details"]["ap"])
    
    bao_cao_html = f"""
    <div style="font-family: Arial, sans-serif; font-size: 13px; color: #000000; line-height: 1.4; padding: 18px; background-color: #FFFFFF; border: 1px solid #CBD5E1;">
        <div style="
              margin-bottom: 14px;
              padding: 8px 12px;
              background-color: #1F4E78;
              color: #FFFFFF;
              font-weight: bold;
              font-size: 14px;
              border-radius: 4px;
            ">
            BÁO CÁO ĐỐI SOÁT GIAO DỊCH NỘI BỘ - {pname}
        </div>
        <p>Kính gửi ban lãnh đạo và bộ phận kế toán Tập đoàn <strong>{pname}</strong>,</p>
        <p>Hệ thống CFS xin gửi báo cáo chi tiết kết quả đối soát số liệu giao dịch nội bộ ngày <strong>{rdate}</strong> như sau:</p>
        <p>{change_text}Số lượng chưa khớp và chưa ghi sổ còn lại lần lượt là <strong>{today['Unmatched']:,}</strong> và <strong>{today['Unbooked']:,}</strong>.</p>
        
        <!-- Sales & Purchase Tables (3 Columns) -->
        <table role="presentation" cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed; margin-bottom: 24px;">
            <tbody>
                <tr>
                    <!-- UNMATCHED -->
                    <td style="width:33.33%; vertical-align:top; padding-right:10px;">
                        <div style="border: 1px solid #CBD5E1; border-radius: 6px; overflow: hidden; background-color: #FFFFFF; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
                            <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed; font-family:Arial,Helvetica,sans-serif; font-size:11.5px;">
                                <tbody>
                                    <tr style="background-color:#C6EAF8;">
                                        <td style="padding:5px 6px; font-weight:bold;">LOẠI</td>
                                        <td colspan="2" style="padding:5px 6px; text-align:center; font-weight:bold;">UNMATCHED</td>
                                    </tr>
                                    <tr>
                                        <td colspan="3" style="padding:5px 6px; color:#FF0000; font-weight:bold; text-transform:uppercase; text-align:center; border-bottom:1px solid #E2E8F0;">GIAO DỊCH CHƯA KHỚP</td>
                                    </tr>
                                    <tr style="background-color:#C6EAF8; border-bottom:1px solid #94A3B8;">
                                        <th style="width: 34%; padding:5px 6px; text-align:left;">Đơn vị</th>
                                        <th style="width: 20%; padding:5px 6px; text-align:right;">Số GD</th>
                                        <th style="width: 46%; padding:5px 8px; text-align:right;">Giá trị</th>
                                    </tr>
                                    {unmatched_rows}
                                </tbody>
                            </table>
                        </div>
                    </td>
                    
                    <!-- UNBOOKED -->
                    <td style="width:33.33%; vertical-align:top; padding-left:5px; padding-right:5px;">
                        <div style="border: 1px solid #CBD5E1; border-radius: 6px; overflow: hidden; background-color: #FFFFFF; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
                            <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed; font-family:Arial,Helvetica,sans-serif; font-size:11.5px;">
                                <tbody>
                                    <tr style="background-color:#C6EAF8;">
                                        <td style="padding:5px 6px; font-weight:bold;">LOẠI</td>
                                        <td colspan="2" style="padding:5px 6px; text-align:center; font-weight:bold;">UNBOOKED</td>
                                    </tr>
                                    <tr>
                                        <td colspan="3" style="padding:5px 6px; color:#FF0000; font-weight:bold; text-transform:uppercase; text-align:center; border-bottom:1px solid #E2E8F0;">GIAO DỊCH CHƯA GHI SỔ</td>
                                    </tr>
                                    <tr style="background-color:#C6EAF8; border-bottom:1px solid #94A3B8;">
                                        <th style="width: 34%; padding:5px 6px; text-align:left;">Đơn vị</th>
                                        <th style="width: 20%; padding:5px 6px; text-align:right;">Số GD</th>
                                        <th style="width: 46%; padding:5px 8px; text-align:right;">Giá trị</th>
                                    </tr>
                                    {unbooked_rows}
                                </tbody>
                            </table>
                        </div>
                    </td>
                    
                    <!-- INVALID -->
                    <td style="width:33.33%; vertical-align:top; padding-left:10px;">
                        <div style="border: 1px solid #CBD5E1; border-radius: 6px; overflow: hidden; background-color: #FFFFFF; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
                            <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed; font-family:Arial,Helvetica,sans-serif; font-size:11.5px;">
                                <tbody>
                                    <tr style="background-color:#C6EAF8;">
                                        <td style="padding:5px 6px; font-weight:bold;">LOẠI</td>
                                        <td colspan="2" style="padding:5px 6px; text-align:center; font-weight:bold;">INVALID</td>
                                    </tr>
                                    <tr>
                                        <td colspan="3" style="padding:5px 6px; color:#FF0000; font-weight:bold; text-transform:uppercase; text-align:center; border-bottom:1px solid #E2E8F0;">GIAO DỊCH CẦN BỔ SUNG THÔNG TIN</td>
                                    </tr>
                                    <tr style="background-color:#C6EAF8; border-bottom:1px solid #94A3B8;">
                                        <th style="width: 34%; padding:5px 6px; text-align:left;">Đơn vị</th>
                                        <th style="width: 20%; padding:5px 6px; text-align:right;">Số GD</th>
                                        <th style="width: 46%; padding:5px 8px; text-align:right;">Giá trị</th>
                                    </tr>
                                    {invalid_rows}
                                </tbody>
                            </table>
                        </div>
                    </td>
                </tr>
            </tbody>
        </table>
        
        <!-- AR/AP Tables (2 Columns) -->
        <table role="presentation" cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed;">
            <tbody>
                <tr>
                    <!-- AR -->
                    <td style="width:50%; vertical-align:top; padding-right:10px;">
                        <div style="border: 1px solid #CBD5E1; border-radius: 6px; overflow: hidden; background-color: #FFFFFF; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
                            <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed; font-family:Arial,Helvetica,sans-serif; font-size:11.5px;">
                                <tbody>
                                    <tr style="background-color:#C6EAF8;">
                                        <td style="padding:5px 6px; font-weight:bold;">AR/AP</td>
                                        <td colspan="2" style="padding:5px 6px; text-align:center; font-weight:bold;">AR</td>
                                    </tr>
                                    <tr>
                                        <td style="padding:4px 6px; color:#FF0000; font-weight:bold;">Trạng thái</td>
                                        <td colspan="2" style="padding:4px 6px; text-align:center;">UNMATCHED</td>
                                    </tr>
                                    <tr>
                                        <td colspan="3" style="padding:5px 6px; color:#FF0000; font-weight:bold; text-transform:uppercase; text-align:center; border-bottom:1px solid #E2E8F0;">CÔNG NỢ PHẢI THU CHƯA KHỚP</td>
                                    </tr>
                                    <tr style="background-color:#C6EAF8; border-bottom:1px solid #94A3B8;">
                                        <th style="width: 34%; padding:5px 6px; text-align:left;">Đơn vị</th>
                                        <th style="width: 20%; padding:5px 6px; text-align:right;">Số GD</th>
                                        <th style="width: 46%; padding:5px 8px; text-align:right;">Giá trị</th>
                                    </tr>
                                    {ar_rows}
                                </tbody>
                            </table>
                        </div>
                    </td>
                    
                    <!-- AP -->
                    <td style="width:50%; vertical-align:top; padding-left:10px;">
                        <div style="border: 1px solid #CBD5E1; border-radius: 6px; overflow: hidden; background-color: #FFFFFF; box-shadow: 0 1px 3px rgba(0,0,0,0.04);">
                            <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; table-layout:fixed; font-family:Arial,Helvetica,sans-serif; font-size:11.5px;">
                                <tbody>
                                    <tr style="background-color:#C6EAF8;">
                                        <td style="padding:5px 6px; font-weight:bold;">AR/AP</td>
                                        <td colspan="2" style="padding:5px 6px; text-align:center; font-weight:bold;">AP</td>
                                    </tr>
                                    <tr>
                                        <td style="padding:4px 6px; color:#FF0000; font-weight:bold;">Trạng thái</td>
                                        <td colspan="2" style="padding:4px 6px; text-align:center;">UNMATCHED</td>
                                    </tr>
                                    <tr>
                                        <td colspan="3" style="padding:5px 6px; color:#FF0000; font-weight:bold; text-transform:uppercase; text-align:center; border-bottom:1px solid #E2E8F0;">CÔNG NỢ PHẢI TRẢ CHƯA KHỚP</td>
                                    </tr>
                                    <tr style="background-color:#C6EAF8; border-bottom:1px solid #94A3B8;">
                                        <th style="width: 34%; padding:5px 6px; text-align:left;">Đơn vị</th>
                                        <th style="width: 20%; padding:5px 6px; text-align:right;">Số GD</th>
                                        <th style="width: 46%; padding:5px 8px; text-align:right;">Giá trị</th>
                                    </tr>
                                    {ap_rows}
                                </tbody>
                            </table>
                        </div>
                    </td>
                </tr>
            </tbody>
        </table>
    </div>
    """
    
    return tin_nhan_html, bao_cao_html, raw_msg_attr



def main():
    parser = argparse.ArgumentParser(description="Đối soát dữ liệu CFS hàng ngày.")
    parser.add_argument("--use-system-date", action="store_true", help="Sử dụng ngày hiện tại của hệ thống cho báo cáo.")
    parser.add_argument("--date", type=str, default=None, help="Chỉ định ngày cụ thể (định dạng YYYY-MM-DD).")
    parser.add_argument("--deadline", type=str, default=None, help="Chỉ định thời hạn xử lý chênh lệch.")
    parser.add_argument("--hide-change", action="store_true", help="Bỏ câu so sánh tăng giảm số lượng hóa đơn so với ngày hôm trước.")
    parser.add_argument("--project", "-p", type=str, default="all", help="Tên dự án cần xử lý (BCons, OAG, VIMC, hoặc all).")
    parser.add_argument("--guideline-url", type=str, default=None, help="Chỉ định URL tài liệu hướng dẫn.")
    args = parser.parse_args()

    script_dir = os.path.dirname(os.path.abspath(__file__))
    workspace_dir = os.path.abspath(os.path.join(script_dir, "../../../.."))
    if not os.path.exists(os.path.join(workspace_dir, "Project")):
        workspace_dir = r"C:\Users\PC\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS"
        
    project_base_dir = os.path.join(workspace_dir, "Project")
    output_base_dir = os.path.join(workspace_dir, "Output")
    print(f"Thư mục làm việc: {workspace_dir}")
    print(f"Thư mục Project: {project_base_dir}")
    print(f"Thư mục Output: {output_base_dir}")
    
    if not os.path.exists(project_base_dir):
        print(f"Lỗi: Không tìm thấy thư mục Project tại {project_base_dir}")
        sys.exit(1)
        
    projects = []
    for name in os.listdir(project_base_dir):
        path = os.path.join(project_base_dir, name)
        if os.path.isdir(path):
            if os.path.exists(os.path.join(path, "Input")):
                projects.append(name)
                
    if args.project.lower() != "all":
        projects = [p for p in projects if p.lower() == args.project.lower()]
        
    print(f"Danh sách dự án phát hiện được: {projects}")
    
    results = []
    for proj in projects:
        proj_dir = os.path.join(project_base_dir, proj)
        print(f"\n--- Đang xử lý dự án: {proj} ---")
        res = analyze_project(proj, proj_dir, use_system_date=args.use_system_date, custom_date=args.date, custom_deadline=args.deadline, hide_change=args.hide_change, guideline_url=args.guideline_url)
        results.append(res)
        
        # Output individual project HTML email to Output/<proj>/Đối chiếu giao dịch nội bộ/
        if res["status"] == "SUCCESS":
            proj_output_dir = os.path.join(output_base_dir, proj, "Đối chiếu giao dịch nội bộ")
            if not os.path.exists(proj_output_dir):
                os.makedirs(proj_output_dir)
            individual_html_path = os.path.join(proj_output_dir, f"Bao_cao_doi_chieu_noi_bo_{res['report_date']}.html")
            
            proj_direct_output_dir = os.path.join(project_base_dir, proj, "Output")
            if not os.path.exists(proj_direct_output_dir):
                os.makedirs(proj_direct_output_dir)
            proj_direct_html_path = os.path.join(proj_direct_output_dir, f"Bao_cao_doi_chieu_noi_bo_{res['report_date']}.html")
            
            pname = res["company_name"]
            tin_nhan_block, bao_cao_block, raw_msg_attr = build_project_html_section(res)
            individual_html_content = f"""<html>
<head>
    <meta charset="utf-8">
    <title>Báo cáo Đối soát Giao dịch nội bộ - {pname}</title>
    <style>
        .copy-btn {{
            background-color: #1F4E78;
            color: #FFFFFF;
            border: 1px solid #102A43;
            padding: 5px 14px;
            border-radius: 4px;
            font-weight: bold;
            cursor: pointer;
            font-size: 12px;
            font-family: Arial, sans-serif;
            display: inline-flex;
            align-items: center;
            gap: 5px;
            transition: all 0.2s ease;
        }}
        .copy-btn:hover {{
            background-color: #153E65;
        }}
    </style>
</head>
<body style="background-color: #F1F5F9; padding: 20px; font-family: Arial, sans-serif;">
<div style="max-width: 1180px; margin: 0 auto;">

    <!-- ========================================== -->
    <!-- PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN -->
    <!-- ========================================== -->
    <div style="background-color: #E2E8F0; padding: 10px 16px; border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: bold; color: #1E293B; border: 1px solid #CBD5E1; border-bottom: none; font-size: 14px; display: flex; justify-content: space-between; align-items: center;">
        <span>✂️ PHẦN 1: TIN NHẮN GỬI TẬP ĐOÀN (Dành để Copy-Paste nhanh qua Zalo/Teams/Viber)</span>
        <button id="copyBtn" onclick="copyMessage()" class="copy-btn">📋 Sao chép tin nhắn</button>
    </div>
    <div style="margin-bottom: 30px; border: 2px dashed #3B82F6; border-bottom-left-radius: 8px; border-bottom-right-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1);">
        <div id="msgContent" data-raw-msg="{raw_msg_attr}">
            {tin_nhan_block}
        </div>
    </div>

    <!-- ========================================== -->
    <!-- PHẦN 2: BÁO CÁO CHI TIẾT CÁC ĐƠN VỊ -->
    <!-- ========================================== -->
    <div style="background-color: #E2E8F0; padding: 10px 16px; border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: bold; color: #1E293B; border: 1px solid #CBD5E1; border-bottom: none; font-size: 14px;">
        📊 PHẦN 2: BÁO CÁO CHI TIẾT CÁC ĐƠN VỊ (Trình bày dạng Bảng biểu gửi Email)
    </div>
    <div style="border: 1px solid #CBD5E1; border-bottom-left-radius: 8px; border-bottom-right-radius: 8px; overflow: hidden; box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1);">
        {bao_cao_block}
    </div>

    <script>
    function copyMessage() {{
        var msgDiv = document.getElementById("msgContent");
        if (!msgDiv) return;
        var textToCopy = msgDiv.getAttribute("data-raw-msg");
        if (!textToCopy) {{
            textToCopy = msgDiv.innerText || msgDiv.textContent || "";
        }}
        var lines = textToCopy.replace(/\\r\\n/g, "\\n").replace(/\\r/g, "\\n").split("\\n").map(function(l) {{ return l.trim(); }}).filter(function(l) {{ return l.length > 0; }});
        var finalText = lines.join("\\n");
        
        function onCopied() {{
            var btn = document.getElementById("copyBtn");
            if (btn) {{
                var orig = btn.innerHTML;
                btn.innerHTML = "✅ Đã sao chép!";
                setTimeout(function() {{ btn.innerHTML = orig; }}, 2000);
            }} else {{
                alert("Đã sao chép nội dung tin nhắn gửi Tập đoàn!");
            }}
        }}

        if (navigator.clipboard && navigator.clipboard.writeText) {{
            navigator.clipboard.writeText(finalText).then(onCopied).catch(function(err) {{
                fallbackCopy(finalText);
            }});
        }} else {{
            fallbackCopy(finalText);
        }}
    }}

    function fallbackCopy(text) {{
        var textarea = document.createElement("textarea");
        textarea.value = text;
        textarea.style.position = "fixed";
        textarea.style.opacity = "0";
        document.body.appendChild(textarea);
        textarea.select();
        try {{
            document.execCommand("copy");
            var btn = document.getElementById("copyBtn");
            if (btn) {{
                var orig = btn.innerHTML;
                btn.innerHTML = "✅ Đã sao chép!";
                setTimeout(function() {{ btn.innerHTML = orig; }}, 2000);
            }} else {{
                alert("Đã sao chép nội dung tin nhắn gửi Tập đoàn!");
            }}
        }} catch (e) {{
            alert("Không thể sao chép tự động. Vui lòng chọn và sao chép thủ công.");
        }}
        document.body.removeChild(textarea);
    }}
    </script>
</div>
</body>
</html>
"""
            with open(individual_html_path, "w", encoding="utf-8") as f:
                f.write(individual_html_content)
            print(f"Đã xuất file email gộp cho dự án {proj} tại: {individual_html_path}")
            
            with open(proj_direct_html_path, "w", encoding="utf-8") as f:
                f.write(individual_html_content)
            print(f"Đã xuất file email gộp cho dự án {proj} tại: {proj_direct_html_path}")
        else:
            print(f"Bỏ qua (SKIP) dự án {proj}: {res.get('error_msg', 'Không có dữ liệu')}")
    
    print("\n================== HOÀN THÀNH XỬ LÝ ==================")

if __name__ == "__main__":
    main()
