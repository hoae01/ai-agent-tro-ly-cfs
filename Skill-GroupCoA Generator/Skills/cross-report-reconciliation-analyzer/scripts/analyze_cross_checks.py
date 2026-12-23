import os
import sys
import json
import re
import argparse
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# Configure sys.stdout/stderr to handle UTF-8 console print on Windows
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

def normalize_company_name(name):
    if pd.isna(name) or name is None:
        return ""
    # Replace non-breaking spaces and strip
    name_str = str(name).replace("\xa0", " ").strip()
    return name_str

def get_base_company_name(name):
    name_str = normalize_company_name(name)
    # Remove ADJ@ prefix
    if name_str.startswith("ADJ@"):
        name_str = name_str[4:]
    # Remove suffixes
    suffixes = [".HO.CS", ".HO", ".CS"]
    for suffix in suffixes:
        if name_str.endswith(suffix):
            name_str = name_str[:-len(suffix)]
            break
    return name_str.strip()

def parse_number(val):
    if pd.isna(val) or val is None:
        return None, "not_available"
    if isinstance(val, (int, float)):
        return float(val), "available"
    
    val_str = str(val).replace("\xa0", " ").strip()
    if val_str in ("", "-", "–", "—"):
        return None, "not_available"
    
    # Handle negative numbers in parentheses: (123,456)
    is_negative = False
    if val_str.startswith("(") and val_str.endswith(")"):
        is_negative = True
        val_str = val_str[1:-1].strip()
        
    # Clean characters: remove spaces
    val_str = val_str.replace(" ", "")
    
    # Dynamic decimal/thousands separator parsing
    if "," in val_str and "." in val_str:
        if val_str.rfind(",") > val_str.rfind("."):
            # Comma is decimal, dot is thousands
            val_str = val_str.replace(".", "").replace(",", ".")
        else:
            # Dot is decimal, comma is thousands
            val_str = val_str.replace(",", "")
    elif "," in val_str:
        parts = val_str.split(",")
        if len(parts) == 2 and len(parts[1]) != 3:
            # e.g., 1,5 -> decimal
            val_str = val_str.replace(",", ".")
        else:
            # e.g., 1,000 -> thousands
            val_str = val_str.replace(",", "")
            
    try:
        num = float(val_str)
        if is_negative:
            num = -num
        return num, "available"
    except ValueError:
        return None, "invalid_format"

def format_currency_vn(value):
    if value is None or pd.isna(value) or value == "":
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

def format_currency_standard(value):
    if value is None:
        return "-"
    try:
        val = int(round(value))
        if val < 0:
            return f"({abs(val):,})"
        else:
            return f"{val:,}"
    except (ValueError, TypeError):
        return str(value)

def detect_table_header(row_cells):
    norm_cells = [str(c).replace("\xa0", " ").strip().lower() if not pd.isna(c) and c is not None else "" for c in row_cells]
    
    has_company = any("công ty" in c or "đơn vị" in c for c in norm_cells)
    has_diff = any("chênh lệch" in c or "difference" in c for c in norm_cells)
    
    if has_company and has_diff:
        company_idx = -1
        diff_idx = -1
        for idx, c in enumerate(norm_cells):
            if "công ty" in c or "đơn vị" in c:
                company_idx = idx
            elif "chênh lệch" in c or "difference" in c:
                diff_idx = idx
                
        # Find value columns (everything that is not company or difference, and has non-empty header)
        val_indices = []
        for idx in range(len(row_cells)):
            if idx != company_idx and idx != diff_idx:
                cell_val = row_cells[idx]
                if cell_val is not None and str(cell_val).strip() != "":
                    val_indices.append(idx)
                
        return {
            "is_header": True,
            "company_idx": company_idx,
            "diff_idx": diff_idx,
            "val_indices": val_indices,
            "headers": [str(c).replace("\xa0", " ").strip() if not pd.isna(c) and c is not None else "" for c in row_cells]
        }
    return {"is_header": False}

def calculate_relative_diff(val_a, val_b, diff):
    if val_a is None and val_b is None:
        return None
    num_a = abs(val_a) if val_a is not None else 0.0
    num_b = abs(val_b) if val_b is not None else 0.0
    max_val = max(num_a, num_b)
    if max_val == 0:
        return 0.0
    return abs(diff) / max_val

def get_rules_for_control(ctrl, source_unit, diff):
    ctrl_lower = ctrl.lower()
    hypotheses = []
    actions = []
    
    if "bs equation" in ctrl_lower or "cân đối" in ctrl_lower:
        hypotheses = [
            "Bảng cân đối số phát sinh (Trial Balance) của đơn vị chưa cân.",
            "Thiếu tài khoản trong ánh xạ (mapping) chỉ tiêu tài sản hoặc nguồn vốn.",
            "Bút toán điều chỉnh hợp nhất chỉ được hạch toán ở một vế (Tài sản hoặc Nguồn vốn)."
        ]
        actions = [
            f"Yêu cầu đơn vị {source_unit} kiểm tra Bảng cân đối số phát sinh (Trial Balance) xem đã cân hay chưa.",
            "Rà soát lại danh mục tài khoản (Chart of Accounts) xem có tài khoản nào mới phát sinh chưa được ánh xạ lên Báo cáo tài chính.",
            "Kiểm tra các bút toán điều chỉnh hoặc loại trừ hợp nhất tại đơn vị này."
        ]
    elif "cash/cf" in ctrl_lower or "tiền" in ctrl_lower:
        hypotheses = [
            "Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.",
            "Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.",
            "Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ."
        ]
        actions = [
            f"Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị {source_unit} trên BS và CF.",
            "Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.",
            "Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ."
        ]
    elif "chi phí trung gian" in ctrl_lower or "621" in ctrl_lower or "622" in ctrl_lower or "627" in ctrl_lower:
        hypotheses = [
            "Chưa thực hiện bút toán kết chuyển chi phí cuối kỳ sang TK 154 hoặc 632.",
            "Bút toán kết chuyển bị thiếu hoặc sai tỷ lệ.",
            "Có phát sinh bút toán hạch toán thủ công sau khi đã khóa sổ và kết chuyển."
        ]
        actions = [
            f"Yêu cầu đơn vị {source_unit} rà soát số dư các tài khoản đầu 62x (621, 622, 623, 627) và thực hiện kết chuyển đầy đủ.",
            "Kiểm tra nhật ký chung xem có bút toán nào hạch toán sai tài khoản đối ứng sau khi khóa sổ."
        ]
    elif "phải thu" in ctrl_lower or "ar" in ctrl_lower:
        hypotheses = [
            "Thiếu tài khoản chi tiết công nợ phải thu trong bảng thuyết minh.",
            "Sai lệch phân loại giữa Ngắn hạn và Dài hạn trên Thuyết minh so với BS.",
            "Bút toán loại trừ công nợ nội bộ mới hạch toán ở một phía."
        ]
        actions = [
            f"Yêu cầu đơn vị {source_unit} đối chiếu chi tiết danh sách tài khoản phải thu giữa Bảng cân đối và Thuyết minh AR.",
            "Kiểm tra việc phân loại ngắn hạn/dài hạn của các khoản phải thu."
        ]
    elif "phải trả" in ctrl_lower or "ap" in ctrl_lower or "người bán" in ctrl_lower:
        hypotheses = [
            "Thiếu tài khoản chi tiết công nợ phải trả trong bảng thuyết minh.",
            "Sai lệch phân loại ngắn hạn/dài hạn giữa BS và Thuyết minh AP.",
            "Giao dịch nội bộ chưa được đối chiếu và loại trừ đồng bộ."
        ]
        actions = [
            f"Yêu cầu đơn vị {source_unit} đối chiếu chi tiết danh sách tài khoản phải trả giữa Bảng cân đối và Thuyết minh AP.",
            "Rà soát các khoản phải trả ngắn hạn khác để đảm bảo khớp số liệu thuyết minh."
        ]
    elif "vay" in ctrl_lower or "nợ thuê" in ctrl_lower:
        hypotheses = [
            "Sai lệch trong phân loại nợ vay ngắn hạn và dài hạn giữa BS và Thuyết minh vay nợ.",
            "Thiếu khế ước vay hoặc khoản vay mới chưa được đưa vào thuyết minh chi tiết."
        ]
        actions = [
            f"Yêu cầu đơn vị {source_unit} kiểm tra danh sách các khoản vay ngắn hạn và dài hạn trên Thuyết minh vay nợ và đối chiếu với số dư TK 341 trên BS."
        ]
    else:
        hypotheses = [
            "Sai lệch sơ đồ ánh xạ tài khoản kế toán lên các chỉ tiêu đối chiếu.",
            "Chưa đồng bộ phiên bản dữ liệu giữa các báo cáo."
        ]
        actions = [
            f"Yêu cầu đơn vị {source_unit} kiểm tra và đối chiếu chi tiết hai báo cáo đối chiếu của khoản mục."
        ]
        
    return hypotheses, actions

def load_entity_map(path):
    if not path or not os.path.exists(path):
        return {}
    if path.endswith(".json"):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"Error loading entity map from JSON: {e}")
    elif path.endswith((".xlsx", ".xls")):
        try:
            df = pd.read_excel(path)
            if len(df.columns) >= 2:
                return dict(zip(df.iloc[:, 0].astype(str).str.strip(), df.iloc[:, 1].astype(str).str.strip()))
        except Exception as e:
            print(f"Error loading entity map from Excel: {e}")
    return {}

def find_issue_clusters(discrepant_rows, tolerance=0):
    clusters = []
    cluster_counter = 1
    
    # Group rows by control
    controls = set(r['control_name'] for r in discrepant_rows)
    for ctrl in sorted(controls):
        ctrl_rows = [r for r in discrepant_rows if r['control_name'] == ctrl]
        
        # Step 1: Group by base_name
        base_groups = {}
        for r in ctrl_rows:
            bn = r['base_name']
            if bn not in base_groups:
                base_groups[bn] = []
            base_groups[bn].append(r)
            
        # Group by similar difference within each base_name
        sub_clusters = []
        for bn, rows in base_groups.items():
            sorted_rows = sorted(rows, key=lambda x: x['diff'])
            current_group = []
            for r in sorted_rows:
                if not current_group:
                    current_group.append(r)
                else:
                    ref = current_group[0]
                    same_sign = (ref['diff'] >= 0 and r['diff'] >= 0) or (ref['diff'] < 0 and r['diff'] < 0)
                    close_val = abs(ref['diff'] - r['diff']) <= tolerance
                    if same_sign and close_val:
                        current_group.append(r)
                    else:
                        sub_clusters.append(current_group)
                        current_group = [r]
            if current_group:
                sub_clusters.append(current_group)
                
        # Build initial base clusters
        base_clusters = []
        for grp in sub_clusters:
            def get_priority(row):
                name = row['company_norm']
                if name.startswith("ADJ@"):
                    return 5
                if name.endswith(".HO"):
                    return 2
                if name.endswith(".HO.CS"):
                    return 3
                if name.endswith(".CS"):
                    return 4
                return 1 # base entity
                
            sorted_grp = sorted(grp, key=get_priority)
            src_row = sorted_grp[0]
            rep_diff = src_row['diff']
            
            base_clusters.append({
                'base_name': src_row['base_name'],
                'source_unit_candidate': src_row['company_norm'],
                'diff': rep_diff,
                'rows': grp,
                'merged': False,
                'affected_rollup_units': [r['company_norm'] for r in grp if r['company_norm'] != src_row['company_norm']]
            })
            
        # Step 2: Propagation linking (Across different base names with same difference)
        for i in range(len(base_clusters)):
            if base_clusters[i]['merged']:
                continue
            ci = base_clusters[i]
            
            is_ci_rollup = ci['source_unit_candidate'].endswith(".CS") or ci['source_unit_candidate'].endswith(".HO.CS") or "VIMC" in ci['source_unit_candidate']
            if not is_ci_rollup:
                continue
                
            for j in range(len(base_clusters)):
                if i == j or base_clusters[j]['merged']:
                    continue
                cj = base_clusters[j]
                
                same_sign = (ci['diff'] >= 0 and cj['diff'] >= 0) or (ci['diff'] < 0 and cj['diff'] < 0)
                close_val = abs(ci['diff'] - cj['diff']) <= tolerance
                
                is_cj_rollup = cj['source_unit_candidate'].endswith(".CS") or cj['source_unit_candidate'].endswith(".HO.CS")
                is_cj_lower = (not is_cj_rollup) or (is_cj_rollup and "VIMC" in ci['source_unit_candidate'] and "VIMC" not in cj['source_unit_candidate'])
                
                if same_sign and close_val and is_cj_lower:
                    cj['rows'].extend(ci['rows'])
                    cj['affected_rollup_units'].append(ci['source_unit_candidate'])
                    cj['affected_rollup_units'].extend(ci['affected_rollup_units'])
                    cj['affected_rollup_units'] = list(set(cj['affected_rollup_units']))
                    if cj['source_unit_candidate'] in cj['affected_rollup_units']:
                        cj['affected_rollup_units'].remove(cj['source_unit_candidate'])
                    ci['merged'] = True
                    break
                    
        # Step 3: Constituent sums check
        unmerged_rollups = [c for c in base_clusters if not c['merged'] and (c['source_unit_candidate'].endswith(".CS") or "VIMC" in c['source_unit_candidate'])]
        for r_cluster in unmerged_rollups:
            r_diff = r_cluster['diff']
            candidates = [c for c in base_clusters if not c['merged'] and c != r_cluster]
            
            found_subset = None
            n_cands = len(candidates)
            import itertools
            for r in range(2, min(n_cands + 1, 5)):
                for comb in itertools.combinations(candidates, r):
                    s_diff = sum(c['diff'] for c in comb)
                    if abs(s_diff - r_diff) <= tolerance:
                        all_same_sign = all((c['diff'] >= 0) == (r_diff >= 0) for c in comb)
                        if all_same_sign:
                            found_subset = comb
                            break
                if found_subset:
                    break
                    
            if found_subset:
                comp_rows = []
                comp_rows.extend(r_cluster['rows'])
                affected = [r_cluster['source_unit_candidate']] + r_cluster['affected_rollup_units']
                
                components = []
                for c in found_subset:
                    comp_rows.extend(c['rows'])
                    affected.extend(c['affected_rollup_units'])
                    components.append({
                        'unit': c['source_unit_candidate'],
                        'difference': c['diff'],
                        'share_percentage': round(abs(c['diff'] / r_diff) * 100, 2) if r_diff != 0 else 0
                    })
                    c['merged'] = True
                    
                r_cluster['merged'] = True
                
                # Deduplicate affected
                affected = list(set(affected))
                for c in found_subset:
                    if c['source_unit_candidate'] in affected:
                        affected.remove(c['source_unit_candidate'])
                
                src_candidate = " + ".join(c['source_unit_candidate'] for c in found_subset)
                
                base_clusters.append({
                    'base_name': src_candidate,
                    'source_unit_candidate': src_candidate,
                    'diff': r_diff,
                    'rows': comp_rows,
                    'merged': False,
                    'affected_rollup_units': affected,
                    'component_units': components,
                    'is_compound': True
                })
                
        final_ctrl_clusters = [c for c in base_clusters if not c['merged']]
        
        # Build cluster representations
        for c in final_ctrl_clusters:
            # Create a nice sequential issue_id per control
            clean_ctrl_num = ctrl.split('.')[0].strip() if '.' in ctrl else str(cluster_counter)
            try:
                # Format code as ISSUE-0XX
                issue_id = f"ISSUE-{int(clean_ctrl_num):03d}"
            except ValueError:
                issue_id = f"ISSUE-{cluster_counter:03d}"
                
            cluster_counter += 1
            
            # Extract Value A and Value B for the source unit
            val_a_vals = [r['val_a'] for r in c['rows'] if r['company_norm'] in c['source_unit_candidate'].split(" + ") and r['val_a'] is not None]
            val_b_vals = [r['val_b'] for r in c['rows'] if r['company_norm'] in c['source_unit_candidate'].split(" + ") and r['val_b'] is not None]
            
            val_a_rep = val_a_vals[0] if val_a_vals else None
            val_b_rep = val_b_vals[0] if val_b_vals else None
            
            # Confidence rating
            confidence = "HIGH"
            diffs = [abs(r['diff']) for r in c['rows']]
            if len(set(diffs)) > 1:
                max_diff_gap = max(diffs) - min(diffs)
                if max_diff_gap > 0:
                    confidence = "MEDIUM"
            
            if c['source_unit_candidate'].endswith(".CS") and not c.get('is_compound', False):
                confidence = "LOW"
                
            if all(r['company_norm'].startswith("ADJ@") for r in c['rows']):
                confidence = "LOW"
                
            # Priority
            priority = "P3"
            if "bs equation" in ctrl.lower() or "cân đối" in ctrl.lower():
                priority = "P1"
            elif any(abs(r['diff']) > 1e9 for r in c['rows']): # > 1 Billion
                priority = "P1"
            elif any(abs(r['diff']) > 5e7 for r in c['rows']): # > 50 Million
                priority = "P2"
            else:
                priority = "P3"
                
            hypotheses, actions = get_rules_for_control(ctrl, c['source_unit_candidate'], c['diff'])
            
            analysis_text = f"Phát hiện chênh lệch {format_currency_vn(c['diff'])} tại đơn vị {c['source_unit_candidate']}."
            if c.get('is_compound', False):
                analysis_text += " Chênh lệch này tại cấp tổng hợp được cấu thành từ các đơn vị thành viên: "
                parts = []
                for comp in c['component_units']:
                    parts.append(f"{comp['unit']} ({format_currency_vn(comp['difference'])} - chiếm {comp['share_percentage']}%)")
                analysis_text += ", ".join(parts) + "."
            else:
                if c['affected_rollup_units']:
                    analysis_text += f" Chênh lệch đã lan truyền lên các cấp tổng hợp: {', '.join(c['affected_rollup_units'])}."
                    
            evidence = []
            for r in c['rows']:
                evidence.append(f"Dòng {r['raw_row_idx'] + 1}: {r['company_raw']} | A: {format_currency_vn(r['val_a'])} | B: {format_currency_vn(r['val_b'])} | Lệch: {format_currency_vn(r['diff'])}")
                
            clusters.append({
                'issue_id': issue_id,
                'control_name': ctrl,
                'value_a_name': c['rows'][0].get('val_a_name', 'Giá trị A'),
                'value_b_name': c['rows'][0].get('val_b_name', 'Giá trị B'),
                'value_a': val_a_rep,
                'value_b': val_b_rep,
                'difference': c['diff'],
                'absolute_difference': abs(c['diff']),
                'relative_difference': calculate_relative_diff(val_a_rep, val_b_rep, c['diff']),
                'source_unit_candidate': c['source_unit_candidate'],
                'affected_rollup_units': c['affected_rollup_units'],
                'component_units': c.get('component_units', []),
                'raw_rows': [r['idx_in_list'] for r in c['rows']],
                'priority': priority,
                'confidence': confidence,
                'analysis': analysis_text,
                'cause_hypotheses': hypotheses,
                'recommended_actions': actions,
                'evidence': evidence
            })
            
    return clusters

def write_excel_report(output_path, summary, controls, clusters, raw_discrepancies, warnings):
    wb = openpyxl.Workbook()
    
    # 1. Dashboard sheet
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = True
    
    # Color styles
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    white_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Segoe UI", size=16, bold=True, color="1B365D")
    section_font = Font(name="Segoe UI", size=12, bold=True, color="1B365D")
    body_font = Font(name="Segoe UI", size=10)
    body_bold = Font(name="Segoe UI", size=10, bold=True)
    kpi_val_font = Font(name="Segoe UI", size=18, bold=True, color="1B365D")
    kpi_lbl_font = Font(name="Segoe UI", size=9, color="555555")
    ZEBRA_FILL = "F8FAFC"
    
    thin_border = Border(
        left=Side(style='thin', color='E2E8F0'),
        right=Side(style='thin', color='E2E8F0'),
        top=Side(style='thin', color='E2E8F0'),
        bottom=Side(style='thin', color='E2E8F0')
    )
    
    gray_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    light_blue_fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    
    p1_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    p2_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    p3_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    
    # Title Block
    ws_dash.cell(row=2, column=2, value="BÁO CÁO PHÂN TÍCH KIỂM TRA CHÉO BÁO CÁO TÀI CHÍNH").font = title_font
    ws_dash.cell(row=3, column=2, value=f"Thời điểm phân tích: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}").font = Font(name="Segoe UI", size=10, italic=True)
    
    # KPI Cards
    kpis = [
        ("Tổng số kiểm tra", summary["total_controls"]),
        ("Số kiểm tra lỗi", summary["controls_with_discrepancies"]),
        ("Số dòng lệch gốc", summary["raw_discrepancy_rows"]),
        ("Số cụm vấn đề", summary["distinct_issue_clusters"]),
        ("Số lỗi P1", summary["priority_1"]),
        ("Số lỗi P2", summary["priority_2"]),
        ("Số lỗi P3", summary["priority_3"])
    ]
    
    # Write KPIs
    for idx, (lbl, val) in enumerate(kpis):
        col = 2 + idx
        # Label row
        lbl_cell = ws_dash.cell(row=5, column=col, value=lbl)
        lbl_cell.font = kpi_lbl_font
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        lbl_cell.fill = gray_fill
        lbl_cell.border = thin_border
        
        # Value row
        val_cell = ws_dash.cell(row=6, column=col, value=val)
        val_cell.font = kpi_val_font
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.fill = light_blue_fill
        val_cell.border = thin_border
        
    ws_dash.row_dimensions[5].height = 20
    ws_dash.row_dimensions[6].height = 30
    
    # Top issues by discrepancy value
    ws_dash.cell(row=9, column=2, value="TOP 5 CỦ BÁO CÁO CÓ CHÊNH LỆCH LỚN NHẤT").font = section_font
    headers_top = ["Mã Lỗi", "Phép kiểm tra", "Đơn vị nguồn", "Giá trị chênh lệch", "Ưu tiên"]
    for c_idx, h in enumerate(headers_top, 2):
        cell = ws_dash.cell(row=10, column=c_idx, value=h)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
        
    sorted_clusters = sorted(clusters, key=lambda x: x['absolute_difference'], reverse=True)
    for idx, c in enumerate(sorted_clusters[:5]):
        r_idx = 11 + idx
        ws_dash.cell(row=r_idx, column=2, value=c['issue_id']).font = body_bold
        ws_dash.cell(row=r_idx, column=3, value=c['control_name']).font = body_font
        ws_dash.cell(row=r_idx, column=4, value=c['source_unit_candidate']).font = body_font
        
        val_cell = ws_dash.cell(row=r_idx, column=5, value=c['difference'])
        val_cell.font = body_bold
        val_cell.number_format = '#,##0'
        
        p_cell = ws_dash.cell(row=r_idx, column=6, value=c['priority'])
        p_cell.font = body_bold
        p_cell.alignment = Alignment(horizontal="center")
        if c['priority'] == "P1": p_cell.fill = p1_fill
        elif c['priority'] == "P2": p_cell.fill = p2_fill
        else: p_cell.fill = p3_fill
        
        for col in range(2, 7):
            ws_dash.cell(row=r_idx, column=col).border = thin_border
            
    # Auto-adjust column widths for Dashboard
    for col in range(2, 9):
        col_letter = get_column_letter(col)
        ws_dash.column_dimensions[col_letter].width = 22
    ws_dash.column_dimensions['C'].width = 30 # Control name needs more space
    
    # 2. Control Summary
    ws_ctrl = wb.create_sheet("Control Summary")
    ws_ctrl.views.sheetView[0].showGridLines = True
    headers_ctrl = ["STT", "Phép kiểm tra", "Số dòng chênh lệch", "Số cụm vấn đề", "Chênh lệch lớn nhất", "Đơn vị nguồn dự kiến", "Mức ưu tiên"]
    for col_idx, h in enumerate(headers_ctrl, 1):
        cell = ws_ctrl.cell(row=1, column=col_idx, value=h)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
    
    for idx, c in enumerate(controls, 1):
        r_idx = 1 + idx
        ws_ctrl.cell(row=r_idx, column=1, value=idx).alignment = Alignment(horizontal="center")
        ws_ctrl.cell(row=r_idx, column=2, value=c['control_name']).font = body_font
        ws_ctrl.cell(row=r_idx, column=3, value=c['discrepant_rows_count']).alignment = Alignment(horizontal="center")
        ws_ctrl.cell(row=r_idx, column=4, value=c['has_discrepancies']).alignment = Alignment(horizontal="center")
        
        # Max diff
        diff_cell = ws_ctrl.cell(row=r_idx, column=5, value=c['max_difference'])
        diff_cell.number_format = '#,##0'
        diff_cell.font = body_bold
        
        # Source unit
        # Find primary source candidate from clusters
        ctrl_clusters = [cl for cl in clusters if cl['control_name'] == c['control_name']]
        src_units = ", ".join(cl['source_unit_candidate'] for cl in ctrl_clusters) if ctrl_clusters else "-"
        ws_ctrl.cell(row=r_idx, column=6, value=src_units).font = body_font
        
        # Priority
        pri = "P3"
        if ctrl_clusters:
            if any(cl['priority'] == "P1" for cl in ctrl_clusters): pri = "P1"
            elif any(cl['priority'] == "P2" for cl in ctrl_clusters): pri = "P2"
        ws_ctrl.cell(row=r_idx, column=7, value=pri).alignment = Alignment(horizontal="center")
        
        # Zebra coloring
        fill = ZEBRA_FILL if idx % 2 == 0 else "FFFFFF"
        for col in range(1, 8):
            cell = ws_ctrl.cell(row=r_idx, column=col)
            cell.border = thin_border
            if col != 7 and idx % 2 == 0:
                cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
            if col == 7:
                if pri == "P1": cell.fill = p1_fill
                elif pri == "P2": cell.fill = p2_fill
                else: cell.fill = p3_fill
                cell.font = body_bold
                
    ws_ctrl.row_dimensions[1].height = 24
    
    # 3. Issue Clusters
    ws_clust = wb.create_sheet("Issue Clusters")
    ws_clust.views.sheetView[0].showGridLines = True
    headers_clust = ["Mã Cụm Lỗi", "Phép kiểm tra", "Đơn vị nguồn", "Giá trị A", "Giá trị B", "Chênh lệch", "Cấp tổng hợp bị ảnh hưởng", "Mức ưu tiên", "Độ tin cậy", "Phân tích & Giả thuyết"]
    for col_idx, h in enumerate(headers_clust, 1):
        cell = ws_clust.cell(row=1, column=col_idx, value=h)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
        
    for idx, c in enumerate(clusters, 1):
        r_idx = 1 + idx
        ws_clust.cell(row=r_idx, column=1, value=c['issue_id']).font = body_bold
        ws_clust.cell(row=r_idx, column=2, value=c['control_name']).font = body_font
        ws_clust.cell(row=r_idx, column=3, value=c['source_unit_candidate']).font = body_bold
        
        val_a_cell = ws_clust.cell(row=r_idx, column=4, value=c['value_a'])
        val_a_cell.number_format = '#,##0'
        
        val_b_cell = ws_clust.cell(row=r_idx, column=5, value=c['value_b'])
        val_b_cell.number_format = '#,##0'
        
        diff_cell = ws_clust.cell(row=r_idx, column=6, value=c['difference'])
        diff_cell.number_format = '#,##0'
        diff_cell.font = body_bold
        
        ws_clust.cell(row=r_idx, column=7, value=", ".join(c['affected_rollup_units']) if c['affected_rollup_units'] else "-").font = body_font
        
        pri_cell = ws_clust.cell(row=r_idx, column=8, value=c['priority'])
        pri_cell.alignment = Alignment(horizontal="center")
        pri_cell.font = body_bold
        if c['priority'] == "P1": pri_cell.fill = p1_fill
        elif c['priority'] == "P2": pri_cell.fill = p2_fill
        else: pri_cell.fill = p3_fill
        
        conf_cell = ws_clust.cell(row=r_idx, column=9, value=c['confidence'])
        conf_cell.alignment = Alignment(horizontal="center")
        conf_cell.font = body_bold
        
        ws_clust.cell(row=r_idx, column=10, value=c['analysis'] + " Giả thuyết: " + "; ".join(c['cause_hypotheses'])).font = body_font
        
        for col in range(1, 11):
            cell = ws_clust.cell(row=r_idx, column=col)
            cell.border = thin_border
            if col != 8 and idx % 2 == 0:
                cell.fill = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
                
    ws_clust.row_dimensions[1].height = 24
    
    # 4. Unit Actions
    ws_act = wb.create_sheet("Unit Actions")
    ws_act.views.sheetView[0].showGridLines = True
    headers_act = ["Đơn vị", "Khoản mục", "Số chênh lệch", "Ưu tiên", "Hành động đề xuất", "Mã Cụm Lỗi"]
    for col_idx, h in enumerate(headers_act, 1):
        cell = ws_act.cell(row=1, column=col_idx, value=h)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
        
    act_row_idx = 2
    # Flatten clusters to unit action rows
    # We group by unit
    unit_actions = {}
    for c in clusters:
        # Action is for source unit candidate(s)
        # If compound, list units separately
        srcs = c['source_unit_candidate'].split(" + ")
        for src in srcs:
            if src not in unit_actions:
                unit_actions[src] = []
            unit_actions[src].append(c)
            
    for unit in sorted(unit_actions.keys()):
        for c in unit_actions[unit]:
            ws_act.cell(row=act_row_idx, column=1, value=unit).font = body_bold
            ws_act.cell(row=act_row_idx, column=2, value=c['control_name']).font = body_font
            
            diff_cell = ws_act.cell(row=act_row_idx, column=3, value=c['difference'])
            diff_cell.number_format = '#,##0'
            diff_cell.font = body_bold
            
            pri_cell = ws_act.cell(row=act_row_idx, column=4, value=c['priority'])
            pri_cell.alignment = Alignment(horizontal="center")
            pri_cell.font = body_bold
            if c['priority'] == "P1": pri_cell.fill = p1_fill
            elif c['priority'] == "P2": pri_cell.fill = p2_fill
            else: pri_cell.fill = p3_fill
            
            ws_act.cell(row=act_row_idx, column=5, value="; ".join(c['recommended_actions'])).font = body_font
            ws_act.cell(row=act_row_idx, column=6, value=c['issue_id']).font = body_font
            
            for col in range(1, 7):
                cell = ws_act.cell(row=act_row_idx, column=col)
                cell.border = thin_border
                if col != 4 and act_row_idx % 2 == 0:
                    cell.fill = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
            act_row_idx += 1
            
    ws_act.row_dimensions[1].height = 24
    
    # 5. Raw Discrepancies
    ws_raw = wb.create_sheet("Raw Discrepancies")
    ws_raw.views.sheetView[0].showGridLines = True
    headers_raw = ["Sheet", "Phép kiểm tra", "Đơn vị/Công ty", "Giá trị A (raw)", "Giá trị B (raw)", "Chênh lệch (raw)", "Chênh lệch (tính lại)", "Trạng thái"]
    for col_idx, h in enumerate(headers_raw, 1):
        cell = ws_raw.cell(row=1, column=col_idx, value=h)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
        
    for idx, r in enumerate(raw_discrepancies, 1):
        r_idx = 1 + idx
        ws_raw.cell(row=r_idx, column=1, value=r['sheet']).font = body_font
        ws_raw.cell(row=r_idx, column=2, value=r['control_name']).font = body_font
        ws_raw.cell(row=r_idx, column=3, value=r['company_raw']).font = body_bold
        
        # Raw value strings or floats
        ws_raw.cell(row=r_idx, column=4, value=r['val_a_raw']).font = body_font
        ws_raw.cell(row=r_idx, column=5, value=r['val_b_raw']).font = body_font
        ws_raw.cell(row=r_idx, column=6, value=r['diff_raw']).font = body_font
        
        # Calculated difference
        calc_cell = ws_raw.cell(row=r_idx, column=7, value=r['diff'])
        calc_cell.number_format = '#,##0'
        calc_cell.font = body_bold
        
        # Status
        status = "LỆCH"
        if r.get('is_recalc_mismatch', False):
            status = "SAI CÔNG THỨC"
        status_cell = ws_raw.cell(row=r_idx, column=8, value=status)
        status_cell.alignment = Alignment(horizontal="center")
        status_cell.font = body_bold
        if status == "SAI CÔNG THỨC":
            status_cell.fill = p1_fill
        else:
            status_cell.fill = p2_fill
            
        for col in range(1, 9):
            cell = ws_raw.cell(row=r_idx, column=col)
            cell.border = thin_border
            if col != 8 and idx % 2 == 0:
                cell.fill = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
                
    ws_raw.row_dimensions[1].height = 24
    
    # 6. Data Quality
    ws_qual = wb.create_sheet("Data Quality")
    ws_qual.views.sheetView[0].showGridLines = True
    headers_qual = ["Loại Cảnh Báo", "Phép kiểm tra", "Chi tiết"]
    for col_idx, h in enumerate(headers_qual, 1):
        cell = ws_qual.cell(row=1, column=col_idx, value=h)
        cell.font = white_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
        
    for idx, w in enumerate(warnings, 1):
        r_idx = 1 + idx
        ws_qual.cell(row=r_idx, column=1, value=w.get('warning_type', 'WARNING')).font = body_bold
        ws_qual.cell(row=r_idx, column=2, value=w.get('control_name', '-')).font = body_font
        ws_qual.cell(row=r_idx, column=3, value=w.get('details', '')).font = body_font
        
        for col in range(1, 4):
            cell = ws_qual.cell(row=r_idx, column=col)
            cell.border = thin_border
            if idx % 2 == 0:
                cell.fill = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
                
    ws_qual.row_dimensions[1].height = 24
    
    # Auto-adjust column widths for all sheets (excluding Dashboard which was handled manually)
    for sheet in wb.worksheets:
        if sheet.title == "Dashboard":
            continue
        for col in sheet.columns:
            max_len = 0
            for cell in col:
                val_str = str(cell.value or '')
                if cell.number_format == '#,##0' and isinstance(cell.value, (int, float)):
                    # Approximate length with separators
                    val_str = f"{int(cell.value):,}"
                max_len = max(max_len, len(val_str))
            col_letter = get_column_letter(col[0].column)
            sheet.column_dimensions[col_letter].width = max(max_len + 3, 10)
            
    wb.save(output_path)
    wb.close()

def main():
    parser = argparse.ArgumentParser(description="Phân tích file Excel kiểm tra chéo báo cáo tài chính.")
    parser.add_argument("--input", required=True, help="Đường dẫn file Excel kiểm tra chéo đầu vào.")
    parser.add_argument("--output-dir", default="output/cross-check-report", help="Thư mục xuất báo cáo.")
    parser.add_argument("--tolerance", type=float, default=0.0, help="Ngưỡng sai số kỹ thuật để bỏ qua chênh lệch.")
    parser.add_argument("--materiality", type=float, default=None, help="Ngưỡng trọng yếu để lọc chênh lệch (nếu có).")
    parser.add_argument("--entity-map", default=None, help="Đường dẫn file mapping đơn vị.")
    parser.add_argument("--period", default=None, help="Kỳ báo cáo.")
    parser.add_argument("--top", type=int, default=20, help="Số lượng lỗi ưu tiên trình bày ở mục Tóm tắt.")
    
    args = parser.parse_args()
    
    if not os.path.exists(args.input):
        print(f"Lỗi: File đầu vào không tồn tại: {args.input}")
        sys.exit(1)
        
    os.makedirs(args.output_dir, exist_ok=True)
    
    # Load workbook
    try:
        wb = openpyxl.load_workbook(args.input, data_only=True)
    except Exception as e:
        print(f"Lỗi không thể đọc file Excel: {e}")
        sys.exit(1)
        
    print(f"Đã mở file Excel thành công: {args.input}")
    print(f"Danh sách sheet: {wb.sheetnames}")
    
    # Load entity map if provided
    # entity_map = load_entity_map(args.entity_map)
    
    raw_discrepancies = []
    warnings = []
    
    all_controls = [] # Summary of controls
    control_counter = 1
    
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        rows = list(sheet.iter_rows(values_only=True))
        
        current_category = None
        current_control = None
        current_header = None
        header_info = None
        control_data = []
        
        def save_current_control(cat, ctrl, h_info, data_list):
            nonlocal control_counter
            if not ctrl:
                return
            
            # Process data list
            discrepant_count = 0
            max_diff = 0.0
            
            for row in data_list:
                val_a_raw = row['val_a_raw']
                val_b_raw = row['val_b_raw']
                diff_raw = row['diff_raw']
                
                val_a, status_a = parse_number(val_a_raw)
                val_b, status_b = parse_number(val_b_raw)
                diff_in_file, status_diff = parse_number(diff_raw)
                
                # Check formatting issues
                if status_a == "invalid_format":
                    warnings.append({
                        'warning_type': 'INVALID_FORMAT',
                        'control_name': ctrl,
                        'details': f"Đơn vị {row['company_norm']} có định dạng cột A ({val_a_raw}) không hợp lệ."
                    })
                if status_b == "invalid_format":
                    warnings.append({
                        'warning_type': 'INVALID_FORMAT',
                        'control_name': ctrl,
                        'details': f"Đơn vị {row['company_norm']} có định dạng cột B ({val_b_raw}) không hợp lệ."
                    })
                    
                # Calculations
                num_a = val_a if val_a is not None else 0.0
                num_b = val_b if val_b is not None else 0.0
                calculated_diff = num_a - num_b
                
                # If diff_in_file is available, check for mismatch
                is_recalc_mismatch = False
                if diff_in_file is not None:
                    # Compare
                    if abs(calculated_diff - diff_in_file) > 1.0: # Allow small rounding of 1 unit
                        is_recalc_mismatch = True
                        warnings.append({
                            'warning_type': 'DIFFERENCE_RECALCULATION_MISMATCH',
                            'control_name': ctrl,
                            'details': f"Đơn vị {row['company_norm']} lệch công thức tính: file ghi {diff_in_file}, tự tính {calculated_diff}."
                        })
                
                # Check if discrepancy is greater than tolerance
                is_discrepant = False
                if abs(calculated_diff) > args.tolerance:
                    # If materiality is set, check it too
                    if args.materiality is None or abs(calculated_diff) > args.materiality:
                        is_discrepant = True
                        discrepant_count += 1
                        max_diff = max(max_diff, abs(calculated_diff))
                        
                if is_discrepant:
                    # Store discrepancy
                    raw_discrepancies.append({
                        'idx_in_list': len(raw_discrepancies),
                        'sheet': sheet_name,
                        'category': cat or "Chưa phân loại",
                        'control_name': ctrl,
                        'company_raw': row['company_raw'],
                        'company_norm': row['company_norm'],
                        'base_name': row['base_name'],
                        'val_a': val_a,
                        'val_b': val_b,
                        'val_a_raw': val_a_raw,
                        'val_b_raw': val_b_raw,
                        'diff_raw': diff_raw,
                        'diff': calculated_diff,
                        'abs_diff': abs(calculated_diff),
                        'val_a_name': row['val_a_name'],
                        'val_b_name': row['val_b_name'],
                        'raw_row_idx': row['raw_row_idx'],
                        'is_recalc_mismatch': is_recalc_mismatch
                    })
                    
            all_controls.append({
                'control_id': f"control_{control_counter}",
                'control_name': ctrl,
                'category': cat or "Chưa phân loại",
                'has_discrepancies': discrepant_count > 0,
                'raw_rows_count': len(data_list),
                'discrepant_rows_count': discrepant_count,
                'max_difference': max_diff
            })
            control_counter += 1
            
        for row_idx, row in enumerate(rows):
            is_empty = all(val is None or str(val).strip() == "" for val in row)
            if is_empty:
                current_header = None
                header_info = None
                continue
                
            # Đếm các cột có giá trị trong hàng
            non_empty_indices = [i for i, val in enumerate(row) if val is not None and str(val).strip() != ""]
            
            if len(non_empty_indices) == 1:
                val_idx = non_empty_indices[0]
                single_val = row[val_idx]
                col0_str = str(single_val).replace("\xa0", " ").strip()
                # Check for category header
                is_category = bool(re.match(r'^(I|II|III|IV|V|VI|VII|VIII|IX|X)\.\s+Nhóm', col0_str, re.IGNORECASE))
                
                if is_category:
                    if current_control:
                        save_current_control(current_category, current_control, header_info, control_data)
                        control_data = []
                    current_category = col0_str
                    current_control = None
                    current_header = None
                    header_info = None
                else:
                    # New control title
                    if current_control:
                        save_current_control(current_category, current_control, header_info, control_data)
                        control_data = []
                    current_control = col0_str
                    current_header = None
                    header_info = None
                continue
                
            # Check for header row
            header_detect = detect_table_header(row)
            if header_detect['is_header']:
                if not current_control and current_category:
                    current_control = current_category
                current_header = header_detect['headers']
                header_info = header_detect
                continue
                
            # Parse as data row
            if current_control and current_header and header_info:
                comp_val = row[header_info['company_idx']]
                if comp_val is None or str(comp_val).strip() == "":
                    continue
                comp_str = str(comp_val).replace("\xa0", " ").strip()
                if comp_str.lower() in ("công ty", "đơn vị"):
                    continue
                
                comp_norm = normalize_company_name(comp_val)
                if comp_norm.upper().endswith(".CS") and not comp_norm.upper().startswith("ADJ@"):
                    continue
                    
                val_a_idx = header_info['val_indices'][0] if len(header_info['val_indices']) > 0 else -1
                val_b_idx = header_info['val_indices'][1] if len(header_info['val_indices']) > 1 else -1
                diff_idx = header_info['diff_idx']
                
                val_a_raw = row[val_a_idx] if val_a_idx != -1 else None
                val_b_raw = row[val_b_idx] if val_b_idx != -1 else None
                diff_raw = row[diff_idx] if diff_idx != -1 else None
                
                val_a_name = header_info['headers'][val_a_idx] if val_a_idx != -1 else "Giá trị A"
                val_b_name = header_info['headers'][val_b_idx] if val_b_idx != -1 else "Giá trị B"
                
                control_data.append({
                    'raw_row_idx': row_idx,
                    'company_raw': str(comp_val),
                    'company_norm': normalize_company_name(comp_val),
                    'base_name': get_base_company_name(comp_val),
                    'val_a_raw': val_a_raw,
                    'val_b_raw': val_b_raw,
                    'diff_raw': diff_raw,
                    'val_a_name': val_a_name,
                    'val_b_name': val_b_name,
                })
                
        # Save last control in sheet
        if current_control:
            save_current_control(current_category, current_control, header_info, control_data)
            
    print(f"Đã quét xong: tìm thấy {len(all_controls)} phép kiểm tra.")
    print(f"Tổng số dòng chênh lệch gốc: {len(raw_discrepancies)}")
    
    # Perform issue clustering
    issue_clusters = find_issue_clusters(raw_discrepancies, args.tolerance)
    print(f"Tổng số cụm vấn đề sau khi loại trùng: {len(issue_clusters)}")
    
    # Count priorities
    p1_count = sum(1 for c in issue_clusters if c['priority'] == "P1")
    p2_count = sum(1 for c in issue_clusters if c['priority'] == "P2")
    p3_count = sum(1 for c in issue_clusters if c['priority'] == "P3")
    
    # Determine priority units (source unit candidates)
    # We count how many clusters are attributed to each unit
    unit_counts = {}
    for c in issue_clusters:
        srcs = c['source_unit_candidate'].split(" + ")
        for src in srcs:
            unit_counts[src] = unit_counts.get(src, 0) + 1
    priority_units = sorted(unit_counts.keys(), key=lambda x: unit_counts[x], reverse=True)
    
    # Calculate control with discrepancies count
    ctrls_with_disc_count = sum(1 for c in all_controls if c['has_discrepancies'])
    
    summary = {
        "total_controls": len(all_controls),
        "controls_with_discrepancies": ctrls_with_disc_count,
        "raw_discrepancy_rows": len(raw_discrepancies),
        "distinct_issue_clusters": len(issue_clusters),
        "priority_1": p1_count,
        "priority_2": p2_count,
        "priority_3": p3_count,
        "priority_units": priority_units
    }
    
    # Build unit actions list for JSON output
    unit_actions_json = []
    # Group clusters by unit
    unit_to_issues = {}
    for c in issue_clusters:
        srcs = c['source_unit_candidate'].split(" + ")
        for src in srcs:
            if src not in unit_to_issues:
                unit_to_issues[src] = []
            unit_to_issues[src].append(c)
            
    for unit in sorted(unit_to_issues.keys()):
        actions_list = []
        for c in unit_to_issues[unit]:
            actions_list.append({
                "issue_id": c['issue_id'],
                "control_name": c['control_name'],
                "difference": c['difference'],
                "priority": c['priority'],
                "recommended_action": "; ".join(c['recommended_actions'])
            })
        unit_actions_json.append({
            "unit": unit,
            "issues_count": len(actions_list),
            "actions": actions_list
        })
        
    # Check for empty checks warning
    for c in all_controls:
        if c['raw_rows_count'] == 0:
            warnings.append({
                'warning_type': 'NO_DATA_FOR_CONTROL',
                'control_name': c['control_name'],
                'details': f"Phép kiểm tra '{c['control_name']}' được phát hiện trong file nhưng không có dữ liệu."
            })
            
    # Check if there are any unclassified discrepancies
    # We mapped all discrepant rows into raw_discrepancies, and they are associated with issue_clusters
    # So raw discrepancy rows count matches the sum of raw rows in clusters? Let's check
    clustered_rows = set()
    for c in issue_clusters:
        clustered_rows.update(c['raw_rows'])
    all_raw_rows = set(range(len(raw_discrepancies)))
    unclassified_row_indices = all_raw_rows - clustered_rows
    if unclassified_row_indices:
        for idx in unclassified_row_indices:
            r = raw_discrepancies[idx]
            warnings.append({
                'warning_type': 'UNCLASSIFIED_DISCREPANCY',
                'control_name': r['control_name'],
                'details': f"Dòng {r['raw_row_idx'] + 1} tại {r['company_raw']} lệch {r['diff']} chưa được gom cụm."
            })
            
    # Generate JSON
    json_output = {
        "metadata": {
            "source_file": os.path.abspath(args.input),
            "reporting_period": args.period,
            "analysis_time": datetime.now().isoformat(),
            "tolerance": args.tolerance,
            "materiality_threshold": args.materiality
        },
        "summary": {
            "total_controls": summary["total_controls"],
            "controls_with_discrepancies": summary["controls_with_discrepancies"],
            "raw_discrepancy_rows": summary["raw_discrepancy_rows"],
            "distinct_issue_clusters": summary["distinct_issue_clusters"],
            "priority_1": summary["priority_1"],
            "priority_2": summary["priority_2"],
            "priority_3": summary["priority_3"]
        },
        "controls": all_controls,
        "issue_clusters": issue_clusters,
        "unit_actions": unit_actions_json,
        "data_quality_warnings": warnings
    }
    
    json_path = os.path.join(args.output_dir, "cross-check-analysis.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(json_output, f, ensure_ascii=False, indent=2)
    print(f"Đã xuất file JSON: {json_path}")
    
    # Generate Excel
    excel_path = os.path.join(args.output_dir, "cross-check-analysis.xlsx")
    write_excel_report(excel_path, summary, all_controls, issue_clusters, raw_discrepancies, warnings)
    print(f"Đã xuất file Excel: {excel_path}")
    
    # Generate Markdown
    md_path = os.path.join(args.output_dir, "cross-check-report.md")
    
    # Limit priorities to args.top for display
    sorted_for_md = sorted(issue_clusters, key=lambda x: (x['priority'], -x['absolute_difference']))
    # Custom priority sort: P1 first, then P2, then P3
    priority_order = {"P1": 0, "P2": 1, "P3": 2}
    sorted_for_md = sorted(issue_clusters, key=lambda x: (priority_order.get(x['priority'], 9), -x['absolute_difference']))
    
    top_clusters = sorted_for_md[:args.top]
    
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("# BÁO CÁO PHÂN TÍCH KIỂM TRA CHÉO BÁO CÁO TÀI CHÍNH\n\n")
        
        f.write("## 1. Thông tin chung\n\n")
        f.write(f"- **File nguồn**: {os.path.basename(args.input)}\n")
        f.write(f"- **Sheet được phân tích**: {', '.join(wb.sheetnames)}\n")
        f.write(f"- **Kỳ báo cáo**: {args.period if args.period else 'N/A'}\n")
        f.write(f"- **Thời điểm phân tích**: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"- **Ngưỡng sai số (Tolerance)**: {format_currency_vn(args.tolerance)}\n")
        f.write(f"- **Ngưỡng trọng yếu**: {format_currency_vn(args.materiality) if args.materiality is not None else 'Không áp dụng (Báo cáo toàn bộ chênh lệch)'}\n\n")
        
        f.write("## 2. Tóm tắt điều hành\n\n")
        f.write(f"- **Tổng số phép kiểm tra**: {summary['total_controls']}\n")
        f.write(f"- **Số phép kiểm tra có chênh lệch**: {summary['controls_with_discrepancies']}\n")
        f.write(f"- **Tổng số dòng chênh lệch gốc**: {summary['raw_discrepancy_rows']}\n")
        f.write(f"- **Tổng số cụm vấn đề sau khi loại trùng**: {summary['distinct_issue_clusters']}\n")
        f.write(f"- **Số vấn đề P1 (Ưu tiên cao nhất)**: {summary['priority_1']}\n")
        f.write(f"- **Số vấn đề P2 (Ưu tiên cao)**: {summary['priority_2']}\n")
        f.write(f"- **Số vấn đề P3 (Theo dõi và xử lý)**: {summary['priority_3']}\n")
        f.write(f"- **Các đơn vị cần ưu tiên xử lý**: {', '.join(summary['priority_units'][:5]) if summary['priority_units'] else '-'}\n\n")
        
        f.write("## 3. Tổng hợp theo phép kiểm tra\n\n")
        f.write("| STT | Phép kiểm tra | Số dòng chênh lệch | Số cụm vấn đề | Chênh lệch lớn nhất | Đơn vị nguồn dự kiến | Mức ưu tiên |\n")
        f.write("|---:|---|---:|---:|---:|---|---|\n")
        for idx, c in enumerate(all_controls, 1):
            ctrl_clusters = [cl for cl in issue_clusters if cl['control_name'] == c['control_name']]
            src_units = ", ".join(cl['source_unit_candidate'] for cl in ctrl_clusters) if ctrl_clusters else "-"
            pri = "P3"
            if ctrl_clusters:
                if any(cl['priority'] == "P1" for cl in ctrl_clusters): pri = "P1"
                elif any(cl['priority'] == "P2" for cl in ctrl_clusters): pri = "P2"
            
            f.write(f"| {idx} | {c['control_name']} | {c['discrepant_rows_count']} | {len(ctrl_clusters)} | {format_currency_vn(c['max_difference']) if c['max_difference'] > 0 else '0'} | {src_units} | {pri} |\n")
        f.write("\n")
        
        f.write("## 4. Các vấn đề ưu tiên\n\n")
        f.write("| Ưu tiên | Phép kiểm tra | Đơn vị nguồn dự kiến | Giá trị A | Giá trị B | Chênh lệch | Cấp tổng hợp bị ảnh hưởng | Độ tin cậy |\n")
        f.write("|---|---|---|---:|---:|---:|---|---|\n")
        for c in top_clusters:
            affected_str = ", ".join(c['affected_rollup_units']) if c['affected_rollup_units'] else "-"
            val_a_str = format_currency_vn(c['value_a'])
            val_b_str = format_currency_vn(c['value_b'])
            f.write(f"| {c['priority']} | {c['control_name']} | {c['source_unit_candidate']} | {val_a_str} | {val_b_str} | {format_currency_vn(c['difference'])} | {affected_str} | {c['confidence']} |\n")
        f.write("\n")
        
        f.write("## 5. Phân tích chi tiết từng cụm vấn đề\n\n")
        for c in top_clusters:
            f.write(f"### {c['issue_id']}\n\n")
            f.write(f"- **Phép kiểm tra**: {c['control_name']}\n")
            f.write(f"- **Đơn vị nguồn có khả năng**: {c['source_unit_candidate']}\n")
            f.write(f"- **Các đơn vị tổng hợp bị ảnh hưởng**: {', '.join(c['affected_rollup_units']) if c['affected_rollup_units'] else '-'}\n")
            f.write(f"- **Giá trị chênh lệch**: {format_currency_vn(c['difference'])}\n")
            f.write(f"- **Phân tích**: {c['analysis']}\n")
            f.write("- **Bằng chứng**:\n")
            for ev in c['evidence']:
                f.write(f"  - {ev}\n")
            f.write("- **Nguyên nhân tiềm năng cần kiểm tra**:\n")
            for hyp in c['cause_hypotheses']:
                f.write(f"  - {hyp}\n")
            f.write("- **Hành động đề xuất**:\n")
            for act in c['recommended_actions']:
                f.write(f"  - {act}\n")
            f.write(f"- **Mức độ tin cậy**: **{c['confidence']}**\n\n")
            f.write("---\n\n")
            
        f.write("## 6. Danh sách hành động theo đơn vị\n\n")
        f.write("| Đơn vị | Số vấn đề | Khoản mục cần kiểm tra | Giá trị chênh lệch | Ưu tiên | Hành động đề xuất |\n")
        f.write("|---|---:|---|---:|---|---|\n")
        
        # Flattened unit action table
        for unit_act in unit_actions_json:
            for idx, act in enumerate(unit_act['actions']):
                unit_cell = unit_act['unit'] if idx == 0 else "" # Merge cell appearance
                f.write(f"| {unit_cell} | {unit_act['issues_count'] if idx == 0 else ''} | {act['control_name']} | {format_currency_vn(act['difference'])} | {act['priority']} | {act['recommended_action']} |\n")
        f.write("\n")
        
        f.write("## 7. Cảnh báo chất lượng dữ liệu\n\n")
        if warnings:
            for w in warnings:
                f.write(f"- **[{w['warning_type']}]** ({w['control_name'] if w['control_name'] else 'Kỹ thuật'}): {w['details']}\n")
        else:
            f.write("- Không phát hiện bất kỳ cảnh báo chất lượng dữ liệu nào.\n")
        f.write("\n")
        
        f.write("## 8. Giới hạn phân tích\n\n")
        f.write("> [!NOTE]\n")
        f.write("> Báo cáo này được lập hoàn toàn dựa trên thuật toán phân tích số liệu tĩnh từ file Excel kiểm tra chéo và các heuristics về cấu trúc đơn vị trong tập đoàn.\n")
        f.write("> - Các kết luận về \"Đơn vị nguồn phát sinh\" mang tính đề xuất hỗ trợ điều phối rà soát, không thay thế cho việc đối chiếu chứng từ trực tiếp.\n")
        f.write("> - Xếp hạng ưu tiên (P1, P2, P3) nhằm mục đích định hướng tập trung nguồn lực xử lý, không phản ánh tính trọng yếu kiểm toán hoặc trọng yếu lập Báo cáo tài chính.\n")
        f.write("> - Giả thuyết nguyên nhân là các tình huống kỹ thuật kế toán phổ biến cần kiểm tra, không phải là kết luận chắc chắn.\n")
        
    print(f"Đã xuất file Markdown: {md_path}")
    print("Hoàn tất chạy script phân tích chênh lệch kiểm tra chéo.")

if __name__ == "__main__":
    main()
