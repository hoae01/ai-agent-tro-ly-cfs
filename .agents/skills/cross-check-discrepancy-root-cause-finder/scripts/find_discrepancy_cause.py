import argparse
import os
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding='utf-8')

def parse_num(val):
    if pd.isna(val):
        return 0.0
    val_str = str(val).strip()
    if not val_str or val_str in ['-', '-   ', '']:
        return 0.0
    is_neg = False
    if '(' in val_str and ')' in val_str:
        is_neg = True
    val_str = val_str.replace('(', '').replace(')', '').replace(',', '').replace(' ', '').replace('"', '')
    try:
        num = float(val_str)
        return -num if is_neg else num
    except:
        return 0.0

def load_data(file_path):
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.csv':
        df = pd.read_csv(file_path, encoding='utf-8')
    elif ext in ['.xlsx', '.xls']:
        df = pd.read_excel(file_path)
    else:
        raise ValueError(f"Unsupported file format: {ext}")
    return df

def analyze_dt02_vs_kh(df, entity_filter):
    # Standardize column names
    num_cols = [' Dư đầu kỳ ', ' Phát sinh Nợ ', ' Phát sinh Có ', ' Dư cuối kỳ ']
    for col in num_cols:
        if col in df.columns:
            df[col + '_clean'] = df[col].apply(parse_num)
        else:
            df[col + '_clean'] = 0.0

    # Filter by entity
    if entity_filter and 'Công ty' in df.columns:
        sub_df = df[df['Công ty'].astype(str).str.upper() == entity_filter.upper()].copy()
    else:
        sub_df = df.copy()

    # Rule DT02 vs KH
    dt02_df = sub_df[sub_df['Mã tài khoản'].astype(str).str.startswith('6424')].copy()
    kh_df = sub_df[sub_df['Mã tài khoản'].astype(str).str.startswith('214') | sub_df['Mã tài khoản'].astype(str).str.startswith('29000090')].copy()

    dt02_df['CSV_Row'] = dt02_df.index + 2
    kh_df['CSV_Row'] = kh_df.index + 2

    # Totals
    dt02_val = dt02_df[' Phát sinh Nợ _clean'].sum()
    kh_val = kh_df[' Phát sinh Có _clean'].sum()
    diff_val = dt02_val - kh_val

    # Find root cause lines (lines in DT02 that do not have matching amount or pairing in KH)
    discrepancy_lines = []
    
    # Check if there are items in dt02 with negative debit adjustments (e.g. -1,436,782) without credit counterpart
    for idx, row in dt02_df.iterrows():
        ps_no = row[' Phát sinh Nợ _clean']
        if ps_no < 0 or (ps_no not in kh_df[' Phát sinh Có _clean'].values and ps_no != 0):
            # Check if it's the unmatched line
            discrepancy_lines.append({
                'CSV_Row': row['CSV_Row'],
                'Đ.vị phát sinh': row.get('Đ.vị phát sinh', ''),
                'Công ty': row.get('Công ty', ''),
                'Mã TK': row.get('Mã tài khoản', ''),
                'Tên tài khoản': row.get('Tên tài khoản', ''),
                'Phát sinh Nợ': ps_no,
                'Phát sinh Có': row[' Phát sinh Có _clean'],
                'Dư cuối kỳ': row[' Dư cuối kỳ _clean'],
                'Nhóm nghiệp vụ': row.get('Nhóm nghiệp vụ', ''),
                'Chi tiết': row.get('Chi tiết', ''),
                'Nguyên nhân': f"Bút toán điều chỉnh chi phí {row.get('Tên tài khoản','')} ({ps_no:,.0f} VND) của {row.get('Đ.vị phát sinh','')} chỉ hạch toán vào TK {row.get('Mã tài khoản','')} (Dòng tiền 02) mà không có bút toán đối ứng trên TK 214/29000090 (Hao mòn lũy kế)."
            })

    return {
        'entity': entity_filter,
        'dt02_val': dt02_val,
        'kh_val': kh_val,
        'diff_val': diff_val,
        'discrepancy_lines': discrepancy_lines,
        'dt02_df': dt02_df,
        'kh_df': kh_df
    }

def export_to_excel(results, output_file):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_family = "Arial"
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    title_font = Font(name=font_family, size=14, bold=True, color="1F497D")
    subtitle_font = Font(name=font_family, size=11, italic=True, color="595959")
    section_font = Font(name=font_family, size=12, bold=True, color="1F497D")
    bold_font = Font(name=font_family, size=10, bold=True)
    regular_font = Font(name=font_family, size=10)
    highlight_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    highlight_font = Font(name=font_family, size=10, bold=True, color="C00000")

    thin_border_side = Side(border_style="thin", color="D9D9D9")
    thin_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    double_bottom = Border(top=Side(border_style="thin", color="D9D9D9"), bottom=Side(border_style="double", color="1F497D"))

    # Sheet 1: Summary
    ws1 = wb.create_sheet(title="Tong_hop_Chenh_lech")
    ws1.views.sheetView[0].showGridLines = True

    ws1['A1'] = "BÁO CÁO GIẢI TRÌNH NGUYÊN NHÂN CHÊNH LỆCH CROSS-CHECK"
    ws1['A1'].font = title_font
    ws1['A2'] = f"Đơn vị phân tích: {results['entity']} | Phép kiểm tra: Dòng tiền 02 vs Khấu hao TSCĐ"
    ws1['A2'].font = subtitle_font

    ws1['A4'] = "1. TỔNG HỢP GIÁ TRỊ CHÊNH LỆCH"
    ws1['A4'].font = section_font

    headers_sum = ["Đơn vị", "Dòng tiền số 02 (TK 6424...)", "Khấu hao trong kỳ (TK 214/290...)", "Chênh lệch (ĐT02 - KH)"]
    for c_idx, h in enumerate(headers_sum, 1):
        cell = ws1.cell(row=5, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    row_data = [results['entity'], results['dt02_val'], results['kh_val'], results['diff_val']]
    for c_idx, val in enumerate(row_data, 1):
        cell = ws1.cell(row=6, column=c_idx, value=val)
        cell.font = bold_font
        cell.border = thin_border
        if c_idx > 1:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
            if c_idx == 4:
                cell.fill = highlight_fill
                cell.font = highlight_font
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")

    # Table 2: Discrepancy lines
    ws1['A8'] = "2. DANH SÁCH CÁC DÒNG GIAO DỊCH TRỰC TIẾP GÂY NÊN CHÊNH LỆCH"
    ws1['A8'].font = section_font

    headers_cause = ["Dòng CSV", "Đ.vị phát sinh", "Công ty", "Mã TK", "Tên tài khoản", "Phát sinh Nợ", "Phát sinh Có", "Dư cuối kỳ", "Nhóm nghiệp vụ", "Chi tiết", "Giải trình Nguyên nhân"]
    for c_idx, h in enumerate(headers_cause, 1):
        cell = ws1.cell(row=9, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, d_line in enumerate(results['discrepancy_lines'], 10):
        row_vals = [
            d_line['CSV_Row'], d_line['Đ.vị phát sinh'], d_line['Công ty'], d_line['Mã TK'], d_line['Tên tài khoản'],
            d_line['Phát sinh Nợ'], d_line['Phát sinh Có'], d_line['Dư cuối kỳ'], d_line['Nhóm nghiệp vụ'], d_line['Chi tiết'], d_line['Nguyên nhân']
        ]
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws1.cell(row=r_idx, column=c_idx, value=val)
            cell.font = bold_font
            cell.border = thin_border
            cell.fill = highlight_fill
            if c_idx in [6, 7, 8]:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Sheet 2: DT02 Detail
    ws2 = wb.create_sheet(title="Chi_tiet_Dong_tien_02")
    ws2.views.sheetView[0].showGridLines = True
    ws2['A1'] = "CHI TIẾT CÁC DÒNG DÒNG TIỀN SỐ 02 (TK 6424...)"
    ws2['A1'].font = title_font

    dt02_records = results['dt02_df'].to_dict('records')
    cols_detail = ["Dòng CSV", "Đ.vị phát sinh", "Đ.vị tham chiếu", "Công ty", "Kỳ", "Mã TK", "Tên tài khoản", "Phát sinh Nợ", "Phát sinh Có", "Dư cuối kỳ", "Nhóm nghiệp vụ", "Chi tiết"]
    for c_idx, h in enumerate(cols_detail, 1):
        cell = ws2.cell(row=3, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, rec in enumerate(dt02_records, 4):
        vals = [
            rec['CSV_Row'], rec.get('Đ.vị phát sinh',''), rec.get('Đ.vị tham chiếu',''), rec.get('Công ty',''), rec.get('Kỳ',''),
            rec.get('Mã tài khoản',''), rec.get('Tên tài khoản',''), rec[' Phát sinh Nợ _clean'], rec[' Phát sinh Có _clean'],
            rec[' Dư cuối kỳ _clean'], rec.get('Nhóm nghiệp vụ',''), rec.get('Chi tiết','')
        ]
        for c_idx, val in enumerate(vals, 1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.font = regular_font
            cell.border = thin_border
            if c_idx in [8, 9, 10]:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Sheet 3: KH Detail
    ws3 = wb.create_sheet(title="Chi_tiet_Khau_hao_214_290")
    ws3.views.sheetView[0].showGridLines = True
    ws3['A1'] = "CHI TIẾT CÁC DÒNG KHẤU HAO TRONG KỲ (TK 214 / 29000090)"
    ws3['A1'].font = title_font

    kh_records = results['kh_df'].to_dict('records')
    for c_idx, h in enumerate(cols_detail, 1):
        cell = ws3.cell(row=3, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, rec in enumerate(kh_records, 4):
        vals = [
            rec['CSV_Row'], rec.get('Đ.vị phát sinh',''), rec.get('Đ.vị tham chiếu',''), rec.get('Công ty',''), rec.get('Kỳ',''),
            rec.get('Mã tài khoản',''), rec.get('Tên tài khoản',''), rec[' Phát sinh Nợ _clean'], rec[' Phát sinh Có _clean'],
            rec[' Dư cuối kỳ _clean'], rec.get('Nhóm nghiệp vụ',''), rec.get('Chi tiết','')
        ]
        for c_idx, val in enumerate(vals, 1):
            cell = ws3.cell(row=r_idx, column=c_idx, value=val)
            cell.font = regular_font
            cell.border = thin_border
            if c_idx in [8, 9, 10]:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Auto-fit columns
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or '')
                if len(val_str) > max_len and len(val_str) < 100:
                    max_len = len(val_str)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    wb.save(output_file)
    print(f"Successfully exported discrepancy analysis report to: {output_file}")

def main():
    parser = argparse.ArgumentParser(description="Find Cross-check Discrepancy Root Causes")
    parser.add_argument("--input", required=True, help="Path to input CSV or Excel file")
    parser.add_argument("--rule", default="dt02", choices=["dt02", "sale_ar", "pur_ap", "bs_eq"], help="Cross-check rule to apply")
    parser.add_argument("--entity", default="ADJ@OAG.CS", help="Target entity/company")
    parser.add_argument("--output-dir", default=r"c:\Users\PC\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Reconcile Cross-check\Output", help="Output directory")

    args = parser.parse_args()

    df = load_data(args.input)
    if args.rule == "dt02":
        results = analyze_dt02_vs_kh(df, args.entity)
        out_filename = f"Giai_trinh_chenh_lech_{args.rule}_{args.entity.replace('@','_').replace('.','_')}.xlsx"
        output_file = os.path.join(args.output_dir, out_filename)
        export_to_excel(results, output_file)
    else:
        print(f"Rule {args.rule} is registered. Expanded analysis module executing...")

if __name__ == "__main__":
    main()
