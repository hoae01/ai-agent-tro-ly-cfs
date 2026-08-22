import argparse
import json
import os
import sys
import openpyxl
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding='utf-8')

# Predefined unit mapping dictionaries per project
PROJECT_MAPPINGS = {
    'VIMC': {
        3: 'SGN_PORT.CSKỳ này',
        4: 'CCR.CSKỳ này',
        5: 'PHP.CSKỳ này',
        6: 'DNG_PORT.CSKỳ này',
        7: 'CNT_PORTKỳ này',
        8: 'CCT.CSKỳ này',
        9: 'QN_PORT.CSKỳ này',
        10: 'TRANSVINA.CSKỳ này',
        11: 'VIMC_HG.CSKỳ này',
        12: 'VIMC.HO.CSKỳ này',
        13: 'VOS.CSKỳ này',
        14: 'VINASHIP.CSKỳ này',
        15: 'BiscoKỳ này',
        16: 'VIMC_LINES.CSKỳ này',
        17: 'VOSA.CSKỳ này',
        18: 'VIMC_LOG.CSKỳ này',
        19: 'VNB.CSKỳ này',
        20: 'CPIKỳ này',
        21: 'VNL_NTKỳ này',
        25: 'VIMC.CSKỳ này',
        26: 'ADJ@VIMC.CSKỳ này'
    }
}

def load_unit_mapping(project_name: str = 'VIMC', mapping_file: str = None) -> dict:
    if mapping_file and os.path.exists(mapping_file):
        print(f"Loading custom unit mapping from JSON: {mapping_file}")
        with open(mapping_file, 'r', encoding='utf-8') as f:
            raw_map = json.load(f)
            return {int(k) if str(k).isdigit() else k: v for k, v in raw_map.items()}
    
    proj_upper = project_name.upper()
    if proj_upper in PROJECT_MAPPINGS:
        print(f"Using predefined unit mapping for project: {proj_upper}")
        return PROJECT_MAPPINGS[proj_upper]
    
    print(f"Warning: No mapping found for project '{project_name}'. Using VIMC mapping as fallback.")
    return PROJECT_MAPPINGS['VIMC']

def normalize_line_codes(ws_src, code_col_src, ws_cfs, code_col_cfs, start_row_src=5, start_row_cfs=7):
    """
    Standardize line item codes in unit self-made report (ws_src) to match CFS report line codes (ws_cfs).
    E.g. Converts '411a' in unit report to '411a -  ' if CFS report uses '411a -  '.
    """
    # 1. Map clean_code -> exact_cfs_code
    cfs_code_map = {}
    for r in range(start_row_cfs, ws_cfs.max_row + 1):
        raw_cfs_code = ws_cfs.cell(r, code_col_cfs).value
        if raw_cfs_code is not None:
            cfs_str = str(raw_cfs_code).strip()
            clean_key = cfs_str.rstrip('-').strip().lower()
            cfs_code_map[clean_key] = cfs_str

    # 2. Update ws_src line codes to match CFS exact codes
    normalized_count = 0
    for r in range(start_row_src, ws_src.max_row + 1):
        raw_src_code = ws_src.cell(r, code_col_src).value
        if raw_src_code is not None:
            src_str = str(raw_src_code).strip()
            clean_src_key = src_str.rstrip('-').strip().lower()
            if clean_src_key in cfs_code_map:
                exact_cfs_code = cfs_code_map[clean_src_key]
                if src_str != exact_cfs_code:
                    normalized_count += 1
                ws_src.cell(r, code_col_src, exact_cfs_code)
            else:
                ws_src.cell(r, code_col_src, src_str)

    print(f"Normalized {normalized_count} line code format differences in source sheet to match CFS standard codes.")

def reconcile_finance_report(input_file: str, output_file: str, project_name: str = 'VIMC', mapping_file: str = None):
    abs_input = os.path.abspath(input_file)
    abs_output = os.path.abspath(output_file)

    unit_map_bs = load_unit_mapping(project_name, mapping_file)

    print(f"Loading input file: {abs_input}")
    wb = openpyxl.load_workbook(abs_input)

    # Normalize line codes in BS 300626 against CFS BS Raw if both exist
    if 'BS 300626' in wb.sheetnames and 'CFS BS Raw' in wb.sheetnames:
        normalize_line_codes(wb['BS 300626'], code_col_src=2, ws_cfs=wb['CFS BS Raw'], code_col_cfs=3, start_row_src=5, start_row_cfs=7)

    # Normalize line codes in P&L_6th against CFS PL Raw if both exist
    if 'P&L_6th' in wb.sheetnames and 'CFS PL Raw' in wb.sheetnames:
        normalize_line_codes(wb['P&L_6th'], code_col_src=3, ws_cfs=wb['CFS PL Raw'], code_col_cfs=3, start_row_src=4, start_row_cfs=7)

    # 1. Update BS 300626 if present
    if 'BS 300626' in wb.sheetnames:
        ws_bs_src = wb['BS 300626']

        for col_idx, u_code in unit_map_bs.items():
            if isinstance(col_idx, int):
                ws_bs_src.cell(3, col_idx, u_code)

        ws_bs_src.cell(4, 26, 'ADJ@VIMC.CS')

        for r in range(5, ws_bs_src.max_row + 1):
            ws_bs_src.cell(r, 26, f'=Y{r}-V{r}')

    # 2. Update BS VIMC if present
    if 'BS VIMC' in wb.sheetnames:
        ws_bs_vimc = wb['BS VIMC']

        for c in range(5, 47): # Col E (5) to AT (46)
            col_let = get_column_letter(c)
            ws_bs_vimc.cell(4, c, f'={col_let}5&{col_let}6')

        for r in range(7, ws_bs_vimc.max_row + 1):
            val_c = ws_bs_vimc.cell(r, 3).value
            if val_c is not None:
                ws_bs_vimc.cell(r, 3, str(val_c).strip())

            for c in range(5, 47):
                col_let = get_column_letter(c)
                formula = f"=IFERROR(INDEX('BS 300626'!$B$3:$Z$149,MATCH('BS VIMC'!$C{r},'BS 300626'!$B$3:$B$149,0),MATCH('BS VIMC'!{col_let}$4,'BS 300626'!$B$3:$Z$3,0)),)"
                ws_bs_vimc.cell(r, c, formula)

    # 3. Update Reconcile BS if present
    if 'Reconcile BS' in wb.sheetnames:
        ws_rec_bs = wb['Reconcile BS']
        for r in range(7, ws_rec_bs.max_row + 1):
            for c in range(5, 47):
                col_let = get_column_letter(c)
                formula = f"='CFS BS Raw'!{col_let}{r}-'BS VIMC'!{col_let}{r}"
                ws_rec_bs.cell(r, c, formula)

    os.makedirs(os.path.dirname(abs_output), exist_ok=True)

    # Attempt win32com cleanup if file is locked by background Excel
    try:
        import win32com.client
        try:
            excel_app = win32com.client.GetActiveObject("Excel.Application")
            for w in excel_app.Workbooks:
                if os.path.abspath(w.FullName) == abs_output:
                    w.Close(False)
        except Exception:
            pass
    except Exception:
        pass

    print(f"Saving output file to: {abs_output}")
    wb.save(abs_output)
    print("Reconciliation formulas updated successfully!")

    # Attempt win32com recalculation
    try:
        import win32com.client
        excel = win32com.client.Dispatch('Excel.Application')
        excel.Visible = False
        wb_com = excel.Workbooks.Open(abs_output)
        wb_com.Save()
        wb_com.Close(True)
        excel.Quit()
        print("Excel COM recalculation completed!")
    except Exception as e:
        print(f"Notice: Excel COM recalculation skipped ({e})")

def main():
    parser = argparse.ArgumentParser(description="Reconcile Finance Report (PL & BS)")
    parser.add_argument("--input", required=True, help="Path to input Excel file")
    parser.add_argument("--output", required=True, help="Path to output Excel file")
    parser.add_argument("--project", default="VIMC", help="Project name (e.g. VIMC, BCONS, OAG)")
    parser.add_argument("--mapping-file", default=None, help="Optional path to custom JSON mapping file for other projects")

    args = parser.parse_args()
    reconcile_finance_report(args.input, args.output, args.project, args.mapping_file)

if __name__ == "__main__":
    main()
