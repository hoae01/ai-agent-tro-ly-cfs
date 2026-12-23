#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generate_tb_report.py
=====================
Skill: tb-discrepancy-reporter  (Agent 2 - Bao cao khoan lech)
Purpose: Doc file JSON phan tich tu Agent 1 (tb-source-checker), sinh bao cao
         Excel 4 sheet chuyen nghiep tai Check TB Detail/Output/.

Usage:
    python generate_tb_report.py --json <path_to_json> [--output-dir <dir>]
    python generate_tb_report.py --auto-find  # tim JSON moi nhat trong Output/
"""

import argparse
import json
import sys
import glob
from datetime import date, datetime
from pathlib import Path

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

try:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ── Constants ────────────────────────────────────────────────────────────────

GROUP_LABELS = {
    'A':     'Tai san (Asset)',
    'L':     'No phai tra (Liability)',
    'E':     'Von chu so huu (Equity)',
    'R':     'Doanh thu (Revenue)',
    'Exp':   'Chi phi (Expense)',
    'Other': 'TK trung gian (Other)',
}

DIRECTION_LABEL = {
    'A':     'No (Dau+No-Co)',
    'Exp':   'No (Dau+No-Co)',
    'L':     'Co (Dau+Co-No)',
    'E':     'Co (Dau+Co-No)',
    'R':     'Co (Dau+Co-No)',
    'Other': 'Khong ap dung',
}

# ── Load JSON ────────────────────────────────────────────────────────────────

def load_json(json_path: str) -> dict:
    with open(json_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def find_latest_json(search_dir: Path) -> Path:
    """Find the most recently modified tb_analysis_*.json in search_dir."""
    pattern = str(search_dir / 'tb_analysis_*.json')
    files = glob.glob(pattern)
    if not files:
        raise FileNotFoundError(f"Khong tim thay file tb_analysis_*.json trong: {search_dir}")
    return Path(max(files, key=lambda f: Path(f).stat().st_mtime))


# ── Excel Writer ─────────────────────────────────────────────────────────────

def write_excel_report(payload: dict, output_path: str):
    """Generate a 4-sheet Excel report from the JSON analysis payload."""

    meta       = payload['meta']
    gt         = payload['group_totals']
    eqs        = payload['equations']
    accounts   = payload['accounts']
    bad_acc    = payload['bad_accounts']
    tolerance  = meta['tolerance']
    src_name   = meta['source_filename']

    wb = Workbook()

    # ── Color palette ─────────────────────────────────────────────────────────
    C_HEADER_BLUE = '1F4E79'
    C_HEADER_GREY = '2F5496'
    C_PASS_GREEN  = 'E2EFDA'
    C_FAIL_RED    = 'FFDCE1'
    C_ORANGE_HL   = 'FCE4D6'
    C_LIGHT_GREY  = 'F2F2F2'

    def hdr_font(size=11):
        return Font(bold=True, color='FFFFFF', size=size, name='Arial')

    def body_font(bold=False, color='1F2937', size=10):
        return Font(bold=bold, color=color, size=size, name='Arial')

    def fill(hex_color):
        return PatternFill('solid', fgColor=hex_color)

    def center():
        return Alignment(horizontal='center', vertical='center', wrap_text=True)

    def right_align():
        return Alignment(horizontal='right', vertical='center')

    def left_align():
        return Alignment(horizontal='left', vertical='center')

    def thin_border():
        s = Side(style='thin', color='BFBFBF')
        return Border(left=s, right=s, top=s, bottom=s)

    num_fmt = '#,##0'

    # ─── Sheet 1: Tong hop ───────────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = 'Tong hop'

    ws1.merge_cells('A1:G1')
    ws1['A1'].value = f'TONG HOP TRIAL BALANCE THEO NHOM TAI KHOAN -- {src_name}'
    ws1['A1'].font  = Font(bold=True, size=13, color='FFFFFF', name='Arial')
    ws1['A1'].fill  = fill(C_HEADER_BLUE)
    ws1['A1'].alignment = center()
    ws1.row_dimensions[1].height = 30

    ws1.merge_cells('A2:G2')
    ws1['A2'].value = (
        f"Ngay bao cao: {date.today().strftime('%d/%m/%Y')}  |  "
        f"Nguon: {meta['analysis_date']}  |  "
        f"Nguong sai so: {tolerance:,.0f} dong"
    )
    ws1['A2'].font = body_font(color='4472C4')
    ws1['A2'].alignment = center()

    hdr1 = ['Nhom TK', 'Ten Nhom', 'So TK', 'Dau ky', 'Phat sinh No', 'Phat sinh Co', 'Cuoi ky']
    for ci, h in enumerate(hdr1, 1):
        c = ws1.cell(row=3, column=ci, value=h)
        c.font = hdr_font(); c.fill = fill(C_HEADER_GREY)
        c.alignment = center(); c.border = thin_border()

    row_colors = {
        'A': 'DEEAF1', 'L': 'FCE4D6', 'E': 'E2EFDA',
        'R': 'EBF3FB', 'Exp': 'FFF2CC', 'Other': C_LIGHT_GREY,
    }
    ri = 4
    for grp in ['A', 'L', 'E', 'R', 'Exp', 'Other']:
        g = gt[grp]
        row_data = [grp, GROUP_LABELS[grp], int(g['count']),
                    g['opening'], g['dr'], g['cr'], g['closing']]
        for ci, val in enumerate(row_data, 1):
            c = ws1.cell(row=ri, column=ci, value=val)
            c.fill = fill(row_colors[grp]); c.border = thin_border(); c.font = body_font()
            if ci >= 4:
                c.number_format = num_fmt; c.alignment = right_align()
            else:
                c.alignment = left_align()
        ri += 1

    # Tong row (tru Other)
    grps_main = ['A', 'L', 'E', 'R', 'Exp']
    tot_row = [
        'TONG', '(Tru TK trung gian)',
        sum(int(gt[g]['count']) for g in grps_main),
        sum(gt[g]['opening'] for g in grps_main),
        sum(gt[g]['dr']      for g in grps_main),
        sum(gt[g]['cr']      for g in grps_main),
        sum(gt[g]['closing'] for g in grps_main),
    ]
    for ci, val in enumerate(tot_row, 1):
        c = ws1.cell(row=ri, column=ci, value=val)
        c.font = Font(bold=True, color='FFFFFF', size=10, name='Arial')
        c.fill = fill(C_HEADER_BLUE); c.border = thin_border()
        if ci >= 4:
            c.number_format = num_fmt; c.alignment = right_align()
        else:
            c.alignment = left_align()

    for ci, w in enumerate([10, 32, 8, 22, 22, 22, 22], 1):
        ws1.column_dimensions[get_column_letter(ci)].width = w
    ws1.freeze_panes = 'A4'

    # ─── Sheet 2: Kiem tra PT ────────────────────────────────────────────────
    ws2 = wb.create_sheet('Kiem tra PT')
    ws2.merge_cells('A1:G1')
    ws2['A1'].value = 'KIEM TRA 3 RANG BUOC KE TOAN'
    ws2['A1'].font  = Font(bold=True, size=13, color='FFFFFF', name='Arial')
    ws2['A1'].fill  = fill(C_HEADER_BLUE)
    ws2['A1'].alignment = center()
    ws2.row_dimensions[1].height = 28

    eq_hdr = ['Ma PT', 'Ten Phep Kiem Tra', 'Cong thuc',
               'Ve trai (LHS)', 'Ve phai (RHS)', 'Chenh lech', 'Ket qua']
    for ci, h in enumerate(eq_hdr, 1):
        c = ws2.cell(row=2, column=ci, value=h)
        c.font = hdr_font(); c.fill = fill(C_HEADER_GREY)
        c.alignment = center(); c.border = thin_border()

    for ri2, eq in enumerate(eqs, 3):
        is_pass  = eq['pass'] is True
        is_fail  = eq['pass'] is False
        pass_str = 'PASS' if is_pass else ('FAIL' if is_fail else 'N/A')
        name_ext = f" ({eq.get('bad_count', 0)} TK bi sai)" if eq.get('bad_count') is not None else ''
        row_vals = [
            eq['id'],
            eq['name'] + name_ext,
            eq['formula'],
            eq.get('lhs'),
            eq.get('rhs'),
            eq.get('diff'),
            pass_str,
        ]
        rfill = C_PASS_GREEN if is_pass else (C_FAIL_RED if is_fail else C_LIGHT_GREY)
        for ci, val in enumerate(row_vals, 1):
            c = ws2.cell(row=ri2, column=ci, value=val)
            c.border = thin_border(); c.font = body_font()
            c.alignment = left_align() if ci <= 3 else right_align()
            if ci >= 4 and val is not None and isinstance(val, (int, float)):
                c.number_format = num_fmt
        res = ws2.cell(row=ri2, column=7)
        res.fill  = fill(rfill)
        res.font  = Font(bold=True, size=10, name='Arial',
                         color='257153' if is_pass else ('C00000' if is_fail else '595959'))
        res.alignment = center()

    for ci, w in enumerate([8, 40, 44, 22, 22, 20, 12], 1):
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.freeze_panes = 'A3'

    # ─── Sheet 3: Chi tiet TK ─────────────────────────────────────────────────
    ws3 = wb.create_sheet('Chi tiet TK')
    ws3.merge_cells('A1:I1')
    ws3['A1'].value = f'CHI TIET TAT CA TAI KHOAN -- {src_name}'
    ws3['A1'].font  = Font(bold=True, size=13, color='FFFFFF', name='Arial')
    ws3['A1'].fill  = fill(C_HEADER_BLUE)
    ws3['A1'].alignment = center()
    ws3.row_dimensions[1].height = 26

    det_hdr = ['Ma TK', 'Ten TK', 'Nhom', 'Chieu TK',
               'Dau ky', 'PS No', 'PS Co', 'Cuoi ky', 'So du OK?']
    for ci, h in enumerate(det_hdr, 1):
        c = ws3.cell(row=2, column=ci, value=h)
        c.font = hdr_font(); c.fill = fill(C_HEADER_GREY)
        c.alignment = center(); c.border = thin_border()

    # Sort by group then account
    grp_order = {'A': 0, 'L': 1, 'E': 2, 'R': 3, 'Exp': 4, 'Other': 5}
    sorted_acc = sorted(accounts, key=lambda r: (grp_order.get(r['group'], 9), r['account']))

    for ri3, rec in enumerate(sorted_acc, 3):
        ok = rec['closing_ok']
        vals = [
            rec['account'], rec['account_name'], rec['group'],
            DIRECTION_LABEL.get(rec['group'], ''),
            rec['opening_value'], rec['dr_value'], rec['cr_value'], rec['closing_value'],
            'OK' if ok else 'LECH',
        ]
        for ci, val in enumerate(vals, 1):
            c = ws3.cell(row=ri3, column=ci, value=val)
            c.border = thin_border(); c.font = body_font()
            if ci in (5, 6, 7, 8):
                c.number_format = num_fmt; c.alignment = right_align()
            else:
                c.alignment = left_align()
            if not ok and rec['group'] != 'Other':
                c.fill = fill('FFF0F0')
        status_cell = ws3.cell(row=ri3, column=9)
        status_cell.fill      = fill(C_PASS_GREEN if ok else C_FAIL_RED)
        status_cell.font      = Font(bold=True, size=10, name='Arial',
                                     color='257153' if ok else 'C00000')
        status_cell.alignment = center()

    for ci, w in enumerate([12, 46, 8, 20, 22, 22, 22, 22, 10], 1):
        ws3.column_dimensions[get_column_letter(ci)].width = w
    ws3.freeze_panes = 'A3'
    ws3.auto_filter.ref = f'A2:I{2 + len(sorted_acc)}'

    # ─── Sheet 4: TK lech so du ──────────────────────────────────────────────
    ws4 = wb.create_sheet('TK lech so du')
    ws4.merge_cells('A1:J1')
    ws4['A1'].value = (
        f'TAI KHOAN CO SO DU LECH '
        f'(A/Exp: Cuoi<>Dau+No-Co  |  L/E/R: Cuoi<>Dau+Co-No) '
        f'-- Tong: {len(bad_acc)} TK'
    )
    ws4['A1'].font  = Font(bold=True, size=12, color='FFFFFF', name='Arial')
    ws4['A1'].fill  = fill('C00000')
    ws4['A1'].alignment = center()
    ws4.row_dimensions[1].height = 32

    bad_hdr = ['Ma TK', 'Ten TK', 'Nhom', 'Chieu TK',
               'Dau ky', 'PS No', 'PS Co',
               'Cuoi ky (Thuc te)', 'Cuoi ky (Tinh toan)', 'Chenh lech']
    for ci, h in enumerate(bad_hdr, 1):
        c = ws4.cell(row=2, column=ci, value=h)
        c.font = hdr_font(); c.fill = fill(C_HEADER_GREY)
        c.alignment = center(); c.border = thin_border()

    if not bad_acc:
        ws4.merge_cells('A3:J3')
        ok_cell = ws4['A3']
        ok_cell.value = 'Tat ca tai khoan co so du cuoi ky khop voi tinh toan. Khong co loi!'
        ok_cell.font  = Font(bold=True, size=11, color='257153', name='Arial')
        ok_cell.fill  = fill(C_PASS_GREEN)
        ok_cell.alignment = center()
        ws4.row_dimensions[3].height = 28
    else:
        bad_sorted = sorted(bad_acc, key=lambda r: abs(r['closing_diff']), reverse=True)
        for ri4, rec in enumerate(bad_sorted, 3):
            vals = [
                rec['account'], rec['account_name'], rec['group'],
                DIRECTION_LABEL.get(rec['group'], ''),
                rec['opening_value'], rec['dr_value'], rec['cr_value'],
                rec['closing_value'], rec['closing_computed'], rec['closing_diff'],
            ]
            for ci, val in enumerate(vals, 1):
                c = ws4.cell(row=ri4, column=ci, value=val)
                c.border = thin_border(); c.font = body_font()
                if ci >= 5:
                    c.number_format = num_fmt; c.alignment = right_align()
                else:
                    c.alignment = left_align()
            diff_cell = ws4.cell(row=ri4, column=10)
            diff_cell.fill = fill(C_ORANGE_HL)
            diff_cell.font = Font(bold=True, color='C00000', size=10, name='Arial')

    for ci, w in enumerate([12, 46, 8, 20, 20, 20, 20, 20, 20, 18], 1):
        ws4.column_dimensions[get_column_letter(ci)].width = w
    ws4.freeze_panes = 'A3'

    wb.save(output_path)
    print(f"[OK] Da luu bao cao Excel: {output_path}")


# ── Main entry point ─────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description='TB Discrepancy Reporter (Agent 2) -- Sinh bao cao Excel tu ket qua JSON cua Agent 1.'
    )
    grp = parser.add_mutually_exclusive_group(required=True)
    grp.add_argument('--json',       help='Duong dan den file JSON phan tich (.json)')
    grp.add_argument('--auto-find',  action='store_true',
                     help='Tu dong tim file tb_analysis_*.json moi nhat trong Output/')

    parser.add_argument('--output-dir', default=None,
                        help='Thu muc luu file Excel (mac dinh: cung thu muc voi JSON)')
    parser.add_argument('--search-dir', default=None,
                        help='Thu muc tim JSON khi dung --auto-find (mac dinh: Check TB Detail/Output/)')
    args = parser.parse_args()

    # Resolve JSON path
    if args.auto_find:
        search_dir = Path(args.search_dir) if args.search_dir else (
            Path(__file__).parent.parent.parent.parent.parent /
            'Check TB Detail' / 'Output'
        )
        json_path = find_latest_json(search_dir)
        print(f"[AUTO] Tim thay JSON moi nhat: {json_path}")
    else:
        json_path = Path(args.json).resolve()
        if not json_path.exists():
            print(f"[ERROR] File JSON khong ton tai: {json_path}")
            sys.exit(1)

    output_dir = Path(args.output_dir) if args.output_dir else json_path.parent
    output_dir.mkdir(parents=True, exist_ok=True)

    # Load payload
    print(f"[INFO] Doc JSON: {json_path}")
    payload = load_json(str(json_path))
    meta = payload['meta']
    print(f"[INFO] Nguon: {meta['source_filename']}  |  Ngay phan tich: {meta['analysis_date']}")
    print(f"[INFO] Tong TK: {meta['total_accounts']}  |  TK bi lech: {meta['bad_count']}")

    # Generate output filename
    src_stem    = meta['source_filename']
    report_date = date.today().strftime('%Y-%m-%d')
    xlsx_name   = f"TB_Report_{src_stem}_{report_date}.xlsx"
    xlsx_path   = output_dir / xlsx_name

    if not HAS_OPENPYXL:
        import os
        print("[WARNING] openpyxl chua duoc cai. Dang cai dat...")
        os.system("pip install openpyxl -q")

    write_excel_report(payload, str(xlsx_path))
    print(f"\n[DONE] Bao cao Excel da xuat tai: {xlsx_path}")


if __name__ == '__main__':
    main()
