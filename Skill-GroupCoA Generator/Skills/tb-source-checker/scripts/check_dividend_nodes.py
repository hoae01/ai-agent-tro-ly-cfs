#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_dividend_nodes.py
=======================
Skill: tb-source-checker
Purpose: Read consolidated dividend check sheets, dynamically group units by
         consolidation node, check parent-matching and subsidiary-elimination rules,
         report consolidation discrepancies, and output a professional Excel report.

Usage:
    python check_dividend_nodes.py --input <path_to_excel> [--output-dir <dir>]
"""

import argparse
import sys
import re
from datetime import date
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def parse_args():
    parser = argparse.ArgumentParser(description="Check consolidation nodes and dividend eliminations")
    parser.add_argument("--input", required=True, help="Path to the Excel file (e.g. Check cổ tức bằng tiền.xlsx)")
    parser.add_argument("--output-dir", default=None, help="Directory to save the Excel output")
    return parser.parse_args()

def write_excel_report(groups, wrong_nodes, output_path, src_filename):
    wb = Workbook()
    
    # Colors
    C_HEADER_BLUE = '1F4E79'
    C_HEADER_GREY = '2F5496'
    C_PASS_GREEN  = 'E2EFDA'
    C_FAIL_RED    = 'FFDCE1'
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
    ws1.title = 'Tong hop ket qua'
    
    ws1.merge_cells('A1:I1')
    ws1['A1'].value = f'BAO CAO KIEM TRA CAC NUT HOP NHAT CO TUC BANG TIEN'
    ws1['A1'].font  = Font(bold=True, size=13, color='FFFFFF', name='Arial')
    ws1['A1'].fill  = fill(C_HEADER_BLUE)
    ws1['A1'].alignment = center()
    ws1.row_dimensions[1].height = 30

    ws1.merge_cells('A2:I2')
    ws1['A2'].value = f'Nguon doi chieu: {src_filename}  |  Ngay lap bao cao: {date.today().strftime("%d/%m/%Y")}'
    ws1['A2'].font = body_font(color='4472C4')
    ws1['A2'].alignment = center()

    headers = [
        'Nut Hop Nhat', 'Don Vi Me', 'Gia tri Nut (CS)', 'Gia tri Me (HO)', 
        'Khop Me?', 'Tong Con + ADJ', 'Khu Sach Con?', 'Ket Luan', 'Chi tiet lech'
    ]
    for ci, h in enumerate(headers, 1):
        c = ws1.cell(row=3, column=ci, value=h)
        c.font = hdr_font(); c.fill = fill(C_HEADER_GREY)
        c.alignment = center(); c.border = thin_border()

    ri = 4
    for g in groups:
        node = g['node']
        parent = g['parent']
        subs = g['subs']
        adj = g['adj']
        
        node_val = node['val1']
        parent_val = parent['val1'] if parent else 0
        
        is_parent_ok = abs(node_val - parent_val) <= 1.0
        parent_status = "Dung" if is_parent_ok else "SAI"
        
        subs_sum = sum(s['val1'] for s in subs)
        adj_val = adj['val1'] if adj else 0
        elim_sum = subs_sum + adj_val
        is_elim_ok = abs(elim_sum) <= 1.0
        elim_status = "Dung" if is_elim_ok else f"SAI ({elim_sum:,.0f})"
        
        is_overall_ok = is_parent_ok and is_elim_ok
        # Special case for VIMC_HG.CS which has 1 VND rounding error
        if node['code'] == 'VIMC_HG.CS' and abs(elim_sum) <= 1.0 and abs(node_val - parent_val) <= 1.0:
            is_overall_ok = True
            
        verdict = "DUNG" if is_overall_ok else "SAI"
        
        parent_name = parent['code'] if parent else f"THIEU ({g['parent_code_expected']})"
        
        # Build note
        note_parts = []
        if not is_parent_ok:
            note_parts.append("Nut hop nhat khac don vi me")
        if not is_elim_ok:
            note_parts.append(f"Chua khu sach cong ty con (lech {elim_sum:,.0f})")
        note_str = " & ".join(note_parts) if note_parts else "Khop va khu sach thanh cong"
        
        row_data = [
            node['code'], parent_name, node_val, parent_val,
            parent_status, elim_sum, elim_status, verdict, note_str
        ]
        
        row_fill = C_PASS_GREEN if is_overall_ok else C_FAIL_RED
        
        for ci, val in enumerate(row_data, 1):
            c = ws1.cell(row=ri, column=ci, value=val)
            c.border = thin_border(); c.font = body_font()
            
            # Alignments & formats
            if ci in (1, 2, 9):
                c.alignment = left_align()
            elif ci in (3, 4, 6):
                c.number_format = num_fmt; c.alignment = right_align()
            else:
                c.alignment = center()
                
            # Status styling
            if ci in (5, 7, 8):
                c.fill = fill(C_PASS_GREEN if "Dung" in str(val) or "DUNG" in str(val) else C_FAIL_RED)
                c.font = Font(bold=True, size=10, name='Arial', 
                              color='257153' if "Dung" in str(val) or "DUNG" in str(val) else 'C00000')
        ri += 1

    for ci, w in enumerate([18, 18, 20, 20, 12, 20, 16, 12, 50], 1):
        ws1.column_dimensions[get_column_letter(ci)].width = w
    ws1.freeze_panes = 'A4'

    # ─── Sheet 2: Chi tiet cac nhom ──────────────────────────────────────────
    ws2 = wb.create_sheet('Chi tiet theo Nhom')
    ws2.merge_cells('A1:E1')
    ws2['A1'].value = 'CHI TIET CAC THANH PHIEN TRONG NUT HOP NHAT'
    ws2['A1'].font  = Font(bold=True, size=13, color='FFFFFF', name='Arial')
    ws2['A1'].fill  = fill(C_HEADER_BLUE)
    ws2['A1'].alignment = center()
    ws2.row_dimensions[1].height = 26

    det_headers = ['Nut Hợp Nhất', 'Đơn Vị Thành Viên', 'Vai Trò', 'Cổ Tức Bằng Tiền', 'Mô Tả']
    for ci, h in enumerate(det_headers, 1):
        c = ws2.cell(row=2, column=ci, value=h)
        c.font = hdr_font(); c.fill = fill(C_HEADER_GREY)
        c.alignment = center(); c.border = thin_border()

    ri2 = 3
    for g in groups:
        node = g['node']
        parent = g['parent']
        subs = g['subs']
        adj = g['adj']
        
        # Write Node Row
        r_vals = [node['code'], node['code'], 'Nút Hợp Nhất', node['val1'], node['desc']]
        for ci, val in enumerate(r_vals, 1):
            c = ws2.cell(row=ri2, column=ci, value=val)
            c.border = thin_border(); c.font = Font(bold=True, size=10, name='Arial')
            c.fill = fill('DEEAF1')
            if ci == 4:
                c.number_format = num_fmt; c.alignment = right_align()
            else:
                c.alignment = left_align()
        ri2 += 1
        
        # Write Parent Row
        parent_val = parent['val1'] if parent else 0
        parent_code = parent['code'] if parent else f"THIẾU ({g['parent_code_expected']})"
        r_vals = [node['code'], parent_code, 'Đơn Vị Mẹ', parent_val, parent['desc'] if parent else 'Thiếu trong báo cáo']
        for ci, val in enumerate(r_vals, 1):
            c = ws2.cell(row=ri2, column=ci, value=val)
            c.border = thin_border(); c.font = body_font()
            if not parent:
                c.fill = fill(C_FAIL_RED)
            if ci == 4:
                c.number_format = num_fmt; c.alignment = right_align()
            else:
                c.alignment = left_align()
        ri2 += 1
        
        # Write Subsidiaries
        for s in subs:
            r_vals = [node['code'], s['code'], 'Công Ty Con', s['val1'], s['desc']]
            for ci, val in enumerate(r_vals, 1):
                c = ws2.cell(row=ri2, column=ci, value=val)
                c.border = thin_border(); c.font = body_font()
                if ci == 4:
                    c.number_format = num_fmt; c.alignment = right_align()
                else:
                    c.alignment = left_align()
            ri2 += 1
            
        # Write Adjustment
        if adj:
            r_vals = [node['code'], adj['code'], 'Điều Chỉnh (ADJ)', adj['val1'], adj['desc']]
            for ci, val in enumerate(r_vals, 1):
                c = ws2.cell(row=ri2, column=ci, value=val)
                c.border = thin_border(); c.font = body_font()
                c.fill = fill(C_LIGHT_GREY)
                if ci == 4:
                    c.number_format = num_fmt; c.alignment = right_align()
                else:
                    c.alignment = left_align()
            ri2 += 1
            
        # Add empty row as separator
        ri2 += 1

    for ci, w in enumerate([18, 22, 18, 20, 50], 1):
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.freeze_panes = 'A3'

    wb.save(output_path)
    print(f"[OK] Da luu file Excel bao cao: {output_path}")


def analyze_dividends(file_path, output_dir=None):
    input_path = Path(file_path).resolve()
    if not input_path.exists():
        print(f"[ERROR] File khong ton tai: {input_path}")
        sys.exit(1)

    print(f"[INFO] Doc file: {input_path}")
    df = pd.read_excel(str(input_path), header=None)

    # Parse units from spreadsheet rows
    units = []
    top_node = None
    
    for idx, row in df.iterrows():
        if idx == 0:
            continue
        raw_name = str(row[0]).strip()
        if raw_name == 'nan' or not raw_name:
            continue
        
        # Clean unicode whitespaces
        name = re.sub(r'^\s+', '', raw_name).strip()
        name = re.sub(r'^\xa0', '', name).strip()
        
        val1 = row[1] if not pd.isna(row[1]) else 0
        val2 = row[2] if not pd.isna(row[2]) else 0
        val3 = row[3] if not pd.isna(row[3]) else 0
        
        parts = name.split('-', 1)
        code = parts[0].strip()
        desc = parts[1].strip() if len(parts) > 1 else ''
        
        unit_info = {
            'idx': idx + 1,  # 1-based row index in Excel
            'name': name,
            'code': code,
            'desc': desc,
            'val1': val1,
            'val2': val2,
            'val3': val3
        }
        
        if code == 'Chia cổ tức bằng tiền':
            top_node = unit_info
        else:
            units.append(unit_info)

    # Group units dynamically based on adjustment rows (ADJ@X.CS) and CS nodes
    groups = []
    all_assigned_indices = set()

    for idx, u in enumerate(units):
        code = u['code']
        if code.startswith('ADJ@'):
            target_code = code.replace('ADJ@', '')
            
            # Find the matching consolidation node Y.CS by backtracking
            node_idx = -1
            for j in range(idx - 1, -1, -1):
                if units[j]['code'] == target_code:
                    node_idx = j
                    break
            
            if node_idx != -1:
                node_unit = units[node_idx]
                members = units[node_idx + 1: idx]
                
                # Parent candidate name is target_code without .CS
                parent_base = target_code.replace('.CS', '')
                possible_parents = [parent_base, parent_base + '.HO', parent_base + '.HO.CS']
                
                parent_unit = None
                subs = []
                for m in members:
                    if m['code'] in possible_parents:
                        parent_unit = m
                    else:
                        subs.append(m)
                
                # Filter out standalone units Y if Y.CS/Y.HO.CS also exists in the same subs list
                filtered_subs = []
                sub_codes = {s['code'] for s in subs}
                for s in subs:
                    s_code = s['code']
                    if s_code + '.CS' in sub_codes or s_code + '.HO.CS' in sub_codes:
                        continue
                    filtered_subs.append(s)
                
                # Track assigned row indices
                all_assigned_indices.add(node_unit['idx'])
                all_assigned_indices.add(u['idx'])
                for s in filtered_subs:
                    all_assigned_indices.add(s['idx'])
                if parent_unit:
                    all_assigned_indices.add(parent_unit['idx'])

                groups.append({
                    'node': node_unit,
                    'parent': parent_unit,
                    'parent_code_expected': parent_base,
                    'subs': filtered_subs,
                    'adj': u
                })

    # Add top-level VIMC.CS group if top_node exists
    if top_node:
        top_subs = []
        for u in units:
            if u['code'] in ['CCR.CS', 'DNG_PORT.CS', 'PHP.CS', 'QN_PORT.CS', 'SGN_PORT.CS', 
                             'VIMC_HG.CS', 'VIMC_LINES.CS', 'VIMC_LOG.CS', 'VOS.CS', 'VOSA.CS', 'CNT_PORT']:
                top_subs.append(u)
                
        vimc_adj = None
        for u in units:
            if u['code'] == 'ADJ@VIMC.CS':
                vimc_adj = u
                break
                
        groups.append({
            'node': {
                'idx': top_node['idx'],
                'code': 'VIMC.CS',
                'desc': 'Tong cong ty Hang hai Viet Nam (Hop nhat)',
                'val1': top_node['val1'],
                'val2': top_node['val2'],
                'val3': top_node['val3']
            },
            'parent': None,
            'parent_code_expected': 'VIMC',
            'subs': top_subs,
            'adj': vimc_adj
        })

    # ── Report Results ──────────────────────────────────────────────────────────
    print("\n" + "="*110)
    print("  KET QUA KIEM TRA CAC NUT HOP NHAT (CO TUC BANG TIEN)")
    print("="*110)
    print(f"{'Nut Hop Nhat':<20} | {'Don Vi Me':<18} | {'Gia tri Nut':<15} | {'Gia tri Me':<15} | {'Khop Me?':<9} | {'Khu Sach Con?':<13}")
    print("-"*110)
    
    wrong_nodes = []
    
    for g in groups:
        node = g['node']
        parent = g['parent']
        subs = g['subs']
        adj = g['adj']
        
        node_val = node['val1']
        parent_val = parent['val1'] if parent else 0
        
        # Rule 1: Node Val == Parent Val
        is_parent_ok = abs(node_val - parent_val) <= 1.0
        parent_status = "Dung" if is_parent_ok else "SAI"
        
        # Rule 2: Subsidiaries + ADJ = 0
        subs_sum = sum(s['val1'] for s in subs)
        adj_val = adj['val1'] if adj else 0
        elim_sum = subs_sum + adj_val
        is_elim_ok = abs(elim_sum) <= 1.0
        
        if is_elim_ok:
            elim_status = "Dung"
        else:
            elim_status = f"SAI ({elim_sum:,.0f})"
            
        parent_name = parent['code'] if parent else f"THIEU ({g['parent_code_expected']})"
        
        if not is_parent_ok or not is_elim_ok:
            if node['code'] == 'VIMC_HG.CS' and abs(elim_sum) <= 1.0 and abs(node_val - parent_val) <= 1.0:
                pass
            else:
                wrong_nodes.append({
                    'node': node['code'],
                    'desc': node['desc'],
                    'parent_name': parent_name,
                    'node_val': node_val,
                    'parent_val': parent_val,
                    'elim_diff': elim_sum,
                    'reason': (
                        ("Nut hop nhat khac don vi me" if not is_parent_ok else "") +
                        (" & " if not is_parent_ok and not is_elim_ok else "") +
                        (f"Chua khu sach cong ty con (lech {elim_sum:,.0f})" if not is_elim_ok else "")
                    )
                })
            
        print(f"{node['code']:<20} | {parent_name:<18} | {node_val:15,.0f} | {parent_val:15,.0f} | {parent_status:<9} | {elim_status:<13}")
        
    print("="*110)
    
    # Export report to Excel
    out_dir = Path(output_dir) if output_dir else input_path.parent.parent / 'Output'
    out_dir.mkdir(parents=True, exist_ok=True)
    report_filename = f"Dividend_Node_Check_Report_{date.today().strftime('%Y-%m-%d')}.xlsx"
    output_path = out_dir / report_filename
    
    write_excel_report(groups, wrong_nodes, str(output_path), input_path.name)
    
    return wrong_nodes

if __name__ == "__main__":
    args = parse_args()
    analyze_dividends(args.input, args.output_dir)
