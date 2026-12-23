#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
analyze_tb_source.py
====================
Skill: tb-source-checker
Purpose: Read Trial Balance CSV/Excel input, classify accounts into A/L/E/R/Exp groups,
         compute group totals, check accounting equations, and export an Excel report.

Usage:
    python analyze_tb_source.py --input <path_to_csv_or_xlsx> [--output-dir <dir>] [--tolerance 1]
"""

import argparse
import os
import sys
import glob
from datetime import date
from pathlib import Path

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

import pandas as pd

# ── Try importing openpyxl / xlsxwriter for rich Excel output ──────────────
try:
    from openpyxl import load_workbook
    from openpyxl.styles import (
        PatternFill, Font, Alignment, Border, Side, numbers
    )
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ── Account classification rules ────────────────────────────────────────────
ACCOUNT_GROUPS = {
    '1': 'A',    # Asset
    '2': 'A',    # Asset
    '3': 'L',    # Liability
    '4': 'E',    # Equity
    '5': 'R',    # Revenue
    '6': 'Exp',  # Expense
    '7': 'R',    # Other Revenue
    '8': 'Exp',  # Other Expense
}

GROUP_LABELS = {
    'A':   'Tài sản (Asset)',
    'L':   'Nợ phải trả (Liability)',
    'E':   'Vốn chủ sở hữu (Equity)',
    'R':   'Doanh thu (Revenue)',
    'Exp': 'Chi phí (Expense)',
    'Other': 'Tài khoản trung gian (Other)',
}

COLUMN_ALIASES = {
    'account':        ['account', 'ma tk', 'tk', 'account_code', 'acc'],
    'account_name':   ['account_name', 'ten tk', 'name', 'ten_tk'],
    'opening_value':  ['opening_value', 'dau ky', 'so du dau ky', 'opening', 'dau_ky'],
    'dr_value':       ['dr_value', 'phat sinh no', 'no', 'dr', 'phat_sinh_no', 'debit'],
    'cr_value':       ['cr_value', 'phat sinh co', 'co', 'cr', 'phat_sinh_co', 'credit'],
    'closing_value':  ['closing_value', 'cuoi ky', 'so du cuoi ky', 'closing', 'cuoi_ky'],
}


def classify_account(acc_str: str) -> str:
    """Return group key based on the first digit of the account code."""
    acc_str = str(acc_str).strip()
    if acc_str:
        first_digit = acc_str[0]
        return ACCOUNT_GROUPS.get(first_digit, 'Other')
    return 'Other'


def normalize_col(name: str) -> str:
    """Lowercase and remove accents roughly for alias matching."""
    import unicodedata
    nfkd = unicodedata.normalize('NFKD', str(name).lower())
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).replace(' ', ' ')


def map_columns(df: pd.DataFrame) -> dict:
    """Map standard column names to actual DataFrame column names."""
    mapping = {}
    cols_normalized = {normalize_col(c): c for c in df.columns}
    for std_name, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            norm_alias = normalize_col(alias)
            if norm_alias in cols_normalized:
                mapping[std_name] = cols_normalized[norm_alias]
                break
        if std_name not in mapping:
            # Try substring match
            for norm_col, orig_col in cols_normalized.items():
                if normalize_col(std_name) in norm_col or norm_col in normalize_col(std_name):
                    mapping[std_name] = orig_col
                    break
    return mapping


def load_input(file_path: str) -> pd.DataFrame:
    """Load CSV or Excel file into a DataFrame."""
    ext = Path(file_path).suffix.lower()
    if ext == '.csv':
        # Try multiple encodings
        for enc in ('utf-8-sig', 'utf-8', 'cp1258', 'latin-1'):
            try:
                df = pd.read_csv(file_path, encoding=enc, dtype={'account': str})
                return df
            except UnicodeDecodeError:
                continue
        raise ValueError(f"Cannot decode file {file_path} with common encodings.")
    elif ext in ('.xlsx', '.xls'):
        df = pd.read_excel(file_path, dtype={'account': str})
        return df
    else:
        raise ValueError(f"Unsupported file format: {ext}")


def build_report(df: pd.DataFrame, tolerance: float = 1.0) -> dict:
    """
    Classify accounts, compute group totals, run equation checks.
    Returns a dict with all computed data for Excel export.
    """
    col_map = map_columns(df)
    required = ['account', 'opening_value', 'dr_value', 'cr_value', 'closing_value']
    missing = [r for r in required if r not in col_map]
    if missing:
        raise ValueError(
            f"Không tìm thấy các cột bắt buộc: {missing}\n"
            f"Các cột hiện có trong file: {list(df.columns)}"
        )

    # Rename to standard names
    rename_map = {v: k for k, v in col_map.items()}
    df = df.rename(columns=rename_map)
    if 'account_name' not in df.columns:
        df['account_name'] = ''

    # Coerce numeric columns
    for col in ['opening_value', 'dr_value', 'cr_value', 'closing_value']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    # Drop completely empty rows
    df = df.dropna(subset=['account'])
    df = df[df['account'].astype(str).str.strip() != '']

    # Classify
    df['group'] = df['account'].apply(lambda x: classify_account(str(x)))

    # ── Tính số dư cuối kỳ theo đúng chiều từng nhóm TK ─────────────────────
    # TK Tài sản (A) & Chi phí (Exp): số dư bình thường bên Nợ
    #   => Closing = Opening + DR - CR
    # TK Nguồn vốn (L, E, R): số dư bình thường bên Có
    #   => Closing = Opening + CR - DR
    # TK Other (TK trung gian): không kiểm tra
    DEBIT_NORMAL_GROUPS  = {'A', 'Exp'}   # số dư Nợ bình thường
    CREDIT_NORMAL_GROUPS = {'L', 'E', 'R'}  # số dư Có bình thường

    def compute_closing(row):
        grp = row['group']
        if grp in DEBIT_NORMAL_GROUPS:
            return row['opening_value'] + row['dr_value'] - row['cr_value']
        elif grp in CREDIT_NORMAL_GROUPS:
            return row['opening_value'] + row['cr_value'] - row['dr_value']
        else:  # Other — không áp dụng
            return None

    df['closing_computed'] = df.apply(compute_closing, axis=1)
    # closing_diff = actual - computed (chỉ tính cho TK có công thức)
    df['closing_diff'] = df.apply(
        lambda r: (r['closing_value'] - r['closing_computed'])
        if r['closing_computed'] is not None else 0,
        axis=1
    )
    df['closing_ok'] = df.apply(
        lambda r: (abs(r['closing_diff']) <= tolerance)
        if r['closing_computed'] is not None else True,
        axis=1
    )

    # ── Group totals ─────────────────────────────────────────────────────────
    group_totals = {}
    for grp in ['A', 'L', 'E', 'R', 'Exp', 'Other']:
        sub = df[df['group'] == grp]
        group_totals[grp] = {
            'opening': sub['opening_value'].sum(),
            'dr':      sub['dr_value'].sum(),
            'cr':      sub['cr_value'].sum(),
            'closing': sub['closing_value'].sum(),
            'count':   len(sub),
        }

    # ── Phát sinh toàn bảng (bỏ TK trung gian Other) ────────────────────────
    total_dr = df[df['group'] != 'Other']['dr_value'].sum()
    total_cr = df[df['group'] != 'Other']['cr_value'].sum()

    # ── Equation checks ──────────────────────────────────────────────────────
    A   = group_totals['A']
    L   = group_totals['L']
    E   = group_totals['E']
    R   = group_totals['R']
    Exp = group_totals['Exp']

    equations = []

    # ── PT1: A + Exp = L + E + R  (khai triển từ phương trình kép:
    #    Accounting equation + Income statement linkage)
    #    Áp dụng cho cả Đầu kỳ và Cuối kỳ
    # ─────────────────────────────────────────────────────────────────────────
    # PT1a: Đầu kỳ
    lhs1a = A['opening'] + Exp['opening']
    rhs1a = L['opening'] + E['opening'] + R['opening']
    diff1a = lhs1a - rhs1a
    equations.append({
        'id': 'PT1',
        'name': 'Can doi Dau ky (A + Exp = L + E + R)',
        'formula': 'A_dau + Exp_dau = L_dau + E_dau + R_dau',
        'lhs': float(lhs1a), 'rhs': float(rhs1a), 'diff': float(diff1a),
        'pass': bool(abs(diff1a) <= tolerance),
    })

    # PT1b: Cuối kỳ
    lhs1b = A['closing'] + Exp['closing']
    rhs1b = L['closing'] + E['closing'] + R['closing']
    diff1b = lhs1b - rhs1b
    equations.append({
        'id': 'PT2',
        'name': 'Can doi Cuoi ky (A + Exp = L + E + R)',
        'formula': 'A_cuoi + Exp_cuoi = L_cuoi + E_cuoi + R_cuoi',
        'lhs': float(lhs1b), 'rhs': float(rhs1b), 'diff': float(diff1b),
        'pass': bool(abs(diff1b) <= tolerance),
    })

    # ── PT2: Tổng phát sinh Nợ = Tổng phát sinh Có ───────────────────────────
    diff3 = total_dr - total_cr
    equations.append({
        'id': 'PT3',
        'name': 'Can doi Phat sinh (Tong DR = Tong CR)',
        'formula': 'Tong PS No = Tong PS Co',
        'lhs': float(total_dr), 'rhs': float(total_cr), 'diff': float(diff3),
        'pass': bool(abs(diff3) <= tolerance),
    })

    # ── PT3: Biến động từng dòng theo chiều đúng ─────────────────────────────
    #   TK A, Exp : Closing = Opening + DR - CR
    #   TK L, E, R: Closing = Opening + CR - DR
    bad_accounts = df[~df['closing_ok']].copy()
    equations.append({
        'id': 'PT4',
        'name': 'Bien dong tung TK (chieu Dau/Cuoi dung quy tac)',
        'formula': 'A/Exp: Cuoi=Dau+No-Co | L/E/R: Cuoi=Dau+Co-No',
        'lhs': None, 'rhs': None,
        'diff': float(bad_accounts['closing_diff'].abs().sum()),
        'pass': bool(len(bad_accounts) == 0),
        'bad_count': int(len(bad_accounts)),
    })

    return {
        'df': df,
        'group_totals': group_totals,
        'total_dr': total_dr,
        'total_cr': total_cr,
        'equations': equations,
        'bad_accounts': bad_accounts,
        'tolerance': tolerance,
    }


# ── JSON Export (output trung gian cho Agent Bao cao) ──────────────────────

def write_json_output(report: dict, output_path: str, source_filename: str) -> str:
    """
    Serialize the analysis report to JSON for consumption by tb-discrepancy-reporter.
    DataFrame rows are converted to list-of-dicts; numpy types are cast to Python natives.
    """
    import json

    df = report['df']

    # Serialize dataframe rows to plain dicts
    df_records = []
    for _, row in df.iterrows():
        rec = {
            'account':          str(row['account']),
            'account_name':     str(row.get('account_name', '')),
            'group':            str(row['group']),
            'opening_value':    float(row['opening_value']),
            'dr_value':         float(row['dr_value']),
            'cr_value':         float(row['cr_value']),
            'closing_value':    float(row['closing_value']),
            'closing_computed': float(row['closing_computed']) if row['closing_computed'] is not None else None,
            'closing_diff':     float(row['closing_diff']),
            'closing_ok':       bool(row['closing_ok']),
        }
        df_records.append(rec)

    # Serialize bad_accounts (subset of df)
    bad_records = []
    bad_df = report['bad_accounts']
    for _, row in bad_df.iterrows():
        rec = {
            'account':          str(row['account']),
            'account_name':     str(row.get('account_name', '')),
            'group':            str(row['group']),
            'opening_value':    float(row['opening_value']),
            'dr_value':         float(row['dr_value']),
            'cr_value':         float(row['cr_value']),
            'closing_value':    float(row['closing_value']),
            'closing_computed': float(row['closing_computed']) if row['closing_computed'] is not None else None,
            'closing_diff':     float(row['closing_diff']),
        }
        bad_records.append(rec)

    import numpy as np

    class NumpySafeEncoder(json.JSONEncoder):
        def default(self, obj):
            if isinstance(obj, np.integer):
                return int(obj)
            if isinstance(obj, np.floating):
                return float(obj)
            if isinstance(obj, np.bool_):
                return bool(obj)
            if isinstance(obj, np.ndarray):
                return obj.tolist()
            return super().default(obj)

    # Serialize group_totals to plain Python natives
    gt_serialized = {}
    for grp, vals in report['group_totals'].items():
        gt_serialized[grp] = {
            'opening': float(vals['opening']),
            'dr':      float(vals['dr']),
            'cr':      float(vals['cr']),
            'closing': float(vals['closing']),
            'count':   int(vals['count']),
        }

    payload = {
        'meta': {
            'source_filename': source_filename,
            'analysis_date':   date.today().isoformat(),
            'tolerance':       float(report['tolerance']),
            'total_accounts':  len(df_records),
            'bad_count':       len(bad_records),
            'total_dr':        float(report['total_dr']),
            'total_cr':        float(report['total_cr']),
        },
        'group_totals': gt_serialized,
        'equations':    report['equations'],
        'accounts':     df_records,
        'bad_accounts': bad_records,
    }

    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=2, cls=NumpySafeEncoder)



    print(f"[OK] Da luu JSON phan tich: {output_path}")
    return output_path


# ── Main entry point ─────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description='TB Source Checker (Agent 1) -- Ra soat du lieu Trial Balance, kiem tra 3 rang buoc ke toan, xuat JSON trung gian.'
    )
    parser.add_argument('--input',      required=True,
                        help='Duong dan file dau vao (.csv hoac .xlsx) trong Check TB Detail/Input/')
    parser.add_argument('--output-dir', default=None,
                        help='Thu muc luu JSON ket qua (mac dinh: Check TB Detail/Output/)')
    parser.add_argument('--tolerance',  type=float, default=1.0,
                        help='Nguong sai so ky thuat tinh bang dong (mac dinh: 1)')
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    if not input_path.exists():
        print(f"[ERROR] File dau vao khong ton tai: {input_path}")
        sys.exit(1)

    output_dir = Path(args.output_dir) if args.output_dir else input_path.parent.parent / 'Output'
    output_dir.mkdir(parents=True, exist_ok=True)

    source_stem = input_path.stem
    json_filename  = f"tb_analysis_{date.today().strftime('%Y-%m-%d')}.json"
    json_path      = output_dir / json_filename

    print(f"[INFO] Doc file: {input_path}")
    df = load_input(str(input_path))
    print(f"[INFO] So dong doc duoc: {len(df)}")

    print("[INFO] Phan loai TK va kiem tra rang buoc ke toan...")
    report = build_report(df, tolerance=args.tolerance)

    # ── In ket qua ra console ──────────────────────────────────────────────────
    print("\n" + "="*70)
    print("  KET QUA KIEM TRA RANG BUOC KE TOAN")
    print("="*70)
    all_pass = True
    for eq in report['equations']:
        if eq['pass'] is True:
            status = "PASS"
        elif eq['pass'] is False:
            status = "FAIL"
            all_pass = False
        else:
            status = "N/A"
        diff_str = f"  Chenh lech: {eq['diff']:,.0f}" if eq['diff'] is not None else ""
        extra    = f"  ({eq['bad_count']} TK bi sai)" if eq.get('bad_count') else ""
        print(f"  [{eq['id']}] {eq['name']}: {status}{diff_str}{extra}")

    print(f"\n  Tong so TK       : {len(report['df'])}")
    print(f"  TK co so du sai  : {len(report['bad_accounts'])}")
    print(f"  Tong PS No       : {report['total_dr']:,.0f}")
    print(f"  Tong PS Co       : {report['total_cr']:,.0f}")
    verdict = "DU LIEU CAN DOI [OK]" if all_pass else "DU LIEU CHUA CAN DOI [FAIL]"
    print(f"\n  Ket luan: {verdict}")
    print("="*70)

    # ── Luu JSON trung gian ──────────────────────────────────────────────────
    write_json_output(report, str(json_path), source_stem)

    print(f"\n[NEXT] De tao bao cao Excel chi tiet, chay:")
    print(f"  python \".agents/skills/tb-discrepancy-reporter/scripts/generate_tb_report.py\"")
    print(f"         --json \"{json_path}\"")
    print(f"         --output-dir \"{output_dir}\"")


if __name__ == '__main__':
    main()

