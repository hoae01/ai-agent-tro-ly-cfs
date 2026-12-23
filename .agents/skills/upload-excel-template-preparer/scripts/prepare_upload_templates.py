#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Prepare CFS Excel Upload Templates for multiple units without modifying the base template.

Workflow:
1. Verify all required input files exist (never run on stale cached data).
2. Read GroupCoA, Mapping workbook (Mapping_Cong_Ty_Con & Mapping_Cong_Ty_Lien_Ket,
   plus CoA Tập đoàn for validation), and target unit list.
   - Automatically falls back to read-only Excel COM extraction when a workbook
     is currently open/locked in Microsoft Excel on Windows.
3. For each requested unit:
   - Exact match on Mã ĐVCS first; if missing, checks disjoint sub-unit prefix `<UNIT>-*`
     (e.g., `G3L` -> `G3L-ICD` + `G3L-RAY`) unless `--split-prefix` is enabled.
   - Filters to mapped leaf accounts (non-empty Group CoA code), excluding parent rows
     and unmapped closing accounts (e.g., 911*).
   - Validates AcctType (A/L/E/R/Exp), BalanceSide (Dr/Cr), and Group CoA code membership.
   - Deduplicates repeated Account codes (e.g., B1K/B1D combining multiple sub-companies)
     after asserting zero mapping conflicts on (GroupCoA, AcctType, BalanceSide).
4. Creates one Excel file per unit by surgically updating ONLY the `TrialBal` worksheet XML
   inside a fresh copy of the template ZIP:
   - Preserves the original template file untouched (SHA-256 verified before & after).
   - Preserves every other sheet (Mô tả dữ liệu, Rule, Mapping, Check, GroupCoA_HPG,
     Sales, Purchase, AR, AP), styles, conditional formatting, defined names, and links
     byte-for-byte.
   - Populates TrialBal columns A, B, G, H, J as strings/values, C/D/E as 0, and keeps
     exact template formulas on F (ClosingValue) and I (ValidMovement).
   - Removes stale calcChain.xml and sets fullCalcOnLoad="1" for clean Excel opening.
"""

from __future__ import annotations

import argparse
import hashlib
import os
import re
import subprocess
import sys
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape

import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")


DEFAULT_TEMPLATE_SHEET = "TrialBal"
DEFAULT_SUBSIDIARY_SHEETS = ("Mapping_Cong_Ty_Con", "Mapping_Cong_Ty_Lien_Ket")
DEFAULT_GROUP_COA_SHEETS = ("CoA Tập đoàn", "GroupCoA_HPG")
DEFAULT_MISSING_MANDATORY_SHEET = "Chi_Tiet_Thieu_TK_Bat_Buoc"
VALID_ACCT_TYPES = {"A", "L", "E", "R", "Exp"}
VALID_BALANCE_SIDES = {"Dr", "Cr"}


@dataclass
class MandatoryCoAAccount:
    group_coa: str
    raw_code: str
    account_name: str
    acct_type: str
    balance_side: str
    converted_from: str = ""


@dataclass
class AccountRow:
    unit_code: str
    account_code: str
    account_name: str
    balance_side: str  # Dr / Cr
    acct_type: str     # A / L / E / R / Exp
    group_coa: str     # 8-digit Group CoA code
    source_sheet: str
    source_unit: str


@dataclass
class UnitResolution:
    requested_unit: str
    status: str  # OK | SKIPPED | CONFLICT
    source_sheet: str = ""
    matched_units: List[str] = field(default_factory=list)
    rows: List[AccountRow] = field(default_factory=list)
    total_raw_rows: int = 0
    excluded_unmapped: int = 0
    dedup_removed: int = 0
    name_conflicts: List[Tuple[str, List[str]]] = field(default_factory=list)
    invalid_rows: List[str] = field(default_factory=list)
    not_in_group_coa: List[str] = field(default_factory=list)
    mandatory_added: int = 0
    mandatory_already_in_a: int = 0
    output_path: Optional[Path] = None
    reason: str = ""


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_text(val: object) -> str:
    if val is None:
        return ""
    s = str(val).replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def norm_header(val: object) -> str:
    s = norm_text(val).lower()
    s = unicodedata.normalize("NFC", s)
    return s


def clean_code(val: object) -> str:
    """Normalize account code while strictly preserving leading zeros and text codes."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return repr(val)
    s = str(val).strip()
    # Excel COM Value2 occasionally returns integer-looking codes as "1111.0"
    if re.fullmatch(r"\d+\.0", s):
        return s[:-2]
    return s


def _dump_open_excel_sheets_via_com(xlsx_path: Path, sheet_names: Optional[Sequence[str]] = None) -> Dict[str, List[List[str]]]:
    """Read-only extraction from an already-open Excel workbook via Windows PowerShell COM."""
    if os.name != "nt":
        raise PermissionError(f"File is locked and COM fallback is Windows-only: {xlsx_path}")

    target_name = xlsx_path.name
    with tempfile.TemporaryDirectory(prefix="cfs_com_dump_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        wanted_js = ""
        if sheet_names:
            escaped = ",".join("'" + s.replace("'", "''") + "'" for s in sheet_names)
            wanted_js = f"$wanted = @({escaped})"
        else:
            wanted_js = "$wanted = $null"

        ps_script = f"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$targetName = '{target_name.replace("'", "''")}'
$outDir = '{str(tmp_path).replace("'", "''")}'
{wanted_js}

$excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$wb = $null
foreach ($w in $excel.Workbooks) {{
  if ($w.Name -eq $targetName) {{ $wb = $w; break }}
}}
if ($null -eq $wb) {{
  throw "Workbook '$targetName' is locked by another process and not found in active Excel instance."
}}

$idx = 0
foreach ($sh in $wb.Sheets) {{
  if ($null -ne $wanted -and ($wanted -notcontains $sh.Name)) {{ continue }}
  $idx++
  $metaPath = Join-Path $outDir ("sheet_" + $idx + ".name")
  $tsvPath  = Join-Path $outDir ("sheet_" + $idx + ".tsv")
  [System.IO.File]::WriteAllText($metaPath, $sh.Name, [System.Text.Encoding]::UTF8)

  $used = $sh.UsedRange
  $vals = $used.Value2
  if ($null -eq $vals) {{
    [System.IO.File]::WriteAllText($tsvPath, "", [System.Text.Encoding]::UTF8)
    continue
  }}
  $sw = New-Object System.IO.StreamWriter($tsvPath, $false, [System.Text.Encoding]::UTF8)
  if ($vals -is [System.Array] -and $vals.Rank -eq 2) {{
    $rLo = $vals.GetLowerBound(0); $rHi = $vals.GetUpperBound(0)
    $cLo = $vals.GetLowerBound(1); $cHi = $vals.GetUpperBound(1)
    $nCols = $cHi - $cLo + 1
    for ($r = $rLo; $r -le $rHi; $r++) {{
      $line = New-Object string[] $nCols
      for ($c = $cLo; $c -le $cHi; $c++) {{
        $v = $vals[$r, $c]
        if ($null -eq $v) {{ $line[$c - $cLo] = "" }}
        else {{ $line[$c - $cLo] = ("$v" -replace "`r`n|`n|`r", " " -replace "`t", " ") }}
      }}
      $sw.WriteLine(($line -join "`t"))
    }}
  }} else {{
    $sw.WriteLine(("$vals" -replace "`r`n|`n|`r", " " -replace "`t", " "))
  }}
  $sw.Close()
}}
"""
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if proc.returncode != 0:
            raise PermissionError(
                f"Cannot read locked workbook {xlsx_path.name}. "
                f"Close it in Excel or keep it open in the active Excel instance. Details: {proc.stderr.strip()}"
            )

        result: Dict[str, List[List[str]]] = {}
        for meta_file in sorted(tmp_path.glob("sheet_*.name")):
            sh_name = meta_file.read_text(encoding="utf-8-sig").strip()
            tsv_file = meta_file.with_suffix(".tsv")
            rows: List[List[str]] = []
            with tsv_file.open("r", encoding="utf-8-sig") as f:
                for line in f:
                    rows.append(line.rstrip("\r\n").split("\t"))
            result[sh_name] = rows
        return result


def read_excel_sheets(xlsx_path: Path, wanted_sheets: Optional[Sequence[str]] = None) -> Tuple[Dict[str, List[List[object]]], str]:
    """Read sheets as row lists; fall back to read-only COM if file is open in Excel."""
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        try:
            data: Dict[str, List[List[object]]] = {}
            for sh_name in wb.sheetnames:
                if wanted_sheets and sh_name not in wanted_sheets:
                    continue
                ws = wb[sh_name]
                data[sh_name] = [list(row) for row in ws.iter_rows(values_only=True)]
            return data, "openpyxl"
        finally:
            wb.close()
    except PermissionError:
        print(f"  [INFO] File đang mở trong Excel ({xlsx_path.name}) -> đọc read-only qua Excel COM...")
        com_data = _dump_open_excel_sheets_via_com(xlsx_path, wanted_sheets)
        return com_data, "excel-com"


def find_header_row(rows: Sequence[Sequence[object]], required_tokens: Sequence[str], max_scan: int = 20) -> Tuple[int, Dict[str, int]]:
    for idx, row in enumerate(rows[:max_scan]):
        headers = [norm_header(c) for c in row]
        if all(any(tok in h for h in headers) for tok in required_tokens):
            col_map = {h: c for c, h in enumerate(headers) if h}
            return idx, col_map
    raise ValueError(f"Không tìm thấy dòng tiêu đề chứa các cột bắt buộc: {required_tokens}")


def pick_col(headers: Sequence[str], candidates: Sequence[str], exclude: Sequence[str] = ()) -> Optional[int]:
    for cand in candidates:
        c_low = norm_header(cand)
        for i, h in enumerate(headers):
            if h == c_low and not any(ex in h for ex in exclude):
                return i
    for cand in candidates:
        c_low = norm_header(cand)
        for i, h in enumerate(headers):
            if c_low in h and not any(ex in h for ex in exclude):
                return i
    return None


def load_target_units(unit_list_path: Path) -> List[str]:
    sheets, mode = read_excel_sheets(unit_list_path)
    first_sheet_name = next(iter(sheets))
    rows = sheets[first_sheet_name]
    print(f"[INPUT] Danh sách đơn vị: {unit_list_path.name} (sheet='{first_sheet_name}', mode={mode})")

    units: List[str] = []
    seen = set()
    # Skip header row if it looks like a label
    start_idx = 0
    if rows:
        first_cell = norm_header(rows[0][0] if rows[0] else "")
        if any(k in first_cell for k in ("tên đơn vị", "mã đơn vị", "mã đvcs", "đơn vị", "unit", "coa")):
            start_idx = 1

    for row in rows[start_idx:]:
        if not row:
            continue
        u = norm_text(row[0])
        if not u:
            continue
        if u not in seen:
            units.append(u)
            seen.add(u)
    return units


def load_group_coa_details(
    group_coa_path: Optional[Path],
    mapping_sheets: Dict[str, List[List[object]]],
    code_mode: str = "converted",
) -> Tuple[set, Dict[str, Tuple[str, str, str]], List[MandatoryCoAAccount], str]:
    """Return (validation_codes, coa_td_info_map, mandatory_accounts, validation_source_label).

    - Pulls mandatory accounts where `Loại TK` contains "bắt buộc" from GroupCoA_HPG.
    - In `converted` mode (default), maps legacy codes (e.g., 15.12.26) to the live
      `CoA Tập đoàn` codes (e.g., 22.12.26) using `Chi_Tiet_Thieu_TK_Bat_Buoc` so codes
      like 12840020 never collide with renamed accounts and attributes (33120010 L/Cr)
      stay 100% consistent with subsidiary/associate mappings and template Rule sheet.
    """
    raw_mandatory: List[Tuple[str, str, str, str]] = []  # (code, name, type, side)
    ref_codes = set()
    if group_coa_path and group_coa_path.exists():
        g_sheets, g_mode = read_excel_sheets(group_coa_path)
        sh_name = "GroupCoA_HPG" if "GroupCoA_HPG" in g_sheets else next(
            (n for n in g_sheets if "groupcoa" in n.lower() or "coa" in n.lower()),
            next(iter(g_sheets)),
        )
        rows = g_sheets[sh_name]
        h_idx, _ = find_header_row(rows, ("mã", "tên"))
        headers = [norm_header(c) for c in rows[h_idx]]
        code_col = pick_col(headers, ("mã số tài khoản", "mã tk", "mã số"))
        name_col = pick_col(headers, ("tên tài khoản", "tên tk"))
        cat_col = pick_col(headers, ("loại tk", "loại tài khoản"))
        type_col = pick_col(headers, ("thuộc tính",))
        side_col = pick_col(headers, ("bên dư",))

        if code_col is not None:
            for r in rows[h_idx + 1:]:
                def gget(col: Optional[int]) -> object:
                    return r[col] if (col is not None and col < len(r)) else None

                code = clean_code(gget(code_col))
                if not code:
                    continue
                ref_codes.add(code)
                cat = norm_header(gget(cat_col))
                if "bắt buộc" in cat:
                    raw_mandatory.append((
                        code,
                        norm_text(gget(name_col)),
                        norm_text(gget(type_col)),
                        norm_text(gget(side_col)),
                    ))
        print(
            f"[INPUT] GroupCoA tham chiếu: {group_coa_path.name} "
            f"(sheet='{sh_name}', {len(ref_codes)} TK, {len(raw_mandatory)} TK bắt buộc, mode={g_mode})"
        )

    td_codes = set()
    td_info: Dict[str, Tuple[str, str, str]] = {}
    td_sheet = next((n for n in mapping_sheets if "coa tập đoàn" in norm_header(n)), None)
    if td_sheet:
        rows = mapping_sheets[td_sheet]
        h_idx, _ = find_header_row(rows, ("mã", "tên"))
        headers = [norm_header(c) for c in rows[h_idx]]
        code_col = pick_col(headers, ("mã số tài khoản", "mã tk", "mã số"))
        name_col = pick_col(headers, ("tên tài khoản", "tên tk"))
        type_col = pick_col(headers, ("thuộc tính",))
        side_col = pick_col(headers, ("bên dư",))
        if code_col is not None:
            for r in rows[h_idx + 1:]:
                def tget(col: Optional[int]) -> object:
                    return r[col] if (col is not None and col < len(r)) else None

                code = clean_code(tget(code_col))
                if not code:
                    continue
                td_codes.add(code)
                td_info[code] = (
                    norm_text(tget(name_col)),
                    norm_text(tget(type_col)),
                    norm_text(tget(side_col)),
                )
        print(f"[INPUT] CoA Tập đoàn (trong file Mapping): sheet='{td_sheet}', {len(td_codes)} TK")

    # Build legacy->current conversion map from Chi_Tiet_Thieu_TK_Bat_Buoc
    conv_map: Dict[str, Tuple[str, str, str, str]] = {}  # raw_code -> (new_code, name, type, side)
    if code_mode == "converted" and DEFAULT_MISSING_MANDATORY_SHEET in mapping_sheets:
        m_rows = mapping_sheets[DEFAULT_MISSING_MANDATORY_SHEET]
        try:
            mh_idx, _ = find_header_row(m_rows, ("mã tk bắt buộc",))
            m_headers = [norm_header(c) for c in m_rows[mh_idx]]
            c_new = pick_col(m_headers, ("mã tk bắt buộc thiếu", "mã tk bắt buộc"))
            c_name = pick_col(m_headers, ("tên tài khoản bắt buộc", "tên tài khoản"))
            c_type = pick_col(m_headers, ("thuộc tính",))
            c_side = pick_col(m_headers, ("bên dư",))
            c_old = pick_col(m_headers, ("mã groupcoa", "tương ứng"))
            if c_new is not None and c_old is not None:
                for r in m_rows[mh_idx + 1:]:
                    def mget(col: Optional[int]) -> object:
                        return r[col] if (col is not None and col < len(r)) else None

                    new_code = clean_code(mget(c_new))
                    old_raw = norm_text(mget(c_old))
                    if not new_code or not old_raw:
                        continue
                    for tok in re.split(r"[,;/]+", old_raw):
                        tok_clean = clean_code(tok)
                        if tok_clean and tok_clean not in conv_map:
                            conv_map[tok_clean] = (
                                new_code,
                                norm_text(mget(c_name)),
                                norm_text(mget(c_type)),
                                norm_text(mget(c_side)),
                            )
        except ValueError:
            pass

    mandatory_accounts: List[MandatoryCoAAccount] = []
    seen_mand = set()
    converted_notes: List[str] = []
    for raw_code, raw_name, raw_type, raw_side in raw_mandatory:
        target_code = raw_code
        target_name = raw_name
        target_type = raw_type
        target_side = raw_side
        conv_from = ""

        if code_mode == "converted":
            if raw_code in conv_map:
                mc_code, mc_name, mc_type, mc_side = conv_map[raw_code]
                if mc_code != raw_code:
                    conv_from = raw_code
                    converted_notes.append(f"{raw_code}->{mc_code}")
                target_code = mc_code
                target_name = mc_name or raw_name
                target_type = mc_type or raw_type
                target_side = mc_side or raw_side
            # Always align name/type/side with live CoA Tập đoàn when present
            if target_code in td_info:
                td_n, td_t, td_s = td_info[target_code]
                target_name = td_n or target_name
                target_type = td_t or target_type
                target_side = td_s or target_side

        if target_type not in VALID_ACCT_TYPES or target_side not in VALID_BALANCE_SIDES:
            raise ValueError(
                f"TK bắt buộc {target_code} có Thuộc tính/Bên Dư không hợp lệ: "
                f"type={target_type!r}, side={target_side!r}"
            )
        if target_code in seen_mand:
            continue
        seen_mand.add(target_code)
        mandatory_accounts.append(
            MandatoryCoAAccount(
                group_coa=target_code,
                raw_code=raw_code,
                account_name=target_name,
                acct_type=target_type,
                balance_side=target_side,
                converted_from=conv_from,
            )
        )

    mandatory_accounts.sort(key=lambda m: m.group_coa)
    if converted_notes:
        print(f"[MANDATORY] Quy đổi mã TK bắt buộc 15.12 -> CoA Tập đoàn: {', '.join(converted_notes)}")
    print(f"[MANDATORY] Sẵn sàng bổ sung {len(mandatory_accounts)} TK bắt buộc (mode={code_mode})")

    if td_codes:
        return td_codes, td_info, mandatory_accounts, f"sheet '{td_sheet}'"
    return ref_codes, td_info, mandatory_accounts, group_coa_path.name if group_coa_path else "none"


def parse_mapping_sheet(sheet_name: str, rows: List[List[object]]) -> Dict[str, List[Tuple[bool, Optional[AccountRow], str]]]:
    """Parse a mapping sheet into unit_code -> list of (is_mapped, AccountRow|None, raw_reason)."""
    h_idx, _ = find_header_row(rows, ("mã đvcs", "mã tk đơn vị"))
    headers = [norm_header(c) for c in rows[h_idx]]

    col_unit = pick_col(headers, ("mã đvcs",))
    col_acct = pick_col(headers, ("mã tk đơn vị",))
    col_name = pick_col(headers, ("tên tk đơn vị",))
    col_type = pick_col(headers, ("thuộc tính",))
    col_side = pick_col(headers, ("bên dư",))
    col_grp = pick_col(headers, ("mã tk tập đoàn (group coa)", "mã tk tập đoàn", "group coa"))

    missing = [
        lbl for lbl, col in [
            ("Mã ĐVCS", col_unit),
            ("Mã TK Đơn vị", col_acct),
            ("Tên TK Đơn vị", col_name),
            ("Thuộc tính", col_type),
            ("Bên Dư", col_side),
            ("Mã TK Tập đoàn", col_grp),
        ] if col is None
    ]
    if missing:
        raise ValueError(f"Sheet '{sheet_name}' thiếu các cột bắt buộc: {missing}")

    grouped: Dict[str, List[Tuple[bool, Optional[AccountRow], str]]] = defaultdict(list)
    for r_idx, row in enumerate(rows[h_idx + 1:], start=h_idx + 2):
        def get(c: int) -> object:
            return row[c] if c < len(row) else None

        unit_code = norm_text(get(col_unit))
        acct_code = clean_code(get(col_acct))
        if not unit_code or not acct_code:
            continue

        acct_name = norm_text(get(col_name))
        acct_type = norm_text(get(col_type))
        bal_side = norm_text(get(col_side))
        grp_coa = clean_code(get(col_grp))

        if not grp_coa:
            grouped[unit_code].append((False, None, f"R{r_idx}: {acct_code} (không map Group CoA)"))
            continue

        item = AccountRow(
            unit_code=unit_code,
            account_code=acct_code,
            account_name=acct_name,
            balance_side=bal_side,
            acct_type=acct_type,
            group_coa=grp_coa,
            source_sheet=sheet_name,
            source_unit=unit_code,
        )
        grouped[unit_code].append((True, item, ""))

    print(f"[INPUT] Mapping sheet '{sheet_name}': {len(grouped)} mã ĐVCS, {sum(len(v) for v in grouped.values()):,} dòng tài khoản")
    return grouped


def build_unit_resolution(
    requested_unit: str,
    matched_units: List[str],
    source_sheet: str,
    raw_entries: List[Tuple[bool, Optional[AccountRow], str]],
    valid_group_codes: set,
    mandatory_accounts: Sequence[MandatoryCoAAccount] = (),
) -> UnitResolution:
    res = UnitResolution(
        requested_unit=requested_unit,
        status="OK",
        source_sheet=source_sheet,
        matched_units=matched_units,
        total_raw_rows=len(raw_entries),
    )

    mapped_rows: List[AccountRow] = []
    for is_mapped, item, _reason in raw_entries:
        if not is_mapped or item is None:
            res.excluded_unmapped += 1
            continue
        if item.balance_side not in VALID_BALANCE_SIDES:
            res.invalid_rows.append(f"{item.account_code}: Bên Dư không hợp lệ ({item.balance_side!r})")
        if item.acct_type not in VALID_ACCT_TYPES:
            res.invalid_rows.append(f"{item.account_code}: Thuộc tính không hợp lệ ({item.acct_type!r})")
        if valid_group_codes and item.group_coa not in valid_group_codes:
            res.not_in_group_coa.append(f"{item.account_code}->{item.group_coa}")
        mapped_rows.append(item)

    if res.invalid_rows:
        res.status = "CONFLICT"
        res.reason = f"Có {len(res.invalid_rows)} dòng sai Bên Dư / Thuộc tính"
        return res

    # Deduplicate by account_code while checking strict mapping consistency
    by_acct: Dict[str, List[AccountRow]] = defaultdict(list)
    order: List[str] = []
    for row in mapped_rows:
        if row.account_code not in by_acct:
            order.append(row.account_code)
        by_acct[row.account_code].append(row)

    mapping_conflicts: List[str] = []
    final_rows: List[AccountRow] = []
    for acct in order:
        entries = by_acct[acct]
        sigs = {(e.group_coa, e.acct_type, e.balance_side) for e in entries}
        if len(sigs) > 1:
            mapping_conflicts.append(f"{acct}: {sorted(sigs)}")
            continue
        if len(entries) > 1:
            res.dedup_removed += len(entries) - 1
            name_counts = Counter(e.account_name for e in entries)
            if len(name_counts) > 1:
                res.name_conflicts.append((acct, list(name_counts.keys())))
            # Pick most frequent name, breaking ties by first occurrence
            best_name = max(entries, key=lambda e: name_counts[e.account_name]).account_name
        else:
            best_name = entries[0].account_name
        first = entries[0]
        final_rows.append(
            AccountRow(
                unit_code=requested_unit,
                account_code=acct,
                account_name=best_name,
                balance_side=first.balance_side,
                acct_type=first.acct_type,
                group_coa=first.group_coa,
                source_sheet=source_sheet,
                source_unit=",".join(matched_units),
            )
        )

    if mapping_conflicts:
        res.status = "CONFLICT"
        res.reason = f"Xung đột mapping khi gộp mã TK trùng: {mapping_conflicts[:5]}"
        return res

    # Append mandatory GroupCoA accounts (Col A = Col J = mandatory GroupCoA code)
    # Skip only if the exact code already exists in Column A to keep Column A unique.
    if mandatory_accounts:
        existing_a = {r.account_code for r in final_rows}
        for m in mandatory_accounts:
            if m.group_coa in existing_a:
                res.mandatory_already_in_a += 1
                continue
            final_rows.append(
                AccountRow(
                    unit_code=requested_unit,
                    account_code=m.group_coa,
                    account_name=m.account_name,
                    balance_side=m.balance_side,
                    acct_type=m.acct_type,
                    group_coa=m.group_coa,
                    source_sheet="GroupCoA (Bắt buộc)",
                    source_unit="GROUP_MANDATORY",
                )
            )
            existing_a.add(m.group_coa)
            res.mandatory_added += 1

    # Always sort TrialBal A -> Z by Column A (Account code: 1*, 2*, 3*, ...)
    final_rows.sort(key=lambda r: r.account_code)

    res.rows = final_rows
    if not final_rows:
        res.status = "SKIPPED"
        res.reason = "Không có dòng tài khoản lá nào đã map Group CoA"
    return res


def resolve_units(
    target_units: Sequence[str],
    mapping_by_sheet: Sequence[Tuple[str, Dict[str, List[Tuple[bool, Optional[AccountRow], str]]]]],
    valid_group_codes: set,
    split_prefix: bool = False,
    mandatory_accounts: Sequence[MandatoryCoAAccount] = (),
) -> List[UnitResolution]:
    results: List[UnitResolution] = []
    for unit in target_units:
        found = False
        # 1. Exact match across sheets in priority order
        for sh_name, sheet_map in mapping_by_sheet:
            if unit in sheet_map:
                results.append(
                    build_unit_resolution(unit, [unit], sh_name, sheet_map[unit], valid_group_codes, mandatory_accounts)
                )
                found = True
                break
        if found:
            continue

        # 2. Sub-unit prefix match (e.g., G3L -> G3L-ICD, G3L-RAY)
        for sh_name, sheet_map in mapping_by_sheet:
            prefix_matches = sorted(k for k in sheet_map if k.startswith(f"{unit}-"))
            if prefix_matches:
                found = True
                if split_prefix:
                    for sub_u in prefix_matches:
                        results.append(
                            build_unit_resolution(sub_u, [sub_u], sh_name, sheet_map[sub_u], valid_group_codes, mandatory_accounts)
                        )
                else:
                    combined: List[Tuple[bool, Optional[AccountRow], str]] = []
                    for sub_u in prefix_matches:
                        combined.extend(sheet_map[sub_u])
                    results.append(
                        build_unit_resolution(unit, prefix_matches, sh_name, combined, valid_group_codes, mandatory_accounts)
                    )
                break
        if found:
            continue

        # 3. Not found — never fabricate!
        results.append(
            UnitResolution(
                requested_unit=unit,
                status="SKIPPED",
                reason=f"Không tìm thấy mã '{unit}' (hoặc '{unit}-*') trong các sheet Mapping",
            )
        )
    return results


def _find_sheet_xml_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
    ns_m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rid = None
    for sh in wb_xml.findall(f".//{{{ns_m}}}sheet"):
        if sh.attrib.get("name") == sheet_name:
            rid = sh.attrib.get(f"{{{ns_r}}}id")
            break
    if not rid:
        raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong template.")

    rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for rel in rels_xml:
        if rel.attrib.get("Id") == rid:
            target = rel.attrib["Target"].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            return target
    raise ValueError(f"Không tìm thấy file XML cho sheet '{sheet_name}' (rId={rid}).")


def _extract_row_styles(row_xml: str) -> Dict[str, str]:
    styles: Dict[str, str] = {}
    for m in re.finditer(r'<c\s+r="([A-Z]+)\d+"([^>]*?)/?>', row_xml):
        col = m.group(1)
        attrs = m.group(2)
        sm = re.search(r'\bs="(\d+)"', attrs)
        if sm:
            styles[col] = sm.group(1)
    return styles


def _build_trialbal_sheet_xml(template_xml: str, rows: Sequence[AccountRow]) -> str:
    """Surgically replace TrialBal dimension, data rows (2..N+1), and autoFilter ref."""
    sd_start = template_xml.find("<sheetData>")
    sd_end = template_xml.find("</sheetData>")
    if sd_start == -1 or sd_end == -1:
        raise ValueError("Template TrialBal XML thiếu thẻ <sheetData>.")

    inner = template_xml[sd_start + len("<sheetData>"):sd_end]
    row_matches = list(re.finditer(r'<row\b[^>]*r="(\d+)"[^>]*>.*?</row>', inner, flags=re.DOTALL))
    if len(row_matches) < 2:
        raise ValueError("Template TrialBal XML phải có tối thiểu dòng tiêu đề (1) và dòng mẫu (2).")

    header_row_xml = row_matches[0].group(0)
    sample_row_xml = row_matches[1].group(0)
    styles = _extract_row_styles(sample_row_xml)

    def s_attr(col: str) -> str:
        sid = styles.get(col)
        return f' s="{sid}"' if sid is not None else ""

    row_xml_parts: List[str] = [header_row_xml]
    for idx, item in enumerate(rows, start=2):
        f_closing = f'IF(G{idx}="Dr",C{idx}+D{idx}-E{idx},C{idx}+E{idx}-D{idx})'
        f_valid = (
            f'IF($A{idx}&lt;&gt;"",IF(OR($H{idx}="A",$H{idx}="L",$H{idx}="E"),&#10;'
            f'IF($G{idx}="Dr",$C{idx}+$D{idx}-$E{idx},&#10;'
            f'IF($G{idx}="Cr",$C{idx}+$E{idx}-$D{idx},"Error"))=F{idx},0=0),"")'
        )
        acct_esc = escape(item.account_code)
        name_esc = escape(item.account_name)
        side_esc = escape(item.balance_side)
        type_esc = escape(item.acct_type)
        grp_esc = escape(item.group_coa)

        row_xml_parts.append(
            f'<row r="{idx}" spans="1:11" x14ac:dyDescent="0.25">'
            f'<c r="A{idx}"{s_attr("A")} t="inlineStr"><is><t xml:space="preserve">{acct_esc}</t></is></c>'
            f'<c r="B{idx}"{s_attr("B")} t="inlineStr"><is><t xml:space="preserve">{name_esc}</t></is></c>'
            f'<c r="C{idx}"{s_attr("C")}><v>0</v></c>'
            f'<c r="D{idx}"{s_attr("D")}><v>0</v></c>'
            f'<c r="E{idx}"{s_attr("E")}><v>0</v></c>'
            f'<c r="F{idx}"{s_attr("F")}><f>{f_closing}</f><v>0</v></c>'
            f'<c r="G{idx}"{s_attr("G")} t="inlineStr"><is><t>{side_esc}</t></is></c>'
            f'<c r="H{idx}"{s_attr("H")} t="inlineStr"><is><t>{type_esc}</t></is></c>'
            f'<c r="I{idx}"{s_attr("I")} t="b"><f>{f_valid}</f><v>1</v></c>'
            f'<c r="J{idx}"{s_attr("J")} t="inlineStr"><is><t>{grp_esc}</t></is></c>'
            f'</row>'
        )

    last_row = max(2, len(rows) + 1)
    new_xml = template_xml[:sd_start + len("<sheetData>")] + "".join(row_xml_parts) + template_xml[sd_end:]
    new_xml = re.sub(r'<dimension\s+ref="[^"]+"\s*/>', f'<dimension ref="A1:K{last_row}"/>', new_xml, count=1)
    new_xml = re.sub(
        r'<autoFilter\b[^>]*>.*?</autoFilter>|<autoFilter\b[^>]*/\s*>',
        f'<autoFilter ref="A1:K{last_row}"/>',
        new_xml,
        count=1,
        flags=re.DOTALL,
    )
    return new_xml


def _set_full_calc_on_load(workbook_xml: str) -> str:
    if "<calcPr" not in workbook_xml:
        return workbook_xml
    if 'fullCalcOnLoad=' in workbook_xml:
        return re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', workbook_xml, count=1)
    return re.sub(r'<calcPr\b([^>]*?)(/?)>', r'<calcPr\1 fullCalcOnLoad="1"\2>', workbook_xml, count=1)


def _strip_calc_chain_from_rels(rels_xml: str) -> str:
    return re.sub(r'<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*/\s*>', "", rels_xml)


def _strip_calc_chain_from_content_types(ct_xml: str) -> str:
    return re.sub(r'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/\s*>', "", ct_xml)


def build_output_filename(template_path: Path, unit_code: str, source_unit_hint: Optional[str] = None) -> str:
    stem = template_path.stem
    safe_unit = re.sub(r'[<>:"/\\|?*]', "_", unit_code.strip())
    if source_unit_hint and f"_{source_unit_hint}_" in stem:
        return stem.replace(f"_{source_unit_hint}_", f"_{safe_unit}_", 1) + template_path.suffix
    m = re.match(r"^(.*?)_([A-Za-z0-9-]+)_(UploadTemplate.*)$", stem, flags=re.IGNORECASE)
    if m:
        return f"{m.group(1)}_{safe_unit}_{m.group(3)}{template_path.suffix}"
    return f"{stem}_{safe_unit}{template_path.suffix}"


def write_unit_template(template_path: Path, output_path: Path, rows: Sequence[AccountRow], sheet_name: str = DEFAULT_TEMPLATE_SHEET) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_path, "r") as zin:
        target_xml_path = _find_sheet_xml_path(zin, sheet_name)
        new_sheet_xml = _build_trialbal_sheet_xml(zin.read(target_xml_path).decode("utf-8"), rows).encode("utf-8")

        with zipfile.ZipFile(output_path, "w") as zout:
            for info in zin.infolist():
                if info.filename == "xl/calcChain.xml":
                    continue
                data = zin.read(info.filename)
                if info.filename == target_xml_path:
                    data = new_sheet_xml
                elif info.filename == "xl/workbook.xml":
                    data = _set_full_calc_on_load(data.decode("utf-8")).encode("utf-8")
                elif info.filename == "xl/_rels/workbook.xml.rels":
                    data = _strip_calc_chain_from_rels(data.decode("utf-8")).encode("utf-8")
                elif info.filename == "[Content_Types].xml":
                    data = _strip_calc_chain_from_content_types(data.decode("utf-8")).encode("utf-8")
                zout.writestr(info, data)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Prepare CFS Excel Upload Templates from GroupCoA & Mapping workbooks.")
    parser.add_argument("--base-dir", type=Path, help="Folder containing the 4 input Excel files (optional convenience).")
    parser.add_argument("--group-coa", type=Path, help="Path to GroupCoA Excel file.")
    parser.add_argument("--mapping", type=Path, help="Path to Mapping GroupCoA vs SubsidiariesCoA Excel file.")
    parser.add_argument("--unit-list", type=Path, help="Path to Excel file listing target units.")
    parser.add_argument("--template", type=Path, help="Path to base Upload Template Excel file (never modified).")
    parser.add_argument("--output-dir", type=Path, help="Output folder for generated Excel templates (default: <base-dir>/Output).")
    parser.add_argument("--template-sheet", default=DEFAULT_TEMPLATE_SHEET, help="Target sheet inside template (default: TrialBal).")
    parser.add_argument("--template-unit-code", default="G3A", help="Unit code token in template filename to replace (default: G3A).")
    parser.add_argument("--units", nargs="*", help="Optional override list of unit codes to generate.")
    parser.add_argument("--split-prefix", action="store_true", help="Split sub-unit prefix matches (e.g., G3L-ICD, G3L-RAY) into separate files.")
    parser.add_argument("--no-mandatory-coa", action="store_true", help="Disable appending mandatory GroupCoA accounts to TrialBal.")
    parser.add_argument(
        "--mandatory-code-mode",
        choices=("converted", "raw"),
        default="converted",
        help="Use converted CoA Tập đoàn codes (default) or raw GroupCoA codes for mandatory accounts.",
    )
    return parser.parse_args()


def auto_discover_input(base_dir: Path, keyword_sets: Sequence[Sequence[str]], exclude_keywords: Sequence[str] = ()) -> Optional[Path]:
    candidates = [p for p in base_dir.iterdir() if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$")]
    for kws in keyword_sets:
        for p in sorted(candidates):
            low = p.name.lower()
            if all(k in low for k in kws) and not any(ex in low for ex in exclude_keywords):
                return p
    return None


def main() -> int:
    args = parse_args()
    base_dir = args.base_dir or (args.template.parent if args.template else None)

    group_coa_path = args.group_coa
    mapping_path = args.mapping
    unit_list_path = args.unit_list
    template_path = args.template

    if base_dir and base_dir.exists():
        if not group_coa_path:
            group_coa_path = auto_discover_input(base_dir, [("groupcoa",), ("group_coa",)])
        if not mapping_path:
            mapping_path = auto_discover_input(base_dir, [("mapping",)])
        if not unit_list_path:
            unit_list_path = auto_discover_input(base_dir, [("danh sách",), ("danh sach",), ("template upload",)])
        if not template_path:
            template_path = auto_discover_input(base_dir, [("uploadtemplate",), ("upload_template",)])

    missing_files = [
        (label, p) for label, p in [
            ("GroupCoA", group_coa_path),
            ("Mapping", mapping_path),
            ("Unit List", unit_list_path),
            ("Template", template_path),
        ] if p is None or not p.exists()
    ]
    if missing_files:
        print("[ERROR] Thiếu file Excel đầu vào bắt buộc (SKIP thực thi):")
        for label, p in missing_files:
            print(f"  - {label}: {p}")
        return 1

    output_dir = args.output_dir or (base_dir / "Output" if base_dir else template_path.parent / "Output")

    # Prevent accidental overwrite of the base template file
    if output_dir.resolve() == template_path.parent.resolve():
        print("[ERROR] Thư mục Output không được trùng với thư mục chứa file Template gốc (tránh ghi đè Template).")
        return 1

    template_hash_before = sha256_file(template_path)
    print("=" * 80)
    print("CHUẨN BỊ TEMPLATE UPLOAD EXCEL CHO CFS")
    print("=" * 80)
    print(f"[TEMPLATE] {template_path.name} (SHA256={template_hash_before[:16]}...)")
    print(f"[OUTPUT]   {output_dir}")

    # Load target units
    target_units = list(args.units) if args.units else load_target_units(unit_list_path)
    print(f"[UNITS]    Cần xử lý {len(target_units)} đơn vị: {target_units}")

    # Load mapping workbook
    wanted_mapping_sheets = list(DEFAULT_SUBSIDIARY_SHEETS) + list(DEFAULT_GROUP_COA_SHEETS) + [DEFAULT_MISSING_MANDATORY_SHEET]
    mapping_sheets, mapping_mode = read_excel_sheets(mapping_path, wanted_sheets=wanted_mapping_sheets)
    print(f"[INPUT] Mapping: {mapping_path.name} (mode={mapping_mode}, loaded={list(mapping_sheets.keys())})")

    valid_group_codes, _td_info, mandatory_accounts, val_src = load_group_coa_details(
        group_coa_path, mapping_sheets, code_mode=args.mandatory_code_mode
    )
    if args.no_mandatory_coa:
        mandatory_accounts = []
        print("[MANDATORY] Đã tắt bổ sung TK bắt buộc (--no-mandatory-coa)")
    print(f"[VALIDATION] Kiểm tra mã TK Tập đoàn theo {val_src} ({len(valid_group_codes)} TK)")

    mapping_by_sheet: List[Tuple[str, Dict[str, List[Tuple[bool, Optional[AccountRow], str]]]]] = []
    for sh_name in DEFAULT_SUBSIDIARY_SHEETS:
        if sh_name in mapping_sheets:
            mapping_by_sheet.append((sh_name, parse_mapping_sheet(sh_name, mapping_sheets[sh_name])))
    if not mapping_by_sheet:
        print(f"[ERROR] Không tìm thấy sheet {DEFAULT_SUBSIDIARY_SHEETS} trong file Mapping.")
        return 1

    resolutions = resolve_units(
        target_units,
        mapping_by_sheet,
        valid_group_codes,
        split_prefix=args.split_prefix,
        mandatory_accounts=mandatory_accounts,
    )

    print("\n" + "=" * 80)
    print("KẾT QUẢ TẠO FILE UPLOAD TEMPLATE")
    print("=" * 80)
    ok_count = 0
    skip_count = 0
    conflict_count = 0
    for res in resolutions:
        if res.status != "OK":
            if res.status == "SKIPPED":
                skip_count += 1
            else:
                conflict_count += 1
            print(f"  [{res.status:8s}] {res.requested_unit:8s} -> {res.reason}")
            continue

        out_name = build_output_filename(template_path, res.requested_unit, args.template_unit_code)
        out_path = output_dir / out_name
        if out_path.resolve() == template_path.resolve():
            raise RuntimeError(f"Từ chối ghi đè file template gốc: {out_path}")

        write_unit_template(template_path, out_path, res.rows, sheet_name=args.template_sheet)
        res.output_path = out_path
        ok_count += 1

        notes: List[str] = []
        if res.mandatory_added or res.mandatory_already_in_a:
            notes.append(f"+{res.mandatory_added} TK bắt buộc")
        if res.matched_units != [res.requested_unit]:
            notes.append(f"gộp từ {res.matched_units}")
        if res.excluded_unmapped:
            notes.append(f"loại {res.excluded_unmapped} TK mẹ/chưa map")
        if res.dedup_removed:
            notes.append(f"khử {res.dedup_removed} dòng trùng mã TK")
        if res.name_conflicts:
            notes.append(f"{len(res.name_conflicts)} TK khác tên (giữ tên phổ biến nhất)")
        if res.not_in_group_coa:
            notes.append(f"CẢNH BÁO {len(res.not_in_group_coa)} TK không có trong {val_src}")

        note_str = f" | {'; '.join(notes)}" if notes else ""
        print(
            f"  [OK      ] {res.requested_unit:8s} -> {out_name} "
            f"| {len(res.rows):4d} TK ({res.source_sheet}){note_str}"
        )

    template_hash_after = sha256_file(template_path)
    if template_hash_before != template_hash_after:
        raise RuntimeError("PHÁT HIỆN FILE TEMPLATE GỐC BỊ THAY ĐỔI!")

    print("\n" + "=" * 80)
    print(f"TỔNG KẾT: Thành công={ok_count} | Bỏ qua (SKIP)={skip_count} | Xung đột={conflict_count}")
    print(f"XÁC MINH TEMPLATE GỐC: KHÔNG THAY ĐỔI (SHA256 khớp 100%: {template_hash_after[:16]}...)")
    print("=" * 80)
    return 0 if conflict_count == 0 else 2


if __name__ == "__main__":
    sys.exit(main())
