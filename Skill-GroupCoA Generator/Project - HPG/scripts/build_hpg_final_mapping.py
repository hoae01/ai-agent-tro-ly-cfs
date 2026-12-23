# -*- coding: utf-8 -*-
"""
build_hpg_final_mapping.py
Thực hiện ánh xạ (Mapping) hệ thống tài khoản từ:
  - GroupCoA_HPG 15.12.26 (Final).xlsx (452 tài khoản)
  - Toàn bộ danh mục TKKT trong folder Input/Danh muc TKKT (33 Công ty Con + 21 Công ty Liên kết B00)
Xuất ra 1 file Excel duy nhất với 2 sheet dữ liệu tách riêng biệt:
  - Mapping_Cong_Ty_Con
  - Mapping_Cong_Ty_Lien_Ket
kèm sheet Summary tổng hợp.
"""

import io
import os
import re
import time
import unicodedata
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
HPG_DIR = os.path.abspath(os.path.join(SCRIPT_DIR, ".."))
GROUP_COA_PATH = os.path.join(HPG_DIR, "Input", "GroupCoA_HPG 15.12.26 (Final).xlsx")
FOLDER_SUBS = os.path.join(HPG_DIR, "Input", "Danh muc TKKT")
OUT_FILE = os.path.join(HPG_DIR, "Output", "Mapping_GroupCoA_HPG_Final_15.12.26.xlsx")

# Pre-converted legacy BIFF .xls copies (Excel COM -> .xlsx) fallback dir
CONV_DIR = r"C:\Users\PC\.gemini\antigravity\brain\6326b26b-39f1-4d65-98cf-13914b00bdfc\scratch\xls_conv"


# Clean standard TCVN3 (ABC) -> Unicode mapping (1-to-1 CP1252 codes, no collisions)
TCVN3_MAP = {
    "\xa1": "Ă", "\xa2": "Â", "\xa3": "Ê", "\xa4": "Ô", "\xa5": "Ơ", "\xa6": "Ư", "\xa7": "Đ",
    "\xa8": "ă", "\xa9": "â", "\xaa": "ê", "\xab": "ô", "\xac": "ơ", "\xad": "ư", "\xae": "đ",
    "\xb5": "à", "\xb6": "ả", "\xb7": "ã", "\xb8": "á", "\xb9": "ạ",
    "\xbb": "ằ", "\xbc": "ẳ", "\xbd": "ẵ", "\xbe": "ắ", "\xc6": "ặ",
    "\xc7": "ầ", "\xc8": "ẩ", "\xc9": "ẫ", "\xca": "ấ", "\xcb": "ậ",
    "\xcc": "è", "\xcd": "ẻ", "\xce": "ẽ", "\xcf": "ẹ", "\xd0": "é",
    "\xd2": "ề", "\xd3": "ể", "\xd4": "ễ", "\xd5": "ế", "\xd6": "ệ",
    "\xd7": "ì", "\xd8": "ỉ", "\xdc": "ĩ", "\xdd": "í", "\xde": "ị",
    "\xdf": "ò", "\xe1": "ỏ", "\xe2": "õ", "\xe3": "ó", "\xe4": "ọ",
    "\xe5": "ồ", "\xe6": "ổ", "\xe7": "ỗ", "\xe8": "ố", "\xe9": "ộ",
    "\xea": "ờ", "\xeb": "ở", "\xec": "ỡ", "\xed": "ớ", "\xee": "ợ",
    "\xef": "ù", "\xf1": "ủ", "\xf2": "ũ", "\xf3": "ú", "\xf4": "ụ",
    "\xf5": "ừ", "\xf6": "ử", "\xf7": "ữ", "\xf8": "ứ", "\xf9": "ự",
    "\xfa": "ỳ", "\xfb": "ỷ", "\xfc": "ỹ", "\xfd": "ý", "\xfe": "ỵ",
}


def decode_tcvn3(s):
    if not isinstance(s, str):
        return "" if s is None else str(s)
    return "".join(TCVN3_MAP.get(c, c) for c in s).strip()


def remove_accents(s):
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.replace("đ", "d").replace("Đ", "D").lower().strip()


def load_workbook_any(fpath):
    with open(fpath, "rb") as f:
        data = f.read()
    if data.startswith(b"PK\x03\x04"):
        return openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    # Fallback to pre-converted .xlsx or COM conversion
    base = os.path.basename(fpath) + "x"
    conv_path = os.path.join(CONV_DIR, base)
    if os.path.exists(conv_path):
        return openpyxl.load_workbook(conv_path, data_only=True)
    import win32com.client
    os.makedirs(CONV_DIR, exist_ok=True)
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb_c = excel.Workbooks.Open(fpath, ReadOnly=True)
        wb_c.SaveAs(conv_path, FileFormat=51)
        wb_c.Close(False)
    finally:
        excel.Quit()
    return openpyxl.load_workbook(conv_path, data_only=True)


# ─────────────────────────────────────────────────────────────────────────────
# 1. LOAD GROUP COA FINAL (452 ACCOUNTS)
# ─────────────────────────────────────────────────────────────────────────────
wb_group = openpyxl.load_workbook(GROUP_COA_PATH, data_only=True)
ws_g = wb_group["GroupCoA_HPG"]
group_accounts = {}
for r in list(ws_g.iter_rows(values_only=True))[1:]:
    code = str(r[0] or "").strip()
    if not code:
        continue
    name = str(r[1] or "").strip().replace("\u200b", "")
    loai = str(r[2] or "").strip()
    tt = str(r[3] or "").strip()
    ben_du = str(r[4] or "").strip()
    ky_han = "Ngắn hạn" if "ngắn hạn" in name.lower() else ("Dài hạn" if "dài hạn" in name.lower() else "")
    group_accounts[code] = {
        "code": code,
        "name": name,
        "loai": loai,
        "tt": tt,
        "ben_du": ben_du,
        "ky_han": ky_han,
    }

by_p4 = defaultdict(list)
by_p3 = defaultdict(list)
by_p2 = defaultdict(list)
for c, acc in group_accounts.items():
    by_p4[c[:4]].append(acc)
    by_p3[c[:3]].append(acc)
    by_p2[c[:2]].append(acc)

print(f"Loaded {len(group_accounts)} accounts from GroupCoA_HPG 15.12.26 (Final).xlsx")


def pick(code, note):
    if code not in group_accounts:
        raise KeyError(f"Target GroupCoA code {code} does not exist in Final 452!")
    return group_accounts[code], note


# ─────────────────────────────────────────────────────────────────────────────
# 2. SEMANTIC MAPPING ENGINE TAILORED TO GROUPCOA FINAL (452 ACCOUNTS)
# ─────────────────────────────────────────────────────────────────────────────
def map_leaf_account(sub_code, sub_name, book_code):
    clean_n = re.sub(r"\s+", " ", remove_accents(sub_name))
    digits = "".join(c for c in sub_code if c.isdigit())
    if not digits:
        digits = "999"

    is_dh = any(w in clean_n for w in ["dai han", "tren 12 thang", "> 12 thang", ">12 thang", "> 1 nam", "tren 1 nam"])
    is_nh = any(w in clean_n for w in ["ngan han", "duoi 12 thang", "<= 12 thang", "<=12 thang", "khong qua 12 thang"])
    is_fx = any(w in clean_n for w in ["ngoai te", "usd", "eur", "jpy", "gbp", "aud", "sgd", "cny", "krw"])

    # Exact 8-digit code match (only if compatible in term & FX)
    if sub_code in group_accounts:
        g = group_accounts[sub_code]
        g_clean = remove_accents(g["name"])
        conflict = (
            (is_dh and "ngan han" in g_clean)
            or (is_nh and "dai han" in g_clean)
            or (is_fx and "vnd" in g_clean and "ngoai te" not in g_clean)
        )
        if not conflict:
            return g, "100% (Trùng mã & nội dung)"

    # ── A. TECHNICAL / OFF-BALANCE SHEET / CLOSING ACCOUNTS ──
    if digits.startswith("9999") or any(w in clean_n for w in ["do so du dau ky", "so du dau ky"]):
        return None, "Không map (TK kỹ thuật đổ số dư đầu kỳ - GroupCoA Final không có)"
    if digits[:3] in ("990", "991", "992", "993", "994"):
        return None, "Không map (TK thống kê quản trị ngoài bảng - GroupCoA Final không có)"
    if digits.startswith("911"):
        return pick("42120010", "85% (TK kết chuyển KQKD 911 -> 42120010; GroupCoA Final không có 911)")

    # ── B. LEGACY / SPECIAL REGIME TRANSITIONS ──
    if sub_code == "1001" or (digits.startswith("100") and "phai thu" in clean_n):
        return pick("13110010", "95% (Khớp bản chất phải thu KH)")
    if digits.startswith("129"):
        return pick("22910011", "95% (Chuyển đổi TT: 129 -> 22910011)")
    if digits.startswith("139"):
        if is_dh:
            return pick("22930020", "95% (Chuyển đổi TT: 139 dài hạn -> 22930020)")
        if "khac" in clean_n:
            return pick("22938110", "95% (Chuyển đổi TT: 139 phải thu khác -> 22938110)")
        if "cho vay" in clean_n:
            return pick("22930310", "95% (Chuyển đổi TT: 139 cho vay -> 22930310)")
        return pick("22930010", "95% (Chuyển đổi TT: 139 -> 22930010)")
    if digits.startswith("142"):
        if any(w in clean_n for w in ["cong cu", "dung cu", "ccdc"]):
            return pick("24210010", "95% (Chuyển đổi TT: 142 CCDC -> 24210010)")
        if "bao hiem" in clean_n:
            return pick("24210020", "95% (Chuyển đổi TT: 142 bảo hiểm -> 24210020)")
        if any(w in clean_n for w in ["sua chua", "bao duong"]):
            return pick("24210030", "95% (Chuyển đổi TT: 142 sửa chữa -> 24210030)")
        if "thue" in clean_n:
            return pick("24210040", "95% (Chuyển đổi TT: 142 thuê -> 24210040)")
        return pick("24210099", "95% (Chuyển đổi TT: 142 -> 24210099)")
    if digits.startswith("144"):
        return pick("24410010", "98% (Chuyển đổi TT: 144 -> 24410010)")
    if digits.startswith("159"):
        if "di tren duong" in clean_n or "dang di duong" in clean_n:
            return pick("22940151", "95% (Chuyển đổi TT: 159 -> 22940151)")
        if any(w in clean_n for w in ["nvl", "nguyen vat lieu", "than", "quang", "vat tu"]):
            return pick("22940152", "95% (Chuyển đổi TT: 159 NVL -> 22940152)")
        if any(w in clean_n for w in ["ccdc", "cong cu"]):
            return pick("22940153", "95% (Chuyển đổi TT: 159 CCDC -> 22940153)")
        if "do dang" in clean_n:
            return pick("22940154", "95% (Chuyển đổi TT: 159 dở dang -> 22940154)")
        if any(w in clean_n for w in ["thanh pham", "coke"]):
            return pick("22940155", "95% (Chuyển đổi TT: 159 thành phẩm -> 22940155)")
        if "gui ban" in clean_n:
            return pick("22940157", "95% (Chuyển đổi TT: 159 gửi bán -> 22940157)")
        return pick("22940156", "95% (Chuyển đổi TT: 159 -> 22940156)")
    if digits.startswith("161"):
        return pick("24210099", "85% (TK 161 Chi sự nghiệp cũ -> 24210099; GroupCoA Final chỉ có 461)")
    if digits.startswith("219"):
        return pick("24110010", "90% (TK kỹ thuật TSCĐ SAP 219 -> 24110010)")
    if digits.startswith("223"):
        return pick("22210010", "98% (Chuyển đổi TT: 223 -> 22210010)")
    if digits.startswith("311"):
        if any(w in clean_n for w in ["ca nhan", "doi tuong khac", "noi bo", "cong ty", "tap doan", "vay khac"]):
            return pick("34110020", "98% (Chuyển đổi TT: 311 đối tượng khác -> 34110020)")
        return pick("34110010", "98% (Chuyển đổi TT: 311 vay ngân hàng -> 34110010)")
    if digits.startswith("314"):
        if any(w in clean_n for w in ["doi tuong khac", "ca nhan", "noi bo", "cong ty"]):
            return pick("34110020", "88% (314 Vay dài hạn -> 34110020; GroupCoA Final chưa tách 3412)")
        return pick("34110010", "88% (314 Vay dài hạn -> 34110010; GroupCoA Final chưa tách 3412)")
    if digits.startswith("315"):
        is_bank = any(w in clean_n for w in [
            "ngan hang", "nh ", "bidv", "vcb", "vietcombank", "vietin", "tctd", "vdb",
            "hsbc", "anz", "tech", "acb", "mb", "shb", "vpbank", "vib", "msb",
            "sacom", "exim", "seabank", "ocb", "agri", "woori", "shinhan", "citi", "standard"
        ])
        if "thue tai chinh" in clean_n:
            return pick("34130112" if is_fx else "34130111", "98% (Chuyển đổi TT: 315 thuê TC -> 3413)")
        if is_bank and not any(w in clean_n for w in ["ca nhan", "cong ty", "noi bo", "tap doan", "doi tuong khac"]):
            return pick("34110110", "98% (Chuyển đổi TT: 315 ngân hàng -> 34110110)")
        return pick("34110120", "98% (Chuyển đổi TT: 315 đối tượng khác -> 34110120)")
    if digits.startswith("356"):
        return pick("35310020" if "tscd" in clean_n or "tai san" in clean_n else "35310010",
                    "85% (Quỹ PT KHCN 356 -> 3531; GroupCoA Final chưa có đầu 356)")
    if digits.startswith("415") or digits.startswith("417"):
        return pick("41810010", "92% (Quỹ cũ 415/417 -> 41810010 Các quỹ khác thuộc VCSH)")
    if digits.startswith("431"):
        return pick("35310020" if "tscd" in clean_n or "tai san" in clean_n else "35310010",
                    "98% (Chuyển đổi TT: 431 -> 3531)")
    if digits.startswith("512"):
        if "dich vu" in clean_n:
            return pick("51110020", "95% (Chuyển đổi TT: 512 dịch vụ -> 51110020)")
        return pick("51110010", "95% (Chuyển đổi TT: 512 -> 51110010)")
    if digits.startswith("531"):
        return pick("52110030", "98% (Chuyển đổi TT: 531 Hàng bán bị trả lại -> 52110030)")
    if digits.startswith("532"):
        return pick("52110020", "98% (Chuyển đổi TT: 532 Giảm giá hàng bán -> 52110020)")
    if digits.startswith("611"):
        if "hang hoa" in clean_n:
            return pick("15610010", "88% (TK KKĐK 6112 Mua hàng hóa -> 15610010)")
        return pick("15210011", "88% (TK KKĐK 6111 Mua NVL -> 15210011)")
    if digits.startswith("631"):
        return pick("15410010", "88% (TK KKĐK 631 Giá thành SX -> 15410010)")
    if digits.startswith("721"):
        return pick("71180010", "95% (Chuyển đổi TT: 721 -> 71180010)")
    if digits.startswith("827"):
        return pick("24220040", "90% (Mã đặc thù 827 Đền bù GPMB -> 24220040 CP giải phóng mặt bằng)")
    if digits.startswith("881"):
        return pick("81180010", "95% (Chuyển đổi TT: 881 -> 81180010)")

    # ── C. CLASS-BY-CLASS SEMANTIC RULES FOR FINAL 452 GROUPCOA ──
    # 111 / 112 / 113
    if digits.startswith("111"):
        if "vang" in clean_n or "bac" in clean_n or "da quy" in clean_n or digits.startswith("1113"):
            return pick("11130010", "95% (Khớp bản chất)")
        if is_fx or digits.startswith("1112"):
            return pick("11120000", "95% (Khớp bản chất ngoại tệ)")
        return pick("11110010", "95% (Khớp bản chất VND)")
    if digits.startswith("112"):
        if "chung khoan" in clean_n or digits.startswith("1124"):
            return pick("11240010", "95% (Khớp bản chất)")
        if "vang" in clean_n or digits.startswith("1123"):
            return pick("11230010", "95% (Khớp bản chất)")
        if is_fx or digits.startswith("1122"):
            return pick("11220000", "95% (Khớp bản chất ngoại tệ)")
        return pick("11210010", "95% (Khớp bản chất VND)")
    if digits.startswith("113"):
        if is_fx or digits.startswith("1132"):
            return pick("11320000", "95% (Khớp bản chất ngoại tệ)")
        return pick("11310010", "95% (Khớp bản chất VND)")

    # 121
    if digits.startswith("121"):
        if "trai phieu" in clean_n or "tin phieu" in clean_n or "ky phieu" in clean_n or digits.startswith("1212"):
            return pick("12110020", "95% (Khớp bản chất)")
        if "khac" in clean_n or digits.startswith("1218"):
            return pick("12110030", "95% (Khớp bản chất)")
        return pick("12110010", "95% (Khớp bản chất)")

    # 128
    if digits.startswith("128"):
        if "lai" in clean_n or "du thu" in clean_n or digits.startswith("1284"):
            if "tuong duong tien" in clean_n or "<= 3 thang" in clean_n or "duoi 3 thang" in clean_n or "<=3 thang" in clean_n:
                return pick("12840010", "95% (Khớp bản chất & kỳ hạn)")
            if is_dh:
                return pick("12840030", "95% (Khớp bản chất & kỳ hạn)")
            return pick("12840020", "95% (Khớp bản chất & kỳ hạn)")
        if "trai phieu" in clean_n or digits.startswith("1282"):
            return pick("12820020" if is_dh else "12820010", "95% (Khớp bản chất & kỳ hạn)")
        if "cho vay" in clean_n or digits.startswith("1283"):
            return pick("12830020" if is_dh else "12830010", "95% (Khớp bản chất & kỳ hạn)")
        if "khac" in clean_n or digits.startswith("1288"):
            return pick("12880020" if is_dh else "12880010", "95% (Khớp bản chất & kỳ hạn)")
        # 1281 Tiền gửi có kỳ hạn
        if is_dh:
            return pick("12810030", "95% (Tiền gửi > 12 tháng)")
        if any(w in clean_n for w in ["<= 3 thang", "duoi 3 thang", "khong qua 3 thang", "<=3 thang", "tuong duong tien"]):
            return pick("12810010", "95% (Tiền gửi <= 3 tháng)")
        if any(w in clean_n for w in ["3 thang", "12 thang"]) or digits.startswith("12812"):
            return pick("12810020", "95% (Tiền gửi >3th và <=12th)")
        return pick("12810010", "90% (Khớp nhóm 1281)")

    # 131
    if digits.startswith("131"):
        is_adv = any(w in clean_n for w in ["tra truoc", "ung truoc", "dat coc", "tien coc", "theo tien do"]) or digits.startswith("1312")
        is_tl = "thanh ly" in clean_n or "tscd" in clean_n
        if is_adv:
            if is_dh:
                return pick("13120021" if is_tl else "13120020", "95% (Người mua trả trước DH)")
            return pick("13120011" if is_tl else "13120010", "95% (Người mua trả trước NH)")
        if is_dh:
            return pick("13110021" if is_tl else "13110020", "95% (Phải thu KH DH)")
        return pick("13110011" if is_tl else "13110010", "95% (Phải thu KH NH)")

    # 133
    if digits.startswith("133"):
        if "nhap khau" in clean_n:
            return pick("13310020", "95% (Thuế GTGT NK)")
        if "nha thau" in clean_n:
            return pick("13310060", "95% (Thuế GTGT nhà thầu)")
        if "nop thua" in clean_n:
            if "tndn" in clean_n or "thu nhap doanh nghiep" in clean_n:
                return pick("13340090", "95% (Thuế TNDN nộp thừa)")
            if "tncn" in clean_n or "ca nhan" in clean_n:
                return pick("13350090", "95% (Thuế TNCN nộp thừa)")
            if "xuat" in clean_n or "nhap khau" in clean_n:
                return pick("13360090", "95% (Thuế XNK nộp thừa)")
            if "dat" in clean_n:
                return pick("13370090", "95% (Thuế đất nộp thừa)")
            return pick("13380090", "95% (Thuế nộp thừa khác)")
        return pick("13310010", "95% (Thuế GTGT được khấu trừ)")

    # 136
    if digits.startswith("136"):
        if "von kinh doanh" in clean_n or digits.startswith("1361"):
            return pick("13610010", "95% (Vốn kinh doanh nội bộ)")
        if "ty gia" in clean_n or digits.startswith("1362"):
            return pick("13620010", "95% (CLTG nội bộ)")
        if "lai vay" in clean_n or "von hoa" in clean_n or digits.startswith("1363"):
            return pick("13630020" if is_dh else "13630010", "95% (Lãi vay vốn hóa nội bộ)")
        if "loi nhuan" in clean_n or "co tuc" in clean_n:
            return pick("13651010", "95% (Lợi nhuận được chia nội bộ)")
        return pick("13680020" if is_dh else "13680010", "95% (Phải thu nội bộ)")

    # 138
    if digits.startswith("138"):
        if "thieu" in clean_n or digits.startswith("1381"):
            if "hang thieu" in clean_n and "cho xu ly" not in clean_n:
                return pick("13820002", "95% (Phải thu hàng thiếu)")
            if "tien" in clean_n:
                return pick("13810011", "95% (TS thiếu - Tiền)")
            if "ton kho" in clean_n or "hang hoa" in clean_n or "vat tu" in clean_n or "htk" in clean_n:
                return pick("13810012", "95% (TS thiếu - HTK)")
            if "tscd" in clean_n or "tai san co dinh" in clean_n:
                return pick("13810013", "95% (TS thiếu - TSCĐ)")
            return pick("13810018", "95% (TS thiếu - Khác)")
        if "co phan hoa" in clean_n or digits.startswith("1385"):
            return pick("13850012" if is_dh else "13850011", "95% (Cổ phần hóa)")
        if "co tuc" in clean_n or "loi nhuan duoc chia" in clean_n:
            return pick("13880019" if is_dh else "13880011", "95% (Cổ tức/LN được chia)")
        if any(w in clean_n for w in ["lai tien gui", "lai cho vay", "du thu lai"]):
            return pick("12840030" if is_dh else "12840020", "95% (Dự thu lãi chuyển sang 1284)")
        if any(w in clean_n for w in ["nguoi lao dong", "nhan vien", "tam ung", "cbcnv"]):
            return pick("13880021" if is_dh else "13880016", "95% (Phải thu NLĐ)")
        if any(w in clean_n for w in ["cho muon", "hang muon", "vay muon"]):
            return pick("13880022" if is_dh else "13880002", "95% (Cho mượn)")
        if "gia cong" in clean_n:
            return pick("13880023" if is_dh else "13820003", "95% (Vật tư gia công)")
        if "giai phong mat bang" in clean_n or "den bu" in clean_n or "gpmb" in clean_n:
            return pick("13880050", "95% (Đền bù GPMB)")
        if "bcc" in clean_n or "hop tac kinh doanh" in clean_n:
            return pick("13889020" if is_dh else "13889010", "95% (Hợp đồng BCC)")
        if any(w in clean_n for w in ["bhxh", "bhyt", "bhtn", "kpcd", "bao hiem", "kinh phi cong doan"]):
            return pick("13880004", "95% (BHXH/BHYT/KPCĐ)")
        if "cho hoan" in clean_n or "thue gtgt" in clean_n:
            return pick("13820001", "95% (Thuế chờ hoàn)")
        if "hoan doi" in clean_n:
            return pick("13820004", "95% (Hoán đổi hàng hóa)")
        if "thu ho" in clean_n or "chi ho" in clean_n:
            return pick("13880001", "95% (Thu hộ/Chi hộ)")
        if "thanh ly" in clean_n and is_dh:
            return pick("13880031", "95% (Thanh lý TSCĐ dài hạn)")
        if is_dh:
            return pick("13880030" if "sxkd" in clean_n else "13880020", "95% (Phải thu dài hạn khác)")
        return pick("13881011", "90% (Phải thu ngắn hạn khác)")

    # 141
    if digits.startswith("141"):
        return pick("14110020" if is_dh else "14110010", "95% (Tạm ứng)")

    # 152
    if digits.startswith("152"):
        if "nhien lieu" in clean_n or "xang" in clean_n or "dau" in clean_n or "than" in clean_n:
            return pick("15210013", "95% (NVL: Nhiên liệu)")
        if "phu tung" in clean_n or "thay the" in clean_n:
            return pick("15210014", "95% (Vật tư, phụ tùng thay thế)")
        if "xdcb" in clean_n or "xay dung" in clean_n:
            return pick("15210015", "95% (Vật liệu XDCB)")
        if "phe lieu" in clean_n or "khac" in clean_n:
            return pick("15210016", "95% (Vật liệu, phế liệu khác)")
        if "phu" in clean_n:
            return pick("15210012", "95% (NVL phụ)")
        return pick("15210011", "95% (NVL chính)")

    # 153
    if digits.startswith("153"):
        if "bao bi" in clean_n or digits.startswith("1532"):
            return pick("15320010", "95% (Bao bì luân chuyển)")
        if "cho thue" in clean_n or digits.startswith("1533"):
            return pick("15330010", "95% (Đồ dùng cho thuê)")
        if "phu tung" in clean_n or "thay the" in clean_n or digits.startswith("1534"):
            return pick("15340020" if is_dh else "15340010", "95% (Thiết bị phụ tùng thay thế)")
        return pick("15310010", "95% (CCDC)")

    # 154
    if digits.startswith("154"):
        if "lai vay" in clean_n or "von hoa" in clean_n:
            return pick("15428002" if is_dh else "15411002", "95% (CPSXKD DD - Lãi vay vốn hóa)")
        if is_dh:
            return pick("15421001", "95% (CPSXKD DD dài hạn)")
        return pick("15411001" if "sxkd" in clean_n else "15410010", "95% (CPSXKD DD ngắn hạn)")

    # 214 (Hao mòn lũy kế)
    if digits.startswith("214"):
        if "bds" in clean_n or "bat dong san" in clean_n or digits.startswith("2147"):
            if "dat" in clean_n:
                return pick("21471010", "95% (HMLK BĐSĐT - Quyền SDĐ)")
            if "ha tang" in clean_n or "csht" in clean_n:
                return pick("21472010", "95% (HMLK BĐSĐT - CSHT)")
            return pick("21473010", "95% (HMLK BĐSĐT - Nhà cửa)")
        if "vo hinh" in clean_n or digits.startswith("2143"):
            if "dat" in clean_n:
                return pick("21431010", "95% (HMLK TSCĐVH - Quyền SDĐ)")
            if "phat hanh" in clean_n:
                return pick("21432010", "95% (HMLK TSCĐVH - Quyền phát hành)")
            if "ban quyen" in clean_n or "sang che" in clean_n:
                return pick("21433010", "95% (HMLK TSCĐVH - Bản quyền)")
            if "nhan hieu" in clean_n or "thuong mai" in clean_n:
                return pick("21434010", "95% (HMLK TSCĐVH - Nhãn hiệu)")
            if "phan mem" in clean_n:
                return pick("21435010", "95% (HMLK TSCĐVH - Phần mềm)")
            if "giay phep" in clean_n or "nhuong quyen" in clean_n:
                return pick("21436010", "95% (HMLK TSCĐVH - Giấy phép)")
            return pick("21438010", "95% (HMLK TSCĐVH khác)")
        if "thue tai chinh" in clean_n or "thue tc" in clean_n or digits.startswith("2142"):
            if "vo hinh" in clean_n:
                return pick("21429010", "95% (HMLK Thuê TC - VH)")
            if "nha" in clean_n or "kien truc" in clean_n:
                return pick("21421010", "95% (HMLK Thuê TC - Nhà cửa)")
            if "may moc" in clean_n or "thiet bi" in clean_n:
                return pick("21422010", "95% (HMLK Thuê TC - MMTB)")
            if "van tai" in clean_n or "truyen dan" in clean_n:
                return pick("21423010", "95% (HMLK Thuê TC - PTVT)")
            if "quan ly" in clean_n:
                return pick("21424010", "95% (HMLK Thuê TC - TBQL)")
            return pick("21428010", "95% (HMLK Thuê TC - Khác)")
        # 2141 TSCĐHH
        if "nha" in clean_n or "kien truc" in clean_n or "xuong" in clean_n:
            return pick("21411010", "95% (HMLK TSCĐHH - Nhà cửa)")
        if "may moc" in clean_n or "thiet bi" in clean_n:
            return pick("21412010", "95% (HMLK TSCĐHH - MMTB)")
        if "van tai" in clean_n or "truyen dan" in clean_n or "o to" in clean_n or "tau" in clean_n:
            return pick("21413010", "95% (HMLK TSCĐHH - PTVT)")
        if "quan ly" in clean_n or "van phong" in clean_n:
            return pick("21414010", "95% (HMLK TSCĐHH - TBQL)")
        if "cay" in clean_n or "suc vat" in clean_n:
            return pick("21415010", "95% (HMLK TSCĐHH - Cây/Súc vật)")
        if "ktpl" in clean_n or "phuc loi" in clean_n:
            return pick("21416010", "95% (HMLK TSCĐHH - Quỹ KTPL)")
        return pick("21418010", "95% (HMLK TSCĐHH - Khác)")

    # 217
    if digits.startswith("217"):
        if "dat" in clean_n:
            return pick("21711010", "95% (BĐSĐT - Quyền SDĐ)")
        if "ha tang" in clean_n or "csht" in clean_n:
            return pick("21712010", "95% (BĐSĐT - CSHT)")
        return pick("21713010", "95% (BĐSĐT - Nhà cửa)")

    # 228
    if digits.startswith("228"):
        if "bcc" in clean_n or "hop tac" in clean_n:
            return pick("22810090", "95% (Đầu tư BCC)")
        if "co phieu" in clean_n or digits.startswith("2281"):
            return pick("22810010", "95% (Đầu tư dài hạn - Cổ phiếu)")
        if "trai phieu chuyen doi" in clean_n:
            return pick("22880030", "95% (Trái phiếu chuyển đổi)")
        if "trai phieu" in clean_n:
            return pick("22820010", "95% (Đầu tư dài hạn - Trái phiếu)")
        if is_nh:
            return pick("22880010", "95% (Đầu tư ngắn hạn khác)")
        return pick("22880020", "95% (Đầu tư góp vốn đơn vị khác)")

    # 229
    if digits.startswith("229"):
        if "chung khoan" in clean_n or digits.startswith("2291"):
            return pick("22910011", "95% (Dự phòng CK kinh doanh)")
        if "cong ty con" in clean_n:
            return pick("22920010", "95% (Dự phòng đầu tư Cty con)")
        if "ldlk" in clean_n or "lien ket" in clean_n or "lien doanh" in clean_n:
            return pick("22920020", "95% (Dự phòng đầu tư LDLK)")
        if digits.startswith("2292"):
            return pick("22920090", "95% (Dự phòng đầu tư đơn vị khác)")
        if digits.startswith("2293") or "phai thu" in clean_n or "kho doi" in clean_n:
            if "lai cho vay" in clean_n:
                return pick("22930820" if is_dh else "22930810", "95% (Dự phòng lãi cho vay)")
            if "cho vay" in clean_n:
                return pick("22931221" if is_dh else "22930310", "95% (Dự phòng cho vay)")
            if "co tuc" in clean_n:
                return pick("22930510", "95% (Dự phòng cổ tức khó đòi)")
            if "phai thu khac" in clean_n or "khac" in clean_n:
                return pick("22930411" if is_dh else "22938110", "95% (Dự phòng phải thu khác)")
            return pick("22930020" if is_dh else "22930010", "95% (Dự phòng phải thu KH)")
        if digits.startswith("2294") or "ton kho" in clean_n or "htk" in clean_n:
            if "di duong" in clean_n:
                return pick("22940151", "95% (Dự phòng HTK - Đang đi đường)")
            if "nvl" in clean_n or "nguyen vat lieu" in clean_n:
                return pick("22940152", "95% (Dự phòng HTK - NVL)")
            if "ccdc" in clean_n or "cong cu" in clean_n:
                return pick("22940153", "95% (Dự phòng HTK - CCDC)")
            if "do dang" in clean_n:
                return pick("22940254" if is_dh else "22940154", "95% (Dự phòng HTK - CPSXKD DD)")
            if "thanh pham" in clean_n:
                return pick("22940155", "95% (Dự phòng HTK - Thành phẩm)")
            if "gui ban" in clean_n:
                return pick("22940157", "95% (Dự phòng HTK - Hàng gửi bán)")
            return pick("22940156", "95% (Dự phòng HTK - Hàng hóa)")
        if digits.startswith("2295") or "sinh hoc" in clean_n:
            return pick("22950020" if is_dh else "22950010", "95% (Dự phòng TS sinh học)")
        return pick("22980280", "90% (Dự phòng ĐT dài hạn khác)")

    # 241
    if digits.startswith("241"):
        if "mua sam" in clean_n or digits.startswith("2411"):
            return pick("24110010", "95% (Mua sắm TSCĐ)")
        if "sua chua" in clean_n or digits.startswith("2413"):
            return pick("24130020" if "phan bo" in clean_n else "24130010", "95% (Sửa chữa lớn TSCĐ)")
        if "nang cap" in clean_n or "cai tao" in clean_n or digits.startswith("2414"):
            return pick("24140010", "95% (Nâng cấp, cải tạo TSCĐ)")
        if "lai vay" in clean_n or "von hoa" in clean_n:
            return pick("24120030", "95% (XDCB - Lãi vay vốn hóa)")
        if "kcn" in clean_n or "khu cong nghiep" in clean_n or "ha tang" in clean_n:
            return pick("24120020", "95% (XDCB - Hạ tầng KCN)")
        return pick("24120010", "95% (XDCB dở dang)")

    # 242
    if digits.startswith("242"):
        use_dh = is_dh or (digits.startswith("2422") and not is_nh)
        if use_dh:
            if "ccdc" in clean_n or "cong cu" in clean_n:
                return pick("24220010", "95% (CP trả trước DH - CCDC)")
            if "sua chua" in clean_n or "bao duong" in clean_n:
                return pick("24220020", "95% (CP trả trước DH - Sửa chữa)")
            if "truoc hoat dong" in clean_n:
                return pick("24220030", "95% (CP trả trước DH - Trước HĐ)")
            if "giai phong" in clean_n or "den bu" in clean_n:
                return pick("24220040", "95% (CP trả trước DH - GPMB)")
            if "thue dat" in clean_n or "tien dat" in clean_n:
                return pick("24220050", "95% (CP trả trước DH - Tiền thuê đất)")
            if "loi the" in clean_n:
                return pick("24220060", "95% (CP trả trước DH - Lợi thế KD)")
            return pick("24220099", "95% (CP trả trước DH - Khác)")
        else:
            if "ccdc" in clean_n or "cong cu" in clean_n:
                return pick("24210010", "95% (CP trả trước NH - CCDC)")
            if "bao hiem" in clean_n:
                return pick("24210020", "95% (CP trả trước NH - Bảo hiểm)")
            if "sua chua" in clean_n or "bao duong" in clean_n:
                return pick("24210030", "95% (CP trả trước NH - Sửa chữa)")
            if "thue" in clean_n:
                return pick("24210040", "95% (CP trả trước NH - Thuê hoạt động)")
            if "di vay" in clean_n or "lai vay" in clean_n:
                return pick("24210050", "95% (CP trả trước NH - Đi vay)")
            if "thanh lap" in clean_n:
                return pick("24210060", "95% (CP trả trước NH - Thành lập DN)")
            if "van chuyen" in clean_n:
                return pick("24210070", "95% (CP trả trước NH - Vận chuyển)")
            return pick("24210099", "95% (CP trả trước NH - Khác)")

    # 244 (Cầm cố, thế chấp, ký quỹ, ký cược)
    if digits.startswith("244"):
        if is_dh:
            return pick("24420010", "95% (Cầm cố, ký quỹ, ký cược DH)")
        if is_nh:
            return pick("24410010", "95% (Cầm cố, ký quỹ, ký cược NH)")
        return pick("24420010", "95% (Cầm cố, ký quỹ, ký cược DH)")

    # 331
    if digits.startswith("331"):
        is_adv = any(w in clean_n for w in ["tra truoc", "ung truoc", "dat coc"]) or digits.startswith("3312")
        is_tl = "tscd" in clean_n or "mua sam" in clean_n or "tai san co dinh" in clean_n
        if is_adv:
            return pick("33120020" if is_dh else "33120010", "95% (Trả trước cho người bán)")
        if is_dh:
            return pick("33110021" if is_tl else "33110020", "95% (Phải trả NB DH)")
        return pick("33110011" if is_tl else "33110010", "95% (Phải trả NB NH)")

    # 333
    if digits.startswith("333"):
        if digits.startswith("3331"):
            if "nhap khau" in clean_n:
                return pick("33310020", "95% (Thuế GTGT NK)")
            if "nha thau" in clean_n:
                return pick("33311030", "95% (Thuế GTGT nhà thầu)")
            return pick("33310010", "95% (Thuế GTGT phải nộp)")
        if digits.startswith("3332"):
            return pick("33321010", "95% (Thuế TTĐB)")
        if digits.startswith("3333"):
            return pick("33331010", "95% (Thuế XNK)")
        if digits.startswith("3334"):
            return pick("33342011" if "kiem tra" in clean_n or "truy thu" in clean_n else "33341010", "95% (Thuế TNDN)")
        if digits.startswith("3335"):
            return pick("33351010", "95% (Thuế TNCN)")
        if digits.startswith("3336"):
            return pick("33361010", "95% (Thuế tài nguyên)")
        if digits.startswith("3337"):
            return pick("33371012" if "phi nong nghiep" in clean_n else "33371010", "95% (Thuế nhà đất / thuê đất)")
        if digits.startswith("3338"):
            if "mon bai" in clean_n:
                return pick("33381010", "95% (Thuế môn bài)")
            if "moi truong" in clean_n:
                return pick("33381020", "95% (Thuế BVMT)")
            if "nha thau" in clean_n:
                return pick("33381031" if "gtgt" in clean_n or "vat" in clean_n else "33381032", "95% (Thuế nhà thầu)")
            if "giao thong" in clean_n:
                return pick("33381033", "95% (Phụ phí giao thông)")
            return pick("33381090", "95% (Thuế khác)")
        return pick("33391010", "95% (Phí, lệ phí phải nộp)")

    # 334
    if digits.startswith("334"):
        if "xay dung" in clean_n or "xdcb" in clean_n:
            return pick("33410012", "95% (Phải trả NLĐ về XDCB)")
        if "an ca" in clean_n:
            return pick("33410013", "95% (Tiền ăn ca)")
        if "khac" in clean_n or "thuong" in clean_n:
            return pick("33410014", "95% (Phải trả NLĐ khác)")
        return pick("33410011", "95% (Tiền lương, tiền công)")

    # 335
    if digits.startswith("335"):
        if is_dh:
            if "gia von" in clean_n or "kcn" in clean_n or "dat" in clean_n:
                return pick("33520001", "95% (Trích trước giá vốn đất KCN DH)")
            return pick("33520099", "95% (Chi phí phải trả DH khác)")
        if "nha thau" in clean_n:
            return pick("33510001", "95% (CP phải trả nhà thầu)")
        if "thue dat" in clean_n:
            return pick("33510002", "95% (Tiền thuê đất)")
        if "lai vay" in clean_n or "lai tien vay" in clean_n or "lai trai phieu" in clean_n:
            return pick("33510003", "95% (Chi phí lãi vay phải trả)")
        if "dien" in clean_n or "nuoc" in clean_n:
            return pick("33510004", "95% (Tiền điện)")
        if "dich vu" in clean_n:
            return pick("33510005", "95% (Phí dịch vụ)")
        if "khuyen mai" in clean_n or "chiet khau" in clean_n:
            return pick("33510006", "95% (Chi phí khuyến mại)")
        if "bao lanh" in clean_n:
            return pick("33510007", "95% (Chi phí bảo lãnh)")
        if "luong" in clean_n or "thuong" in clean_n or "nhan cong" in clean_n:
            return pick("33510008", "95% (Lương và thưởng)")
        if "van chuyen" in clean_n or "cuoc" in clean_n:
            return pick("33510009", "95% (Phí vận chuyển)")
        if "khai thac" in clean_n or "khoang san" in clean_n:
            return pick("33510010", "95% (Phí cấp quyền khoáng sản)")
        if "moi truong" in clean_n or "khoi phuc" in clean_n:
            return pick("33510011", "95% (Khôi phục môi trường)")
        if "dia chat" in clean_n or "tham do" in clean_n:
            return pick("33510012", "95% (Thăm dò địa chất)")
        if "dat" in clean_n or "kcn" in clean_n or "ha tang" in clean_n:
            return pick("33510013", "95% (Trích trước giá vốn đất KCN)")
        if "bds" in clean_n or "bat dong san" in clean_n or "gia von" in clean_n:
            return pick("33510014", "95% (Trích trước giá vốn BĐS)")
        return pick("33510099", "90% (Chi phí phải trả NH khác)")

    # 336
    if digits.startswith("336"):
        if "von kinh doanh" in clean_n or digits.startswith("3361"):
            return pick("33610010", "95% (Vốn kinh doanh phải trả nội bộ)")
        if "ty gia" in clean_n:
            return pick("33681002", "95% (CLTG phải trả nội bộ)")
        if "lai vay" in clean_n or "von hoa" in clean_n:
            return pick("33682002" if is_dh else "33681003", "95% (Lãi vay vốn hóa nội bộ)")
        return pick("33680020" if is_dh else "33680010", "95% (Phải trả nội bộ HHDV)")

    # 338 (including 3389 multi-meaning!)
    if digits.startswith("338"):
        if ("thua" in clean_n and "cho xu ly" in clean_n) or (digits.startswith("3381") and "thua" in clean_n):
            return pick("33810010", "95% (Tài sản thừa chờ xử lý)")
        if ("kinh phi cong doan" in clean_n or "kpcd" in clean_n) and "bao hiem" not in clean_n or digits.startswith("3382"):
            return pick("33820010", "95% (KPCĐ)")
        if digits.startswith("3383") or ("bhxh" in clean_n or "bao hiem xa hoi" in clean_n) and "bhyt" not in clean_n:
            return pick("33830010", "95% (BHXH)")
        if digits.startswith("3384") or ("bhyt" in clean_n or "bao hiem y te" in clean_n) and "bhxh" not in clean_n:
            return pick("33840010", "95% (BHYT)")
        if digits.startswith("3385") or "co phan hoa" in clean_n:
            return pick("33850020" if is_dh else "33850010", "95% (Phải trả CPH)")
        if digits.startswith("3386") or ("that nghiep" in clean_n or "bhtn" in clean_n) and "bhxh" not in clean_n:
            return pick("33860010", "95% (BHTN)")
        if digits.startswith("3387") or "doanh thu chua thuc hien" in clean_n:
            if "truyen thong" in clean_n:
                return pick("33870022" if is_dh else "33870012", "95% (DT chưa thực hiện - KHTT)")
            if "van tai" in clean_n or "tau" in clean_n:
                return pick("33870220" if is_dh else "33870120", "95% (DT chưa thực hiện - Vận tải biển)")
            if any(w in clean_n for w in ["kho", "mat bang", "thue dat", "cho thue", "kcn", "nha xuong"]):
                return pick("33870210" if is_dh else "33870110", "95% (DT chưa thực hiện - Cho thuê)")
            return pick("33870299" if is_dh else "33870199", "95% (DT chưa thực hiện khác)")
        if "bao tri" in clean_n:
            return pick("33882001", "95% (Quỹ bảo trì căn hộ)")
        if any(w in clean_n for w in ["bao hiem tai nan", "bhxh", "bhyt", "bhtn", "kpcd"]):
            return pick("33881007", "95% (BHXH/BHYT/BHTN/KPCĐ)")
        if "hang muon" in clean_n or "vay muon" in clean_n:
            return pick("33881008", "95% (Hàng mượn)")
        if "bcc" in clean_n or "hop tac" in clean_n:
            return pick("33881001", "95% (Hợp đồng BCC)")
        if "golden gain" in clean_n:
            return pick("33881002", "95% (Phải trả Golden Gain)")
        if "lai vay" in clean_n:
            if is_dh:
                return pick("33882099", "90% (Phải trả dài hạn khác - lãi vay)")
            return pick("33881003", "95% (Lãi vay phải trả)")
        if "bao lanh" in clean_n:
            return pick("33881004", "95% (Chi phí bảo lãnh)")
        if "dat coc" in clean_n or "ky quy" in clean_n or "ky cuoc" in clean_n:
            if "thue dat" in clean_n or "kcn" in clean_n:
                return pick("33881010", "95% (Đặt cọc thuê đất KCN)")
            if "mua nha" in clean_n or "can ho" in clean_n or "tien do" in clean_n:
                return pick("33881011", "95% (Đặt cọc/thanh toán tiến độ nhà)")
            return pick("33881005", "95% (Nhận đặt cọc, ký quỹ NH)")
        if "chiet khau" in clean_n or "ho tro khach hang" in clean_n:
            return pick("33881006", "95% (CKTM, hỗ trợ KH)")
        if "von gop" in clean_n or "phan chia loi nhuan" in clean_n or "co tuc" in clean_n or "loi nhuan phai tra" in clean_n:
            return pick("33210010", "90% (Phải trả lợi nhuận/cổ tức)")
        if is_dh:
            return pick("33882099", "90% (Phải trả dài hạn khác)")
        return pick("33881099", "90% (Phải trả ngắn hạn khác)")

    # 341
    if digits.startswith("341"):
        if "thue tai chinh" in clean_n or digits.startswith("3413"):
            if "den han" in clean_n:
                return pick("34130112" if is_fx else "34130111", "95% (Nợ thuê TC đến hạn)")
            if is_dh:
                return pick("34130122" if is_fx else "34130121", "95% (Nợ thuê TC dài hạn)")
            return pick("34130102" if is_fx else "34130101", "95% (Nợ thuê TC ngắn hạn)")
        is_other = any(w in clean_n for w in ["doi tuong khac", "ca nhan", "cong ty", "noi bo", "to chuc khac", "vay khac", "tap doan"])
        if "den han" in clean_n:
            return pick("34110120" if is_other else "34110110", "95% (Vay dài hạn đến hạn trả)")
        if is_dh or digits.startswith("3412"):
            return pick("34110020" if is_other else "34110010",
                        "88% (Vay dài hạn -> 3411; GroupCoA Final chưa tách 3412 Vay dài hạn)")
        return pick("34110020" if is_other else "34110010", "95% (Vay ngắn hạn)")

    # 344 (Nhận đặt cọc, ký quỹ, ký cược)
    if digits.startswith("344"):
        if is_dh:
            return pick("34420010", "95% (Nhận đặt cọc, ký quỹ, ký cược DH)")
        if is_nh:
            return pick("34410010", "95% (Nhận đặt cọc, ký quỹ, ký cược NH)")
        return pick("34420010" if digits.startswith("3442") else "34410010", "95% (Nhận đặt cọc, ký quỹ, ký cược)")

    # 343
    if digits.startswith("343"):
        if "chuyen doi" in clean_n or digits.startswith("3433"):
            return pick("34330011", "95% (Trái phiếu chuyển đổi)")
        use_dh = is_dh or digits.startswith("3432")
        if "chiet khau" in clean_n:
            return pick("34320021" if use_dh else "34310021", "95% (Chiết khấu trái phiếu)")
        if "phu troi" in clean_n:
            return pick("34320031" if use_dh else "34310031", "95% (Phụ trội trái phiếu)")
        return pick("34320011" if use_dh else "34310011", "95% (Mệnh giá trái phiếu)")

    # 352
    if digits.startswith("352"):
        use_dh = is_dh or digits.startswith("3522")
        if "xay dung" in clean_n or "cong trinh" in clean_n:
            return pick("35221002" if use_dh else "35211002", "95% (DP bảo hành công trình)")
        if "tai co cau" in clean_n:
            return pick("35221003" if use_dh else "35211003", "95% (DP tái cơ cấu)")
        if "bao hanh" in clean_n:
            return pick("35221001" if use_dh else "35211001", "95% (DP bảo hành SP/HH)")
        return pick("35221004" if use_dh else "35211004", "95% (DP phải trả khác)")

    # 411
    if digits.startswith("411"):
        if "uu dai" in clean_n:
            return pick("41110020" if "no phai tra" in clean_n else "41110030", "95% (Cổ phiếu ưu đãi)")
        if "thang du" in clean_n or digits.startswith("4112"):
            return pick("41120010", "95% (Thặng dư vốn cổ phần)")
        if "quyen chon" in clean_n or digits.startswith("4113"):
            return pick("41130010", "95% (Quyền chọn chuyển đổi TP)")
        if "khac" in clean_n or digits.startswith("4118"):
            return pick("41180020" if "co tuc" in clean_n else "41180010", "95% (Vốn khác thuộc CSH)")
        return pick("41110010", "95% (Vốn đầu tư của CSH)")

    # 511 (ALL mapped to 511100xx on Final 452!)
    if digits.startswith("511"):
        if "nang luong mat troi" in clean_n or "mat troi" in clean_n:
            return pick("51110014", "95% (DT thuê hệ thống NLMT)")
        if "cho thue dat" in clean_n or ("thue dat" in clean_n and "bds" not in clean_n):
            return pick("51110030", "95% (DT cho thuê đất)")
        if ("bat dong san" in clean_n or "bds" in clean_n or "van phong" in clean_n or "nha xuong" in clean_n) and "thue" in clean_n or digits.startswith("5117"):
            return pick("51110040", "95% (DT cho thuê BĐSĐT)")
        if any(w in clean_n for w in ["bat dong san", "bds", "can ho", "nha o", "chuyen nhuong"]) and "thue" not in clean_n:
            return pick("51110050", "95% (DT bán BĐS)")
        if "xay dung" in clean_n or "xay lap" in clean_n or "thi cong" in clean_n:
            return pick("51110060", "95% (DT dịch vụ xây dựng)")
        if "dich vu" in clean_n or "quan ly" in clean_n or "nuoc thai" in clean_n or "bao ve" in clean_n or "van tai" in clean_n or "cang" in clean_n or digits.startswith("5113"):
            return pick("51110020", "95% (DT cung cấp dịch vụ)")
        if "khac" in clean_n or digits.startswith("5118"):
            return pick("51110080", "95% (DT khác)")
        return pick("51110010", "95% (DT bán hàng)")

    # 515
    if digits.startswith("515"):
        if "co tuc" in clean_n or "loi nhuan duoc chia" in clean_n or digits.startswith("5152"):
            return pick("51520010", "95% (DT cổ tức nhận được)")
        if "tuong duong tien" in clean_n:
            return pick("51510020", "95% (Lãi tương đương tiền)")
        if "ty gia" in clean_n or "cltg" in clean_n or digits.startswith("5153"):
            if "danh gia lai" in clean_n or "chua thuc hien" in clean_n or "cuoi ky" in clean_n:
                if "phai thu" in clean_n:
                    return pick("51530011", "95% (Lãi CLTG ĐGL phải thu)")
                if "phai tra" in clean_n:
                    return pick("51530012", "95% (Lãi CLTG ĐGL phải trả)")
                return pick("51530013", "95% (Lãi CLTG ĐGL tiền)")
            return pick("51530010", "95% (Lãi CLTG phát sinh trong kỳ)")
        if "ban ngoai te" in clean_n:
            return pick("51510015", "95% (Lãi bán ngoại tệ)")
        if "chung khoan" in clean_n:
            return pick("51510016", "95% (Lãi bán chứng khoán)")
        if "gop von" in clean_n or "lien doanh" in clean_n:
            return pick("51510014", "95% (Lãi góp vốn liên doanh)")
        if "thanh ly" in clean_n or "thoai von" in clean_n or "ban khoan dau tu" in clean_n:
            return pick("51510011", "95% (Lãi bán/thanh lý ĐTTC)")
        if "tra cham" in clean_n:
            return pick("51510019", "95% (Lãi bán hàng trả chậm)")
        if "chiet khau" in clean_n:
            return pick("51510023", "95% (Chiết khấu thanh toán được hưởng)")
        if "trai phieu" in clean_n or "ky phieu" in clean_n or "tin phieu" in clean_n:
            return pick("51510017", "95% (Lãi đầu tư TP/KP/TP)")
        if "lai" in clean_n and ("tien gui" in clean_n or "cho vay" in clean_n or "dau tu" in clean_n):
            return pick("51510010", "95% (DT từ lãi các khoản đầu tư)")
        return pick("51510099", "90% (DT hoạt động tài chính khác)")

    # 521
    if digits.startswith("521"):
        if "tra lai" in clean_n:
            return pick("52110030", "95% (Hàng bán bị trả lại)")
        if "giam gia" in clean_n:
            return pick("52110020", "95% (Giảm giá hàng bán)")
        return pick("52110010", "95% (Chiết khấu thương mại)")

    # 627 (Final 452 only has 62711001, 62717001, 62718001)
    if digits.startswith("627"):
        if "khau hao" in clean_n or digits.startswith("6274"):
            return pick("62711001", "95% (CPSXC - Khấu hao TSCĐ)")
        if "mua ngoai" in clean_n or digits.startswith("6277"):
            return pick("62717001", "95% (CPSXC - Dịch vụ mua ngoài)")
        return pick("62718001", "90% (CPSXC - Chi phí khác bằng tiền)")

    # 632 (ALL mapped to 632100xx on Final 452!)
    if digits.startswith("632"):
        if "nang luong mat troi" in clean_n or "mat troi" in clean_n:
            return pick("63210014", "95% (GV thuê hệ thống NLMT)")
        if "mat mat" in clean_n or "thieu" in clean_n:
            return pick("63210011", "95% (GV HTK mất mát)")
        if "hao hut" in clean_n:
            return pick("63210012", "95% (GV HTK hao hụt ngoài ĐM)")
        if "vuot muc" in clean_n or "dinh muc" in clean_n:
            return pick("63210013", "95% (CP vượt mức bình thường)")
        if "du phong" in clean_n:
            return pick("63210015", "95% (DP giảm giá HTK vào GV)")
        if "thue dat" in clean_n:
            return pick("63210030", "95% (GV cho thuê đất)")
        if ("bds" in clean_n or "bat dong san" in clean_n or "van phong" in clean_n or "nha xuong" in clean_n) and "thue" in clean_n or digits.startswith("6327"):
            return pick("63210040", "95% (GV BĐSĐT cho thuê)")
        if any(w in clean_n for w in ["bat dong san", "bds", "can ho", "nha o", "chuyen nhuong"]) and "thue" not in clean_n:
            return pick("63210050", "95% (GV BĐS đã bán)")
        if "xay dung" in clean_n or "xay lap" in clean_n or "thi cong" in clean_n:
            return pick("63210060", "95% (GV dịch vụ xây dựng)")
        if "dich vu" in clean_n or "quan ly" in clean_n or "nuoc thai" in clean_n or "bao ve" in clean_n or "van tai" in clean_n or "cang" in clean_n:
            return pick("63210020", "95% (GV dịch vụ)")
        if "khac" in clean_n:
            return pick("63210080", "95% (GV khác)")
        return pick("63210010", "95% (GV thành phẩm, hàng hóa)")

    # 635
    if digits.startswith("635"):
        if "lai vay" in clean_n or "lai tien vay" in clean_n or digits.startswith("6351"):
            return pick("63510010", "95% (Chi phí lãi vay)")
        if "chiet khau" in clean_n or "tra cham" in clean_n:
            return pick("63520010", "95% (CKTT, lãi mua trả chậm)")
        if "ty gia" in clean_n or "cltg" in clean_n or "ngoai te" in clean_n or digits.startswith("6354001") or digits.startswith("63531"):
            if "danh gia lai" in clean_n or "chua thuc hien" in clean_n or "cuoi ky" in clean_n:
                if "phai thu" in clean_n:
                    return pick("63540011", "95% (Lỗ CLTG ĐGL phải thu)")
                if "phai tra" in clean_n:
                    return pick("63540012", "95% (Lỗ CLTG ĐGL phải trả)")
                return pick("63540013", "95% (Lỗ CLTG ĐGL tiền)")
            return pick("63531010", "95% (CLTG đã thực hiện)")
        if "chung khoan" in clean_n:
            return pick("63540010", "95% (Lỗ mua bán CK)")
        if "thoai von" in clean_n or "thanh ly" in clean_n or "ban khoan dau tu" in clean_n:
            return pick("63540020", "95% (Lỗ thoái vốn)")
        if "du phong" in clean_n:
            return pick("63570010", "95% (Dự phòng đầu tư TC)")
        return pick("63580010", "90% (Chi phí tài chính khác)")

    # 641
    if digits.startswith("641"):
        if "nhan vien" in clean_n or "luong" in clean_n or "bao hiem" in clean_n or "an ca" in clean_n:
            return pick("64110010", "95% (CPBH - Nhân viên)")
        if "quang cao" in clean_n or "tiep thi" in clean_n or "marketing" in clean_n:
            return pick("64120010", "95% (CPBH - Quảng cáo)")
        if "bao hanh" in clean_n:
            return pick("64130010", "95% (CPBH - Bảo hành)")
        if "khau hao" in clean_n:
            return pick("64140010", "95% (CPBH - Khấu hao)")
        if "van chuyen" in clean_n or "boc xep" in clean_n or "cau cang" in clean_n or "giao hang" in clean_n:
            return pick("64150010", "95% (CPBH - Vận chuyển)")
        if "xuat khau" in clean_n:
            return pick("64170012" if "dich vu mua ngoai" in clean_n else "64160010", "95% (CPBH - Xuất khẩu)")
        if "khuyen mai" in clean_n or "ho tro ban hang" in clean_n or "trung bay" in clean_n:
            return pick("64170010", "95% (CPBH - Khuyến mại)")
        if "phu phi giao thong" in clean_n:
            return pick("64180010", "95% (CPBH - Phụ phí giao thông)")
        if "mua ngoai" in clean_n or "dien" in clean_n or "nuoc" in clean_n or "thue " in clean_n:
            return pick("64170011" if "noi dia" in clean_n else "64190010", "95% (CPBH - Dịch vụ mua ngoài & khác)")
        return pick("64180099", "90% (CPBH - Chi phí bằng tiền khác)")

    # 642 (IMPORTANT: Final 452 uses custom 642 codes!)
    if digits.startswith("642"):
        if "nhan vien" in clean_n or "luong" in clean_n or "bao hiem" in clean_n or "cong tac" in clean_n or "an ca" in clean_n:
            return pick("64210010", "95% (CPQLDN - Nhân viên)")
        if "khau hao" in clean_n:
            return pick("64240010", "95% (CPQLDN - Khấu hao)")
        if "van chuyen" in clean_n:
            return pick("64250010", "95% (CPQLDN - Vận chuyển)")
        if "nhap hang" in clean_n:
            return pick("64260010", "95% (CPQLDN - Nhập hàng)")
        if any(w in clean_n for w in ["do dung", "van phong pham", "ccdc", "cong cu", "dung cu"]):
            return pick("64260020", "95% (CPQLDN - Đồ dùng văn phòng)")
        if any(w in clean_n for w in ["thue,", "thue ", "phi,", "le phi", "mon bai", "thue dat"]):
            return pick("64260030", "95% (CPQLDN - Thuế, phí và lệ phí)")
        if "du phong" in clean_n:
            return pick("64270010", "95% (CPQLDN - Dự phòng)")
        if "vat lieu" in clean_n or "nvl" in clean_n:
            return pick("64230010", "95% (CPQLDN - Vật liệu quản lý)")
        if "mua ngoai" in clean_n or "dien" in clean_n or "nuoc" in clean_n or "tu van" in clean_n or "kiem toan" in clean_n or "thue nha" in clean_n:
            return pick("64220010", "95% (CPQLDN - Dịch vụ mua ngoài)")
        return pick("64270099", "90% (CPQLDN - Chi phí khác)")

    # 711
    if digits.startswith("711"):
        if "thanh ly" in clean_n or "nhuong ban" in clean_n or "tscd" in clean_n:
            return pick("71110010", "95% (Thu thanh lý TSCĐ)")
        if "boi hoan" in clean_n or "bao hiem" in clean_n:
            return pick("71120020", "95% (Bồi hoàn bảo hiểm)")
        if "thuong" in clean_n or "boi thuong" in clean_n or "phat" in clean_n:
            return pick("71120010", "95% (Được thưởng, bồi thường)")
        if "danh gia lai" in clean_n:
            return pick("71130010", "95% (Lãi đánh giá lại TS)")
        if "thue" in clean_n:
            return pick("71140010", "95% (Thuế được giảm/hoàn)")
        if "kho doi" in clean_n:
            return pick("71150010", "95% (Nợ khó đòi đã xử lý)")
        if "khong xac dinh" in clean_n or "chu no" in clean_n:
            return pick("71160010", "95% (Nợ không xác định chủ nợ)")
        return pick("71180010", "95% (Thu nhập khác)")

    # 811
    if digits.startswith("811"):
        if "thanh ly" in clean_n or "nhuong ban" in clean_n or "tscd" in clean_n:
            return pick("81110010", "95% (Chi phí thanh lý TSCĐ)")
        if "khau hao" in clean_n:
            return pick("81120010", "95% (Khấu hao TSCĐ không phục vụ SXKD)")
        if "loai tru" in clean_n or "khong hop le" in clean_n or "khong duoc tru" in clean_n:
            return pick("81170010" if "lai vay" in clean_n else "81140010", "95% (CP loại trừ thuế TNDN)")
        if "danh gia lai" in clean_n:
            return pick("81160010", "95% (Lỗ đánh giá lại TS)")
        if "phat" in clean_n or "boi thuong" in clean_n:
            return pick("81130010", "95% (Bồi thường, bị phạt)")
        return pick("81180010", "95% (Các khoản chi phí khác)")

    # 821
    if digits.startswith("821"):
        if "hoan lai" in clean_n or digits.startswith("8212"):
            return pick("82120010", "95% (Thuế TNDN hoãn lại)")
        if "bo sung" in clean_n or "toi thieu toan cau" in clean_n or digits.startswith("82112"):
            return pick("82110020", "95% (Thuế TNDN bổ sung tối thiểu toàn cầu)")
        return pick("82110010", "95% (Thuế TNDN hiện hành)")

    # ── D. GENERIC PREFIX + TOKEN SCORING FALLBACK ──
    candidates = by_p4.get(digits[:4], [])
    if not candidates:
        candidates = by_p3.get(digits[:3], [])
    if not candidates:
        candidates = by_p2.get(digits[:2], [])
    if not candidates:
        candidates = [acc for c, acc in group_accounts.items() if c[0] == digits[0]]
    if not candidates:
        candidates = list(group_accounts.values())

    tokens = [t for t in clean_n.split() if len(t) > 2 and t not in ("cong", "ty", "chi", "phi", "tai", "khoan", "so", "hieu", "cac", "khoan")]
    best_acc = candidates[0]
    best_score = -999
    for cand in candidates:
        cand_clean = remove_accents(cand["name"])
        score = 0
        if is_dh:
            score += 20 if "dai han" in cand_clean else (-20 if "ngan han" in cand_clean else 0)
        elif is_nh:
            score += 20 if "ngan han" in cand_clean else (-20 if "dai han" in cand_clean else 0)
        if is_fx:
            score += 15 if "ngoai te" in cand_clean else (-10 if "vnd" in cand_clean else 0)
        for tok in tokens:
            if tok in cand_clean:
                score += 6
        if cand["code"].startswith(digits[:4]):
            score += 15
        elif cand["code"].startswith(digits[:3]):
            score += 10
        elif cand["code"].startswith(digits[:2]):
            score += 5
        if score > best_score:
            best_score = score
            best_acc = cand

    conf = "90% (Khớp cao)" if best_score >= 22 else ("85% (Khớp chuẩn)" if best_score >= 10 else "80% (Khớp nhóm)")
    return best_acc, conf


# ─────────────────────────────────────────────────────────────────────────────
# 3. COMPANY CONFIGURATIONS: 33 SUBSIDIARIES + 21 ASSOCIATES (B00)
# ─────────────────────────────────────────────────────────────────────────────
SUBSIDIARY_CONFIGS = [
    {"code": "D10", "name": "Công ty TNHH Điện lạnh Hòa Phát", "file": "D10.xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "D2A", "name": "Công ty cổ phần Điện máy gia dụng Hòa Phát Hà Nam", "file": "D2A.Xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "G0A", "name": "Công ty cổ phần Gang Thép Hòa Phát", "file": "G0A.xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "G10", "name": "Công ty TNHH Thép Hòa Phát Hưng Yên", "file": "G10.xlsx", "sheet": "grdDetail", "hdr": 2, "c_code": 0, "c_name": 1},
    {"code": "G20", "name": "Công ty cổ phần Thép Hòa Phát Hải Dương", "file": "G20.xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "G3A", "name": "Công ty cổ phần Thép Hòa Phát Dung Quất", "file": "G3A.xlsx", "sheet": "Sheet1", "hdr": 0, "c_code": 1, "c_name": 3},
    {"code": "G3C", "name": "Công ty cổ phần Hợp kim sắt Hòa Phát Dung Quất", "file": "G3C.xlsx", "sheet": "Data", "hdr": 0, "c_code": 1, "c_name": 3},
    {"code": "G3F", "name": "Công ty cổ phần Cảng tổng hợp Hòa Phát", "file": "G3F.xlsx", "sheet": "Sheet1", "hdr": 1, "c_code": 2, "c_name": 4},
    {"code": "G3G", "name": "Công ty TNHH Harmonia", "file": "G3G.xlsx", "sheet": "Sheet2", "hdr": 0, "c_code": 2, "c_name": 3},
    {"code": "G3K-CTTB", "name": "Công ty TNHH Chế tạo thiết bị Hòa Phát Dung Quất", "file": "G3K - CTTB.xlsx", "sheet": "Data", "hdr": 2, "c_code": 1, "c_name": 3},
    {"code": "G3K-PKCK", "name": "Công ty TNHH Phụ kiện cơ khí Hòa Phát", "file": "G3K - PKCK.xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "G3L-ICD", "name": "Công ty Cổ phần đầu tư ICD Dung Quất", "file": "G3L - ICD.xlsx", "sheet": "ICD", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "G3L-RAY", "name": "Công ty Cổ phần Ray và Thép đặc biệt Hòa Phát Dung Quất", "file": "G3L - Ray.xlsx", "sheet": "Format", "hdr": 4, "c_code": 1, "c_name": 3},
    {"code": "G5A", "name": "Công ty cổ phần Đầu tư Khoáng sản An Thông", "file": "G5A.xlsx", "sheet": "DANH MỤC TÀI KHOẢN", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "G5C", "name": "Công ty cổ phần Khoáng sản Hòa Phát Mitraco", "file": "G5C.xlsx", "sheet": "DANH MỤC TÀI KHOẢN", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "G6A", "name": "Công ty cổ phần Vận tải biển Hòa Phát", "file": "G6A.xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "G8B", "name": "Công ty Cổ phần Cảng Bãi Gốc Phú Yên", "file": "G8B.xlsx", "sheet": "Data", "hdr": 0, "c_code": 1, "c_name": 3},
    {"code": "G8C", "name": "Công ty CP Phát triển Hạ tầng KCN Hòa Tâm", "file": "G8C.xls", "sheet": "EZSOFT - 3TSoft", "hdr": 4, "c_code": 0, "c_name": 1},
    {"code": "G8D", "name": "Công ty Cổ phần Thép Hòa Phát Phú Yên", "file": "G8D.xlsx", "sheet": "Data", "hdr": 0, "c_code": 1, "c_name": 3},
    {"code": "GAA", "name": "Công ty CP Sản xuất Container Hòa Phát", "file": "GAA.Xlsx", "sheet": "TK", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "N0A", "name": "Công ty cổ phần phát triển Nông nghiệp Hòa Phát", "file": "N0A.xlsx", "sheet": "bravo60", "hdr": 6, "c_code": 0, "c_name": 1, "tcvn3": True},
    {"code": "N1A", "name": "Công ty TNHH Thức ăn chăn nuôi Hòa Phát Hưng Yên", "file": "N1A.xlsx", "sheet": "Tai khoan HY", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "N1B", "name": "Công ty TNHH Thức ăn chăn nuôi Hòa Phát Đồng Nai", "file": "N1B.xlsx", "sheet": "Tai khoan DN", "hdr": 2, "c_code": 0, "c_name": 1},
    {"code": "N1C", "name": "Công ty TNHH Thức ăn chăn nuôi Hòa Phát Phú Thọ", "file": "N1C.xls", "sheet": "bravo60", "hdr": 6, "c_code": 0, "c_name": 1, "tcvn3": True},
    {"code": "N20", "name": "Công ty TNHH MTV Phát triển chăn nuôi Hòa Phát", "file": "N20.xlsx", "sheet": "DANH MỤC TÀI KHOẢN", "hdr": 4, "c_code": 0, "c_name": 1},
    {"code": "N30", "name": "Công ty TNHH Thương mại Hòa Phát", "file": "N30.xlsx", "sheet": "DANH MỤC TÀI KHOẢN", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "N4B", "name": "Công ty TNHH MTV Gia cầm Hòa Phát Phú Thọ", "file": "N4B.xlsx", "sheet": "Sheet1", "hdr": 3, "c_code": 0, "c_name": 1},
    {"code": "O0A", "name": "Công ty cổ phần Sản phẩm thép Hòa Phát", "file": "O0A.xls", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "O10", "name": "Công ty TNHH Ống thép Hòa Phát", "file": "O10.xlsx", "sheet": "DANH MỤC TÀI KHOẢN", "hdr": 4, "c_code": 0, "c_name": 1},
    {"code": "O2A", "name": "Công ty TNHH Tôn Hòa Phát", "file": "O2A.xlsx", "sheet": "grdDetail", "hdr": 2, "c_code": 0, "c_name": 1},
    {"code": "O30", "name": "Công ty TNHH Chế tạo kim loại Hòa Phát", "file": "O30/Danh mục tk/O30.xlsx", "sheet": "DANH MỤC TÀI KHOẢN", "hdr": 2, "c_code": 0, "c_name": 1},
    {"code": "O6A", "name": "Công ty Cổ phần Ván sàn Hòa Phát", "file": "O6A.Xlsx", "sheet": "grdDetail", "hdr": 1, "c_code": 0, "c_name": 1},
    {"code": "T0A", "name": "Công ty cổ phần Tập đoàn Hòa Phát (Công ty Mẹ)", "file": "T0A.xlsx", "sheet": "grdDetail", "hdr": 2, "c_code": 0, "c_name": 1},
]

ASSOCIATE_SHEET_MAP = {
    1: ("B0A", "BĐS HP"),
    2: ("B2A", "BĐS Sàigòn"),
    3: ("B4A", "BĐS Hà Nội"),
    4: ("B4B", "Phú Thọ"),
    5: ("B5A", "TP Mới"),
    6: ("B1A", "Đô thị"),
    7: ("B1K", "Hạ tầng HY"),
    8: ("B1K", "Lý thường kiệt"),
    9: ("B1K", "KCN Số 6"),
    10: ("B1K", "Hoàng diệu"),
    11: ("B1K", "Thanh miện"),
    12: ("B1D", "GGVN"),
    13: ("B1D", "DVHN"),
    14: ("B1D", "Bảo vệ"),
    15: ("B1D", "KDDV"),
    16: ("B1C", "Hoà mạc"),
    17: ("B1H", "Đồng phúc"),
    18: ("B1G", "Yên Mỹ"),
    19: ("BAC", "Thăng Long"),
    20: ("BAD", "Hưng Long"),
    21: ("BAE", "Vật liệu"),
}


def process_accounts(book_code, book_name, extra_tag, acc_list):
    all_codes = {c for c, _ in acc_list}
    rows_out = []
    parents = 0
    leaves = 0
    mapped = 0
    unmapped_tech = 0

    for c, n in acc_list:
        is_p = any(other != c and other.startswith(c) for other in all_codes)
        if is_p:
            parents += 1
            rows_out.append({
                "ma_dvcs": book_code,
                "extra_tag": extra_tag,
                "ten_cty": book_name,
                "ma_tk_dv": str(c),
                "ten_tk_dv": str(n),
                "is_parent": "✔",
                "ma_tk_group": "",
                "ten_tk_group": "",
                "loai_tk": "",
                "thuoc_tinh": "",
                "ben_du": "",
                "ky_han": "",
                "ghi_chu": "-",
            })
        else:
            leaves += 1
            m_acc, note = map_leaf_account(c, n, book_code)
            if m_acc:
                mapped += 1
                rows_out.append({
                    "ma_dvcs": book_code,
                    "extra_tag": extra_tag,
                    "ten_cty": book_name,
                    "ma_tk_dv": str(c),
                    "ten_tk_dv": str(n),
                    "is_parent": "",
                    "ma_tk_group": m_acc["code"],
                    "ten_tk_group": m_acc["name"],
                    "loai_tk": m_acc["loai"],
                    "thuoc_tinh": m_acc["tt"],
                    "ben_du": m_acc["ben_du"],
                    "ky_han": m_acc["ky_han"],
                    "ghi_chu": note,
                })
            else:
                unmapped_tech += 1
                rows_out.append({
                    "ma_dvcs": book_code,
                    "extra_tag": extra_tag,
                    "ten_cty": book_name,
                    "ma_tk_dv": str(c),
                    "ten_tk_dv": str(n),
                    "is_parent": "",
                    "ma_tk_group": "",
                    "ten_tk_group": "",
                    "loai_tk": "",
                    "thuoc_tinh": "",
                    "ben_du": "",
                    "ky_han": "",
                    "ghi_chu": note,
                })

    stat = {
        "ma_dvcs": book_code,
        "extra_tag": extra_tag,
        "ten_cty": book_name,
        "tong_tk": len(acc_list),
        "tk_me": parents,
        "tk_la": leaves,
        "tk_la_mapped": mapped,
        "tk_la_tech": unmapped_tech,
        "rate": (mapped / leaves * 100.0) if leaves > 0 else 100.0,
        "mapped_codes": {r["ma_tk_group"] for r in rows_out if r["ma_tk_group"]},
    }
    return rows_out, stat


# ─────────────────────────────────────────────────────────────────────────────
# 4. INGEST SUBSIDIARIES (33) & ASSOCIATES (21)
# ─────────────────────────────────────────────────────────────────────────────
sub_rows = []
sub_stats = []
for b in SUBSIDIARY_CONFIGS:
    fpath = os.path.join(FOLDER_SUBS, b["file"].replace("/", os.sep))
    wb = load_workbook_any(fpath)
    ws = wb[b["sheet"]] if b["sheet"] in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    seen, acc_list = set(), []
    for r in rows[b["hdr"] + 1:]:
        if len(r) > max(b["c_code"], b["c_name"]):
            vc = str(r[b["c_code"]] or "").strip()
            if vc.endswith(".0") and vc[:-2].isdigit():
                vc = vc[:-2]
            vn = str(r[b["c_name"]] or "").strip()
            if b.get("tcvn3"):
                vn = decode_tcvn3(vn)
            vn = re.sub(r"\s+", " ", vn).strip()
            if vc and vc[0].isdigit() and vc not in seen:
                seen.add(vc)
                acc_list.append((vc, vn))
    r_out, st = process_accounts(b["code"], b["name"], "", acc_list)
    sub_rows.extend(r_out)
    sub_stats.append(st)

print(f"Subsidiaries: {len(sub_stats)} companies, {len(sub_rows)} total rows")

lk_rows = []
lk_stats = []
wb_b00 = load_workbook_any(os.path.join(FOLDER_SUBS, "B00 - công ty liên kết.xls"))
ws_th = wb_b00["TH công ty"]
for r in range(4, 25):
    stt = int(ws_th.cell(r, 1).value)
    cap_do = str(ws_th.cell(r, 2).value or "").strip()
    cname = re.sub(r"\s+", " ", str(ws_th.cell(r, 3).value or "").strip())
    dvcs, sname = ASSOCIATE_SHEET_MAP[stt]
    ws = wb_b00[sname]
    seen, acc_list = set(), []
    is_tcvn3 = (sname == "BĐS HP")
    for row in ws.iter_rows(values_only=True):
        c0 = str(row[0] or "").strip()
        if c0.endswith(".0") and c0[:-2].isdigit():
            c0 = c0[:-2]
        if c0 and re.match(r"^[0-9][0-9A-Za-z\.\-]{2,}$", c0) and not re.match(r"^\d{2}/\d{2}/\d{4}$", c0):
            n1 = str(row[1] or "").strip() if len(row) > 1 else ""
            if is_tcvn3:
                n1 = decode_tcvn3(n1)
            n1 = re.sub(r"\s+", " ", n1).strip()
            if c0 not in seen:
                seen.add(c0)
                acc_list.append((c0, n1))
    tag = f"LK_{stt:02d} ({cap_do} | {sname})"
    r_out, st = process_accounts(dvcs, cname, tag, acc_list)
    lk_rows.extend(r_out)
    lk_stats.append(st)

print(f"Associates: {len(lk_stats)} companies, {len(lk_rows)} total rows")

# ─────────────────────────────────────────────────────────────────────────────
# 4B. AUDIT MISSING MANDATORY ACCOUNTS (CỘT C = "TK Bắt buộc phải có")
# ─────────────────────────────────────────────────────────────────────────────
mandatory_accounts = [acc for acc in group_accounts.values() if acc["loai"] == "TK Bắt buộc phải có"]
mandatory_codes = {acc["code"] for acc in mandatory_accounts}
total_mandatory = len(mandatory_accounts)

sub_req_summary = []
sub_req_details = []
miss_by_account = defaultdict(list)

for st in sub_stats:
    dvcs = st["ma_dvcs"]
    cname = st["ten_cty"]
    have_codes = st["mapped_codes"] & mandatory_codes
    miss_accs = [acc for acc in mandatory_accounts if acc["code"] not in have_codes]
    st["req_have"] = len(have_codes)
    st["req_miss"] = len(miss_accs)
    st["req_rate"] = (len(have_codes) / total_mandatory) if total_mandatory > 0 else 1.0

    for acc in miss_accs:
        miss_by_account[acc["code"]].append(dvcs)
        sub_req_details.append({
            "ma_dvcs": dvcs,
            "ten_cty": cname,
            "ma_tk": acc["code"],
            "ten_tk": acc["name"],
            "tt": acc["tt"],
            "ben_du": acc["ben_du"],
            "ky_han": acc["ky_han"],
            "note": "🔴 Bắt buộc mở/bổ sung tiểu khoản trên PMKT đơn vị theo GroupCoA Final",
        })

    sub_req_summary.append({
        "ma_dvcs": dvcs,
        "ten_cty": cname,
        "tong_tk_pmkt": st["tong_tk"],
        "have": len(have_codes),
        "miss": len(miss_accs),
        "rate": st["req_rate"],
        "miss_list_str": ", ".join(acc["code"] for acc in miss_accs),
    })

sub_req_summary.sort(key=lambda x: (-x["miss"], x["ma_dvcs"]))
acc_req_summary = []
for acc in mandatory_accounts:
    miss_dvcs = miss_by_account[acc["code"]]
    have_cnt = len(sub_stats) - len(miss_dvcs)
    acc_req_summary.append({
        "ma_tk": acc["code"],
        "ten_tk": acc["name"],
        "tt": acc["tt"],
        "ben_du": acc["ben_du"],
        "ky_han": acc["ky_han"],
        "have_cnt": have_cnt,
        "miss_cnt": len(miss_dvcs),
        "miss_rate": (len(miss_dvcs) / len(sub_stats)) if sub_stats else 0.0,
        "miss_dvcs_str": ", ".join(miss_dvcs) if miss_dvcs else "(Không có — 33/33 đơn vị đã có)",
    })
acc_req_summary.sort(key=lambda x: (-x["miss_cnt"], x["ma_tk"]))

print(
    f"Mandatory Audit (50 TK Bắt buộc vs 33 Công ty Con): "
    f"Total missing pairs = {len(sub_req_details)}"
)


# ─────────────────────────────────────────────────────────────────────────────
# 5. BUILD SINGLE OUTPUT EXCEL WORKBOOK
# ─────────────────────────────────────────────────────────────────────────────
wb_out = openpyxl.Workbook()
wb_out.remove(wb_out.active)

font_title = Font(name="Arial", size=14, bold=True, color="1F4E78")
font_sub = Font(name="Arial", size=10, italic=True, color="595959")
font_sec = Font(name="Arial", size=11, bold=True, color="1F4E78")
font_hdr = Font(name="Arial", size=10, bold=True, color="FFFFFF")
font_bold = Font(name="Arial", size=9, bold=True)
font_reg = Font(name="Arial", size=9)
font_code = Font(name="Arial", size=9, bold=True, color="002060")
font_warn = Font(name="Arial", size=9, italic=True, color="9C0006")

fill_hdr = PatternFill("solid", fgColor="1F4E78")
fill_hdr_lk = PatternFill("solid", fgColor="2F5597")
fill_subhdr = PatternFill("solid", fgColor="D9E1F2")
fill_zebra = PatternFill("solid", fgColor="F9FAFB")
fill_parent = PatternFill("solid", fgColor="F2F2F2")
fill_warn = PatternFill("solid", fgColor="FFF2CC")

thin_side = Side(style="thin", color="D9D9D9")
med_side = Side(style="medium", color="1F4E78")
bdr_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
bdr_hdr = Border(left=thin_side, right=thin_side, top=med_side, bottom=med_side)

al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
al_l = Alignment(horizontal="left", vertical="center")
al_r = Alignment(horizontal="right", vertical="center")


# ── SHEET 1: Summary ──
ws_sum = wb_out.create_sheet("Summary")
ws_sum.views.sheetView[0].showGridLines = True
ws_sum["A1"] = "TỔNG HỢP KẾT QUẢ MAPPING GROUP COA (FINAL 15.12.26) — CÔNG TY CON & CÔNG TY LIÊN KẾT HPG"
ws_sum["A1"].font = font_title
ws_sum["A2"] = f"Nguồn GroupCoA: GroupCoA_HPG 15.12.26 (Final).xlsx ({len(group_accounts)} TK) | Ngày lập: {time.strftime('%d/%m/%Y')}"
ws_sum["A2"].font = font_sub

def write_summary_table(ws, start_row, title, stats_list, has_extra_tag=False, hdr_fill=fill_hdr):
    ws.cell(start_row, 1, title).font = font_sec
    r_h = start_row + 1
    if has_extra_tag:
        hdrs = ["STT", "Mã ĐVCS", "Mã / Sheet B00", "Tên Công ty Liên kết", "Tổng số TK", "TK Mẹ", "TK Lá", "TK Lá đã Map", "TK Ngoài bảng/KT", "Tỷ lệ Map BCTC (%)"]
    else:
        hdrs = ["STT", "Mã ĐVCS", "Tên Công ty Con / Đơn vị", "Tổng số TK", "TK Mẹ", "TK Lá", "TK Lá đã Map", "TK Ngoài bảng/KT", "Tỷ lệ Map BCTC (%)", f"TK Bắt buộc Có (/{total_mandatory})", "TK Bắt buộc Thiếu", "Tỷ lệ đủ Bắt buộc (%)"]
    ws.row_dimensions[r_h].height = 28
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(r_h, ci, h)
        c.font = font_hdr
        c.fill = hdr_fill
        c.alignment = al_c
        c.border = bdr_hdr

    r_cur = r_h + 1
    for i, s in enumerate(stats_list, 1):
        mapped_bctc = s["tk_la_mapped"]
        eff_leaves = s["tk_la"] - s["tk_la_tech"]
        rate_bctc = (mapped_bctc / eff_leaves) if eff_leaves > 0 else 1.0
        if has_extra_tag:
            vals = [i, s["ma_dvcs"], s["extra_tag"], s["ten_cty"], s["tong_tk"], s["tk_me"], s["tk_la"], mapped_bctc, s["tk_la_tech"], rate_bctc]
            txt_cols = (1, 2, 3)
            name_col = 4
            pct_cols = (10,)
        else:
            vals = [i, s["ma_dvcs"], s["ten_cty"], s["tong_tk"], s["tk_me"], s["tk_la"], mapped_bctc, s["tk_la_tech"], rate_bctc, s["req_have"], s["req_miss"], s["req_rate"]]
            txt_cols = (1, 2)
            name_col = 3
            pct_cols = (9, 12)
        for ci, v in enumerate(vals, 1):
            c = ws.cell(r_cur, ci, v)
            c.font = font_reg
            c.border = bdr_cell
            if ci in txt_cols:
                c.alignment = al_c
            elif ci == name_col:
                c.alignment = al_l
            elif ci in pct_cols:
                c.alignment = al_r
                c.number_format = "0.0%"
            else:
                c.alignment = al_r
                c.number_format = "#,##0"
            if not has_extra_tag and ci == 11 and v > 0:
                c.fill = PatternFill("solid", fgColor="FCE4D6")
                c.font = Font(name="Arial", size=9, bold=True, color="9C0006")
        r_cur += 1

    # Total row
    n_cols = len(hdrs)
    for ci in range(1, n_cols + 1):
        c = ws.cell(r_cur, ci)
        c.font = font_bold
        c.fill = fill_subhdr
        c.border = bdr_hdr
    merge_end = 4 if has_extra_tag else 3
    ws.cell(r_cur, 1, f"TỔNG CỘNG ({len(stats_list)} ĐƠN VỊ)").alignment = al_c
    ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=merge_end)
    start_sum_col = merge_end + 1
    pct_col_indices = {10} if has_extra_tag else {9, 12}
    for ci in range(start_sum_col, n_cols + 1):
        col_ltr = get_column_letter(ci)
        if ci in pct_col_indices:
            c = ws.cell(r_cur, ci, f"=AVERAGE({col_ltr}{r_h+1}:{col_ltr}{r_cur-1})")
            c.number_format = "0.0%"
        else:
            c = ws.cell(r_cur, ci, f"=SUM({col_ltr}{r_h+1}:{col_ltr}{r_cur-1})")
            c.number_format = "#,##0"
        c.alignment = al_r
    return r_cur

r_end_sub = write_summary_table(ws_sum, 4, "BẢNG 1: TỔNG HỢP MAPPING 33 CÔNG TY CON (SHEET: Mapping_Cong_Ty_Con)", sub_stats, has_extra_tag=False, hdr_fill=fill_hdr)
r_end_lk = write_summary_table(ws_sum, r_end_sub + 3, "BẢNG 2: TỔNG HỢP MAPPING 21 CÔNG TY LIÊN KẾT B00 (SHEET: Mapping_Cong_Ty_Lien_Ket)", lk_stats, has_extra_tag=True, hdr_fill=fill_hdr_lk)

for col_i, w in [(1, 7), (2, 12), (3, 24), (4, 48), (5, 13), (6, 12), (7, 12), (8, 15), (9, 17), (10, 19), (11, 18), (12, 19)]:
    ws_sum.column_dimensions[get_column_letter(col_i)].width = w


# ── SHEET 2 & 3 WRITER ──
def write_mapping_sheet(ws, title, subtitle, rows_data, has_extra_tag=False, hdr_fill=fill_hdr):
    ws.views.sheetView[0].showGridLines = True
    ws.cell(1, 1, title).font = font_title
    ws.cell(2, 1, subtitle).font = font_sub

    if has_extra_tag:
        hdrs = [
            "STT", "Mã ĐVCS", "Mã / Sheet B00", "Tên Công ty Liên kết",
            "Mã TK Đơn vị", "Tên TK Đơn vị", "TK Mẹ?",
            "Mã TK Tập đoàn (Group CoA)", "Tên TK Tập đoàn", "Loại TK",
            "Thuộc tính", "Bên Dư", "Kỳ hạn", "Confidence / Ghi chú Mapping",
        ]
    else:
        hdrs = [
            "STT", "Mã ĐVCS", "Tên Công ty Con / Đơn vị",
            "Mã TK Đơn vị", "Tên TK Đơn vị", "TK Mẹ?",
            "Mã TK Tập đoàn (Group CoA)", "Tên TK Tập đoàn", "Loại TK",
            "Thuộc tính", "Bên Dư", "Kỳ hạn", "Confidence / Ghi chú Mapping",
        ]

    ws.row_dimensions[4].height = 28
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(4, ci, h)
        c.font = font_hdr
        c.fill = hdr_fill
        c.alignment = al_c
        c.border = bdr_hdr

    off = 1 if has_extra_tag else 0
    for idx, r in enumerate(rows_data, 1):
        rn = idx + 4
        is_p = (r["is_parent"] == "✔")
        is_tech = (not is_p and not r["ma_tk_group"])
        if has_extra_tag:
            vals = [
                idx, r["ma_dvcs"], r["extra_tag"], r["ten_cty"],
                r["ma_tk_dv"], r["ten_tk_dv"], r["is_parent"],
                r["ma_tk_group"], r["ten_tk_group"], r["loai_tk"],
                r["thuoc_tinh"], r["ben_du"], r["ky_han"], r["ghi_chu"],
            ]
        else:
            vals = [
                idx, r["ma_dvcs"], r["ten_cty"],
                r["ma_tk_dv"], r["ten_tk_dv"], r["is_parent"],
                r["ma_tk_group"], r["ten_tk_group"], r["loai_tk"],
                r["thuoc_tinh"], r["ben_du"], r["ky_han"], r["ghi_chu"],
            ]
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(rn, ci, v)
            cell.border = bdr_cell
            if is_p:
                cell.font = font_bold
                cell.fill = fill_parent
            elif is_tech:
                cell.font = font_warn if ci in (7 + off, 13 + off) else font_reg
                cell.fill = fill_warn
            else:
                cell.font = font_reg
                if idx % 2 == 0:
                    cell.fill = fill_zebra

            if ci in (4 + off, 7 + off):
                cell.number_format = "@"
                cell.alignment = al_c
                if not is_p and not is_tech and ci == 7 + off:
                    cell.font = font_code
            elif ci in (1, 2, 6 + off, 10 + off, 11 + off, 12 + off) or (has_extra_tag and ci == 3):
                cell.alignment = al_c
            else:
                cell.alignment = al_l

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(hdrs))}{len(rows_data) + 4}"

    if has_extra_tag:
        widths = [8, 10, 22, 42, 15, 44, 9, 16, 48, 20, 11, 9, 12, 42]
    else:
        widths = [8, 12, 42, 15, 44, 9, 16, 48, 20, 11, 9, 12, 42]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w


ws_con = wb_out.create_sheet("Mapping_Cong_Ty_Con")
write_mapping_sheet(
    ws_con,
    "BẢNG MAPPING TÀI KHOẢN 33 CÔNG TY CON VỚI GROUP COA HPG (BẢN FINAL 15.12.26)",
    "Nguồn: GroupCoA_HPG 15.12.26 (Final).xlsx (452 TK) | Tách riêng khối Công ty Con | TK Mẹ đánh dấu ✔",
    sub_rows,
    has_extra_tag=False,
    hdr_fill=fill_hdr,
)

ws_lk = wb_out.create_sheet("Mapping_Cong_Ty_Lien_Ket")
write_mapping_sheet(
    ws_lk,
    "BẢNG MAPPING TÀI KHOẢN 21 CÔNG TY LIÊN KẾT (B00) VỚI GROUP COA HPG (BẢN FINAL 15.12.26)",
    "Nguồn: GroupCoA_HPG 15.12.26 (Final).xlsx (452 TK) & B00 - công ty liên kết.xls | Tách riêng khối Công ty Liên kết",
    lk_rows,
    has_extra_tag=True,
    hdr_fill=fill_hdr_lk,
)

# ── SHEET 4: Bao_Cao_Thieu_TK_Bat_Buoc ──
ws_rep = wb_out.create_sheet("Bao_Cao_Thieu_TK_Bat_Buoc")
ws_rep.views.sheetView[0].showGridLines = True
ws_rep["A1"] = "BÁO CÁO RÀ SOÁT THIẾU TÀI KHOẢN BẮT BUỘC PHẢI CÓ — 33 CÔNG TY CON HPG"
ws_rep["A1"].font = font_title
ws_rep["A2"] = (
    f"Căn cứ đối chiếu: {total_mandatory} TK có Loại TK = 'TK Bắt buộc phải có' (Cột C file GroupCoA_HPG 15.12.26 (Final).xlsx) "
    f"vs kết quả ánh xạ trên Sheet Mapping_Cong_Ty_Con | Tổng lượt thiếu: {len(sub_req_details):,} lượt"
)
ws_rep["A2"].font = font_sub

fill_red_soft = PatternFill("solid", fgColor="FCE4D6")
font_red_bold = Font(name="Arial", size=9, bold=True, color="9C0006")
fill_orange_soft = PatternFill("solid", fgColor="FFF2CC")
font_orange_bold = Font(name="Arial", size=9, bold=True, color="7F6000")
fill_green_soft = PatternFill("solid", fgColor="E2EFDA")
font_green_bold = Font(name="Arial", size=9, bold=True, color="274E13")
fill_hdr_rep = PatternFill("solid", fgColor="833C0C")

# Table 1 on Bao_Cao_Thieu_TK_Bat_Buoc: By Subsidiary (33 companies)
ws_rep.cell(4, 1, "BẢNG 1: TỔNG HỢP TÌNH TRẠNG THIẾU 50 TK BẮT BUỘC THEO TỪNG CÔNG TY CON (SẮP XẾP GIẢM DẦN THEO SỐ TK THIẾU)").font = font_sec
rep_t1_hdrs = [
    "STT", "Mã ĐVCS", "Tên Công ty Con", "Tổng TK trên PMKT",
    f"Số TK Bắt buộc Đã có (/{total_mandatory})", "Số TK Bắt buộc Thiếu",
    "Tỷ lệ Đáp ứng (%)", "Mức độ Cần bổ sung", "Danh sách Mã TK Bắt buộc đang thiếu"
]
ws_rep.row_dimensions[5].height = 28
for ci, h in enumerate(rep_t1_hdrs, 1):
    c = ws_rep.cell(5, ci, h)
    c.font = font_hdr
    c.fill = fill_hdr_rep
    c.alignment = al_c
    c.border = bdr_hdr

r_rep = 6
for idx, item in enumerate(sub_req_summary, 1):
    if item["miss"] >= 35:
        muc_do, f_badge, fnt_badge = "🔴 Rất cao (>=35 TK)", fill_red_soft, font_red_bold
    elif item["miss"] >= 28:
        muc_do, f_badge, fnt_badge = "🟠 Cao (28-34 TK)", fill_orange_soft, font_orange_bold
    else:
        muc_do, f_badge, fnt_badge = "🟡 Trung bình (<28 TK)", fill_green_soft, font_green_bold

    vals = [
        idx, item["ma_dvcs"], item["ten_cty"], item["tong_tk_pmkt"],
        item["have"], item["miss"], item["rate"], muc_do, item["miss_list_str"],
    ]
    for ci, v in enumerate(vals, 1):
        c = ws_rep.cell(r_rep, ci, v)
        c.font = font_reg
        c.border = bdr_cell
        if idx % 2 == 0:
            c.fill = fill_zebra
        if ci in (1, 2):
            c.alignment = al_c
        elif ci in (3, 9):
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif ci in (4, 5, 6):
            c.alignment = al_r
            c.number_format = "#,##0"
            if ci == 6:
                c.fill = fill_red_soft
                c.font = font_red_bold
        elif ci == 7:
            c.alignment = al_r
            c.number_format = "0.0%"
        elif ci == 8:
            c.alignment = al_c
            c.fill = f_badge
            c.font = fnt_badge
    ws_rep.row_dimensions[r_rep].height = 30
    r_rep += 1

# Total row Table 1
for ci in range(1, 10):
    c = ws_rep.cell(r_rep, ci)
    c.font = font_bold
    c.fill = fill_subhdr
    c.border = bdr_hdr
ws_rep.cell(r_rep, 1, f"TỔNG CỘNG / TRUNG BÌNH ({len(sub_req_summary)} CÔNG TY CON)").alignment = al_c
ws_rep.merge_cells(start_row=r_rep, start_column=1, end_row=r_rep, end_column=3)
for ci, fmt in [(4, "#,##0"), (5, "#,##0"), (6, "#,##0")]:
    ltr = get_column_letter(ci)
    c = ws_rep.cell(r_rep, ci, f"=SUM({ltr}6:{ltr}{r_rep-1})")
    c.alignment = al_r
    c.number_format = fmt
c_avg = ws_rep.cell(r_rep, 7, f"=AVERAGE(G6:G{r_rep-1})")
c_avg.alignment = al_r
c_avg.number_format = "0.0%"
ws_rep.cell(r_rep, 8, f"TB thiếu: {len(sub_req_details)/len(sub_req_summary):.1f} TK/đơn vị").alignment = al_c

# Table 2 on Bao_Cao_Thieu_TK_Bat_Buoc: By Mandatory Account (50 accounts)
r_t2 = r_rep + 3
ws_rep.cell(r_t2, 1, "BẢNG 2: THỐNG KÊ THEO TỪNG TÀI KHOẢN BẮT BUỘC PHẢI CÓ (50 TK) TRÊN 33 CÔNG TY CON").font = font_sec
r_t2_h = r_t2 + 1
rep_t2_hdrs = [
    "STT", "Mã TK Bắt buộc", "Tên Tài khoản Bắt buộc (GroupCoA Final)", "Thuộc tính",
    "Bên Dư", "Số Cty Con Đã có (/33)", "Số Cty Con Đang thiếu", "Tỷ lệ Thiếu (%)",
    "Danh sách Mã ĐVCS đang thiếu"
]
ws_rep.row_dimensions[r_t2_h].height = 28
for ci, h in enumerate(rep_t2_hdrs, 1):
    c = ws_rep.cell(r_t2_h, ci, h)
    c.font = font_hdr
    c.fill = fill_hdr
    c.alignment = al_c
    c.border = bdr_hdr

r_cur2 = r_t2_h + 1
for idx, item in enumerate(acc_req_summary, 1):
    vals = [
        idx, item["ma_tk"], item["ten_tk"], item["tt"], item["ben_du"],
        item["have_cnt"], item["miss_cnt"], item["miss_rate"], item["miss_dvcs_str"],
    ]
    for ci, v in enumerate(vals, 1):
        c = ws_rep.cell(r_cur2, ci, v)
        c.font = font_reg
        c.border = bdr_cell
        if idx % 2 == 0:
            c.fill = fill_zebra
        if ci == 2:
            c.number_format = "@"
            c.font = font_code
            c.alignment = al_c
        elif ci in (1, 4, 5):
            c.alignment = al_c
        elif ci in (3, 9):
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif ci in (6, 7):
            c.alignment = al_r
            c.number_format = "#,##0"
            if ci == 7 and v > 0:
                c.fill = fill_red_soft
                c.font = font_red_bold
            elif ci == 7 and v == 0:
                c.fill = fill_green_soft
                c.font = font_green_bold
        elif ci == 8:
            c.alignment = al_r
            c.number_format = "0.0%"
    ws_rep.row_dimensions[r_cur2].height = 26
    r_cur2 += 1

for ci in range(1, 10):
    c = ws_rep.cell(r_cur2, ci)
    c.font = font_bold
    c.fill = fill_subhdr
    c.border = bdr_hdr
ws_rep.cell(r_cur2, 1, f"TỔNG CỘNG ({len(acc_req_summary)} TK BẮT BUỘC)").alignment = al_c
ws_rep.merge_cells(start_row=r_cur2, start_column=1, end_row=r_cur2, end_column=5)
for ci, fmt in [(6, "#,##0"), (7, "#,##0")]:
    ltr = get_column_letter(ci)
    c = ws_rep.cell(r_cur2, ci, f"=SUM({ltr}{r_t2_h+1}:{ltr}{r_cur2-1})")
    c.alignment = al_r
    c.number_format = fmt
c_avg2 = ws_rep.cell(r_cur2, 8, f"=AVERAGE(H{r_t2_h+1}:H{r_cur2-1})")
c_avg2.alignment = al_r
c_avg2.number_format = "0.0%"

for ci, w in [(1, 7), (2, 15), (3, 46), (4, 15), (5, 16), (6, 17), (7, 16), (8, 22), (9, 72)]:
    ws_rep.column_dimensions[get_column_letter(ci)].width = w

# ── SHEET 5: Chi_Tiet_Thieu_TK_Bat_Buoc ──
ws_det = wb_out.create_sheet("Chi_Tiet_Thieu_TK_Bat_Buoc")
ws_det.views.sheetView[0].showGridLines = True
ws_det["A1"] = "CHI TIẾT TÀI KHOẢN BẮT BUỘC PHẢI CÓ CÁC CÔNG TY CON ĐANG THIẾU"
ws_det["A1"].font = font_title
ws_det["A2"] = (
    f"Liệt kê đầy đủ {len(sub_req_details):,} lượt tài khoản thiếu trên 33 Công ty Con "
    f"(đối chiếu từ {total_mandatory} TK 'TK Bắt buộc phải có' tại Cột C file GroupCoA_HPG 15.12.26 (Final).xlsx)"
)
ws_det["A2"].font = font_sub

det_hdrs = [
    "STT", "Mã ĐVCS", "Tên Công ty Con", "Mã TK Bắt buộc Thiếu",
    "Tên Tài khoản Bắt buộc (GroupCoA Final)", "Thuộc tính", "Bên Dư", "Kỳ hạn",
    "Khuyến nghị xử lý"
]
ws_det.row_dimensions[4].height = 28
for ci, h in enumerate(det_hdrs, 1):
    c = ws_det.cell(4, ci, h)
    c.font = font_hdr
    c.fill = fill_hdr_rep
    c.alignment = al_c
    c.border = bdr_hdr

for idx, item in enumerate(sub_req_details, 1):
    rn = idx + 4
    vals = [
        idx, item["ma_dvcs"], item["ten_cty"], item["ma_tk"],
        item["ten_tk"], item["tt"], item["ben_du"], item["ky_han"], item["note"],
    ]
    for ci, v in enumerate(vals, 1):
        c = ws_det.cell(rn, ci, v)
        c.font = font_reg
        c.border = bdr_cell
        if idx % 2 == 0:
            c.fill = fill_zebra
        if ci == 4:
            c.number_format = "@"
            c.font = font_code
            c.fill = fill_red_soft
            c.alignment = al_c
        elif ci in (1, 2, 6, 7, 8):
            c.alignment = al_c
        else:
            c.alignment = al_l

ws_det.freeze_panes = "A5"
ws_det.auto_filter.ref = f"A4:I{len(sub_req_details) + 4}"
for ci, w in [(1, 8), (2, 12), (3, 44), (4, 18), (5, 52), (6, 11), (7, 9), (8, 12), (9, 48)]:
    ws_det.column_dimensions[get_column_letter(ci)].width = w

os.makedirs(os.path.dirname(OUT_FILE), exist_ok=True)
wb_out.save(OUT_FILE)
print(f"SAVED: {OUT_FILE}")
