---
name: tb-discrepancy-reporter
description: Sinh bao cao Excel chi tiet cac khoan lech tu ket qua JSON phan tich Trial Balance cua Agent 1 (tb-source-checker). Doc file tb_analysis_*.json tu Check TB Detail/Output, tao file Excel 4 sheet chuyen nghiep voi day du chi tiet TK lech, ket qua kiem tra phuong trinh ke toan va tong hop theo nhom tai khoan. Su dung sau khi da chay tb-source-checker.
---

# Agent 2 -- Bao cao Khoan Lech Trial Balance (tb-discrepancy-reporter)

Day la Agent 2 trong pipeline kiem tra TB 2 buoc.
Nhiem vu: Doc JSON tu Agent 1, sinh bao cao Excel 4 sheet day du tai Check TB Detail/Output/.

## Luong du lieu

```
Check TB Detail/Output/tb_analysis_YYYY-MM-DD.json  -->  [Agent 2: Bao cao]  -->  Check TB Detail/Output/TB_Report_YYYY-MM-DD.xlsx
```

## 1. Muc tieu
- Doc file JSON phan tich tu Agent 1 (tb-source-checker).
- Sinh bao cao Excel 4 sheet chuyen nghiep voi dinh dang ro rang.
- Luu ket qua vao `Check TB Detail/Output/` ma khong anh huong den du lieu Input.

## 2. Trigger Conditions
- Can tao bao cao Excel sau khi da ra soat du lieu (sau khi chay Agent 1).
- Can bao cao day du chi tiet cac khoan lech, phan loai TK, ket qua kiem tra PT.
- Nguoi dung yeu cau: "tao bao cao", "sinh Excel", "bao cao khoan lech TB".

## 3. Noi dung bao cao Excel (4 sheet)

| Sheet | Noi dung |
|---|---|
| **Tong hop** | Tong dau ky, cuoi ky, PS No/Co theo 6 nhom (A, L, E, R, Exp, Other) + dong tong |
| **Kiem tra PT** | Ket qua PASS/FAIL cua 4 phuong trinh ke toan, chenh lech cu the |
| **Chi tiet TK** | Toan bo danh sach TK: nhom, chieu so du, so lieu dau/cuoi ky, co OK/LECH |
| **TK lech so du** | Chi cac TK bi lech, sap xep giam dan theo |chenh lech|, highlight mau do |

## 4. Chay Script

### Truong hop 1 -- Chi dinh ro file JSON:
```powershell
$env:PYTHONIOENCODING='utf-8'
python ".agents/skills/tb-discrepancy-reporter/scripts/generate_tb_report.py" `
  --json       "Check TB Detail/Output/tb_analysis_YYYY-MM-DD.json" `
  --output-dir "Check TB Detail/Output"
```

### Truong hop 2 -- Tu dong tim JSON moi nhat:
```powershell
$env:PYTHONIOENCODING='utf-8'
python ".agents/skills/tb-discrepancy-reporter/scripts/generate_tb_report.py" `
  --auto-find `
  --search-dir "Check TB Detail/Output"
```

## 5. Output
- File Excel: `Check TB Detail/Output/TB_Report_<ten_nguon>_YYYY-MM-DD.xlsx`
- File Input va JSON trung gian khong bi thay doi.

## 6. Constraints
- Bat buoc phai co file JSON tu Agent 1 truoc khi chay.
- Khong sua doi file dau vao nguon (Input/).
- Khong ghi de file JSON trung gian.
- Neu khong tim thay JSON, bao loi va yeu cau chay Agent 1 truoc.

## 7. Vi du su dung day du (2-step pipeline)
```
# Buoc 1: Ra soat du lieu
python ".agents/skills/tb-source-checker/scripts/analyze_tb_source.py"
  --input "Check TB Detail/Input/trial_balance_thang7.csv"

# Buoc 2: Sinh bao cao
python ".agents/skills/tb-discrepancy-reporter/scripts/generate_tb_report.py"
  --auto-find
```
