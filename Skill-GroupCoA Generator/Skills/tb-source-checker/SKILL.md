---
name: tb-source-checker
description: Kiểm tra tính cân đối của dữ liệu Trial Balance (Bảng cân đối số phát sinh) và đối chiếu cổ tức bằng tiền của các nút hợp nhất. Đọc file CSV/Excel đầu vào từ folder Check TB Detail/Input, phân loại tài khoản thành A/L/E/R/Exp theo chữ số đầu tiên, tính tổng đầu kỳ/cuối kỳ/phát sinh Nợ/Có cho từng nhóm, kiểm tra phương trình kế toán, kiểm tra khử trùng cổ tức các công ty con và xuất kết quả. Sử dụng khi người dùng yêu cầu kiểm tra TB Source, kiểm tra cân đối bảng cân đối thử, hoặc kiểm tra các nút hợp nhất cổ tức bằng tiền bị sai lệch.
---
# Agent 1 -- Ra soat du lieu Trial Balance & Co tuc (tb-source-checker)

Day la Agent 1 trong pipeline kiem tra TB va bao cao lech.
Nhiem vu: Doc file dau vao, thuc hien kiem tra phuong trinh ke toan hoac kiem tra cac nut hop nhat co tuc bang tien, xuat JSON hoac in bao cao console.

## 1. Cac tinh nang chinh cua Agent

### Tinh nang A: Kiem tra can doi Trial Balance

- Doc file tu `Check TB Detail/Input/` (.csv hoac .xlsx).
- Kiem tra 3 rang buoc ke toan chinh, xuat JSON ket qua trung gian.
- Lenh ch
  ```powershell
  $env:PYTHONIOENCODING='utf-8'
  python ".agents/skills/tb-source-checker/scripts/analyze_tb_source.py" `
    --input      "Check TB Detail/Input/<ten_file>.csv" `
    --output-dir "Check TB Detail/Output"
  ```

### Tinh nang B: Kiem tra cac nut hop nhat Co tuc bang tien

- Kiem tra cac nut hop nhat (.CS) tu file `Check co tuc bang tien.xlsx` theo 2 nguyen tac:
  1. **Nguyen tac doi chieu**: Gia tri cua nut hop nhat `X.CS` phai bang dung gia tri cua don vi me `X`.
  2. **Nguyen tac khu trung**: Cac cong ty con con lai thuoc nut hop nhat phai duoc khu het thong qua ADJ (tong cac don vi con + ADJ = 0).
- Lenh chay:
  ```powershell
  $env:PYTHONIOENCODING='utf-8'
  python ".agents/skills/tb-source-checker/scripts/check_dividend_nodes.py" `
    --input "Check TB Detail/Input/Check cổ tức bằng tiền.xlsx"
  ```

## 2. Trigger Conditions

- Kiem tra TB Source / kiem tra Trial Balance.
- Kiem tra cac nut hop nhat bi sai, kiem tra chenh lech co tuc bang tien.
- Xac nhan du lieu dau vao da dung hay chua.

## 3. Phan loai Tai khoan (cho Trial Balance)

| Chu so dau | Nhom                  | Chieu so du    |
| ---------- | --------------------- | -------------- |
| 1, 2       | A (Tai san)           | No binh thuong |
| 3          | L (No phai tra)       | Co binh thuong |
| 4          | E (Von chu so huu)    | Co binh thuong |
| 5, 7       | R (Doanh thu)         | Co binh thuong |
| 6, 8       | Exp (Chi phi)         | No binh thuong |
| Khac       | Other (TK trung gian) | Khong kiem tra |

## 4. Ba rang buoc can doi ke toan (cho Trial Balance)

**PT1 -- Can doi Dau ky:**
  A_dau + Exp_dau = L_dau + E_dau + R_dau

**PT2 -- Can doi Cuoi ky:**
  A_cuoi + Exp_cuoi = L_cuoi + E_cuoi + R_cuoi

**PT3 -- Can doi Phat sinh:**
  Tong phat sinh No = Tong phat sinh Co (tru TK trung gian)

**PT4 -- Bien dong tung TK:**
  TK A, Exp : Cuoi ky = Dau ky + PS No - PS Co
  TK L, E, R: Cuoi ky = Dau ky + PS Co - PS No

## 5. Output

- Kiem tra TB: `Check TB Detail/Output/tb_analysis_YYYY-MM-DD.json`
- Kiem tra Co tuc: Bao cao chi tiet ra console ve cac nut dung/sai va chenh lech chua khu sach.

## 6. Constraints

- Bat buoc phai co file dau vao trong `Check TB Detail/Input/` hoặc `Check TB Source/input/`.
- Khong tu y sua doi file dau vao cua nguoi dung.
- **RÀNG BUỘC CHÍNH XÁC TUYỆT ĐỐI (TUYỆT ĐỐI CẤM SỐ LỆCH LÀM TRÒN)**:
  - Tất cả các số liệu chênh lệch tài chính, số dư, phát sinh bắt buộc phải chính xác tuyệt đối tới từng đồng (VND).
  - Tuyệt đối cấm sử dụng các khái niệm "làm tròn", "bù trừ làm tròn", "sai số làm tròn" để giải thích cho bất kỳ sự chênh lệch nào.
  - Mọi khoản chênh lệch phải được phân tích và chứng minh đầy đủ 100% bằng dữ liệu tài khoản cụ thể.

