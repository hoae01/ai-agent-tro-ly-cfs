---
name: reconcile-finance-report
description: Tự động hóa quy trình đối soát báo cáo tài chính (PL Reconcile và BS Reconcile) giữa dữ liệu gốc CFS (CFS PL Raw, CFS BS Raw) và báo cáo đơn vị/Hà Nội (P&L_6th, BS 300626), chuẩn hóa mã chỉ tiêu theo chuẩn CFS (như 411a -> 411a -  ), chuẩn hóa dòng tiêu đề mã đơn vị linh hoạt theo từng dự án (VIMC, BCons, OAG...), lập công thức INDEX/MATCH quy đổi sang sheet PL VIMC / BS VIMC và tạo công thức chênh lệch cho sheet Reconcile PL / Reconcile BS.
---

# Hướng dẫn sử dụng Skill Đối soát Báo cáo Tài chính (Reconcile Finance Report)

Skill này tự động hóa toàn bộ quy trình so sánh, quy đổi và tính toán chênh lệch Báo cáo Kết quả Kinh doanh (P&L Reconcile) và Báo cáo Tình hình Tài chính (BS Reconcile) giữa hệ thống CFS và Báo cáo hợp nhất đơn vị.

> [!IMPORTANT]
> **Quy tắc Chuẩn hóa Mã chỉ tiêu theo CFS Standard**:
> Mã chỉ tiêu trên báo cáo tự lập của đơn vị/Hà Nội (`BS 300626`, `P&L_6th`) thường có sự sai lệch nhỏ về ký tự so với hệ thống CFS (ví dụ: đơn vị ghi `411a`, `411b`, `420a`, `420b` nhưng CFS ghi `411a -  `, `411b -  `, `420a -  `, `420b -  `).
> **Bắt buộc phải chuẩn hóa đồng bộ mã chỉ tiêu của báo cáo đơn vị theo đúng nguyên dạng mã chỉ tiêu trên báo cáo CFS** trước khi lập công thức tra cứu `INDEX/MATCH`.

> [!NOTE]
> **Quy định Ánh xạ Đơn vị Theo Dự án (Project-Specific Mapping)**:
> Mỗi dự án (VIMC, BCons, OAG...) sẽ có danh sách mã đơn vị và quy định ánh xạ riêng. Skill này được thiết kế linh hoạt cho phép lựa chọn dự án (`--project VIMC`) hoặc truyền tệp ánh xạ cấu hình JSON (`--mapping-file`).

---

## 💡 Khi nào kích hoạt Skill
Kích hoạt skill này khi người dùng yêu cầu:
- "đối soát báo cáo tài chính PL/BS cho VIMC / BCons / OAG"
- "chạy reconcile báo cáo tài chính"
- "convert sheet P&L_6th / BS 300626 sang PL VIMC / BS VIMC"
- "tính chênh lệch Reconcile PL / Reconcile BS"
- "chuẩn hóa mã chỉ tiêu 411a / 411b theo CFS"

---

## 📌 Bảng ánh xạ Mã đơn vị Dự án VIMC (VIMC Unit Mapping Rules)

Khi chạy dự án **VIMC**, Dòng 3 của sheet dữ liệu nguồn (`BS 300626`, `P&L_6th`) được chuẩn hóa theo bảng sau:

| Tên Đơn vị trên Báo cáo nguồn (VIMC) | Mã Đơn vị chuẩn (Kỳ này) | Cột tương ứng |
| :--- | :--- | :--- |
| Cảng Sài Gòn | `SGN_PORT.CSKỳ này` | Col C |
| Cảng Cam Ranh | `CCR.CSKỳ này` | Col D |
| Cảng Hải Phòng | `PHP.CSKỳ này` | Col E |
| Cảng Đà Nẵng | `DNG_PORT.CSKỳ này` | Col F |
| Cảng Nghệ Tĩnh | `CNT_PORTKỳ này` | Col G |
| Cảng Cần Thơ | `CCT.CSKỳ này` | Col H |
| Cảng Quy Nhơn | `QN_PORT.CSKỳ này` | Col I |
| TRANSVINA | `TRANSVINA.CSKỳ này` | Col J |
| HAUGIANG | `VIMC_HG.CSKỳ này` | Col K |
| Công ty mẹ CP / Công ty mẹ | `VIMC.HO.CSKỳ này` | Col L |
| VOSCO | `VOS.CSKỳ này` | Col M |
| VINASHIP | `VINASHIP.CSKỳ này` | Col N |
| BISCO | `BiscoKỳ này` | Col O |
| VIMC LINES (HN) / VIMC LINES | `VIMC_LINES.CSKỳ này` | Col P |
| VOSA | `VOSA.CSKỳ này` | Col Q |
| VIMC Logistics / VNL Logistics | `VIMC_LOG.CSKỳ này` | Col R |
| VINABRIGE / VINABRIDGE | `VNB.CSKỳ này` | Col S |
| Cảng Cái Lân | `CPIKỳ này` | Col T |
| VML Nha Trang / Vinalines Nha Trang | `VNL_NTKỳ này` | Col U |
| Hợp nhất / Tổng cộng sau bù trừ | `VIMC.CSKỳ này` | Col Y |
| Cột Điều chỉnh ADJ | `ADJ@VIMC.CSKỳ này` | Col Z (Formula: `=Y{row}-V{row}`) |

*Ghi chú: Với các dự án khác (BCons, OAG...), Agent sẽ đọc cấu hình tệp mapping JSON hoặc nhận chỉ định dự án để áp dụng bảng ánh xạ tương ứng.*

---

## ⚙️ Cấu trúc Công thức Excel & Chuẩn hóa dữ liệu

### 1. Chuẩn hóa Mã chỉ tiêu (Line Code Normalization)
- Loại bỏ khoảng trắng thừa và dấu gạch ngang rác ở cuối mã (`.rstrip('-').strip().lower()`) để đối chiếu giữa báo cáo đơn vị và CFS.
- Ghi đè lại mã chỉ tiêu chuẩn của CFS vào cột mã chỉ tiêu của sheet báo cáo đơn vị (`BS 300626` Col B, `P&L_6th` Col C).

### 2. Sheet `PL VIMC` và Sheet `BS VIMC` (hoặc tên sheet quy đổi tương ứng)
- **Dòng 4 (Header ghép mã và kỳ)**: `=E5&E6`, `=F5&F6` ... cho các cột E đến AT.
- **Dòng dữ liệu chỉ tiêu (Dòng 7 đến cuối table)**:
  - Cho sheet `BS VIMC`:
    ```excel
    =IFERROR(INDEX('BS 300626'!$B$3:$Z$149, MATCH('BS VIMC'!$C{row}, 'BS 300626'!$B$3:$B$149, 0), MATCH('BS VIMC'!{col}$4, 'BS 300626'!$B$3:$Z$3, 0)), )
    ```
  - Cho sheet `PL VIMC`:
    ```excel
    =IFERROR(INDEX('P&L_6th'!$C$3:$AD$29, MATCH('PL VIMC'!$C{row}, 'P&L_6th'!$C$3:$C$29, 0), MATCH('PL VIMC'!{col}$4, 'P&L_6th'!$C$3:$AD$3, 0)), )
    ```

### 3. Sheet `Reconcile PL` và Sheet `Reconcile BS`
- **Dòng dữ liệu chỉ tiêu (Dòng 7 đến cuối table)**:
  - Cho `Reconcile BS`: `='CFS BS Raw'!{col}{row} - 'BS VIMC'!{col}{row}`
  - Cho `Reconcile PL`: `='CFS PL Raw'!{col}{row} - 'PL VIMC'!{col}{row}`

---

## 🚀 Quy trình Thực hiện (Workflow)

### Bước 1: Chạy Script tự động hóa
Sử dụng script Python đi kèm:
```powershell
# Chạy cho dự án VIMC (tự động chuẩn hóa mã chỉ tiêu + ánh xạ đơn vị VIMC)
python ".agents/skills/reconcile-finance-report/scripts/reconcile_finance_report.py" --input "path/to/So sanh CFS _ HN q2.xlsx" --output "path/to/Output/So sanh CFS _ HN q2.xlsx" --project VIMC
```

### Bước 2: Recalculate bằng Excel Engine
Mở file bằng `win32com.client` trên Windows để Excel tự động tính toán lại toàn bộ bộ đệm công thức và lưu file.

### Bước 3: Tổng hợp báo cáo danh sách chênh lệch lớn nhất
Trích xuất các ô có chênh lệch khác 0 tại sheet `Reconcile BS` / `Reconcile PL`, sắp xếp giảm dần theo giá trị tuyệt đối chênh lệch và hiển thị top 15 chênh lệch trọng điểm cho người dùng.
