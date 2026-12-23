# Quy Chuẩn Hệ Thống Tài Khoản Kế Toán Doanh Nghiệp Theo Thông Tư 99/2025/TT-BTC

Tài liệu này tóm lược danh mục tài khoản kế toán chuẩn mực, thuộc tính tài chính và nguyên tắc áp dụng theo **Thông tư 99/2025/TT-BTC** áp dụng trong Skill `group-coa-generator`.

---

## 1. Phân Loại Thuộc Tính & Bên Dư Chuẩn

| Loại Tài Khoản | Mã Bắt Đầu | Thuộc Tính (`loai`) | Bên Dư Mặc Định (`dr_cr`) | Phân Loại Trên BCTC |
| :--- | :---: | :---: | :---: | :--- |
| **Tài sản Ngắn hạn** | `1xx` | `A` (Asset) | `Dr` (Dư Nợ) | Bảng CĐKT (Mục Tài sản ngắn hạn) |
| **Tài sản Dài hạn** | `2xx` | `A` (Asset) | `Dr` (Dư Nợ) / `Cr` (Khấu hao/Dự phòng) | Bảng CĐKT (Mục Tài sản dài hạn) |
| **Nợ Phải trả** | `3xx` | `L` (Liability) | `Cr` (Dư Có) / `Dr` (Trả trước) | Bảng CĐKT (Mục Nợ phải trả) |
| **Vốn Chủ sở hữu** | `4xx` | `E` (Equity) | `Cr` (Dư Có) / `Dr` (Cổ phiếu quỹ) | Bảng CĐKT (Mục Vốn CSH) |
| **Doanh thu** | `5xx` | `R` (Revenue) | `Cr` (Dư Có) / `Dr` (Giảm trừ DT) | Báo cáo Kết quả HĐKD (P&L) |
| **Chi phí SXKD** | `6xx` | `Exp` (Expense) | `Dr` (Dư Nợ) | Báo cáo Kết quả HĐKD (P&L) |
| **Thu nhập khác** | `7xx` | `R` (Revenue) | `Cr` (Dư Có) | Báo cáo Kết quả HĐKD (P&L) |
| **Chi phí khác & Thuế** | `8xx` | `Exp` (Expense) | `Dr` (Dư Nợ) | Báo cáo Kết quả HĐKD (P&L) |
| **Xác định KQKD** | `9xx` | `Exp` (Expense) | `Dr` (Dư Nợ) | Bút toán kết chuyển cuối kỳ |

---

## 2. Danh Sách Chuyển Đổi Từ Chế Độ Cũ (TT200 / QĐ 15) Sang TT99

| Mã Cũ (TT200) | Tên Tài Khoản Cũ | Mã Mới (TT99) | Tên Tài Khoản Mới Chuẩn Hóa |
| :---: | :--- | :---: | :--- |
| `129` | Dự phòng giảm giá đầu tư tài chính | **`229`** | Dự phòng tổn thất tài sản (Dự phòng giảm giá ĐTTC) |
| `139` | Dự phòng phải thu khó đòi | **`229`** | Dự phòng tổn thất tài sản (Dự phòng phải thu) |
| `159` | Dự phòng giảm giá hàng tồn kho | **`229`** | Dự phòng tổn thất tài sản (Dự phòng giảm giá HTK) |
| `223` | Đầu tư vào công ty liên kết | **`222`** | Đầu tư vào công ty liên doanh, liên kết |
| `311` | Vay ngắn hạn | **`341`** | Vay và nợ thuê tài chính (Ngắn hạn: `3411`) |
| `315` | Nợ dài hạn đến hạn trả | **`341`** | Vay và nợ thuê tài chính (`34110110` / `34110120`) |
| `332` | Phải trả nội bộ về vốn kinh doanh | **`336`** | Phải trả nội bộ (`33610010`) |
| `342` | Nợ dài hạn | **`341`** | Vay và nợ thuê tài chính (Dài hạn: `3412`) |
| `431` | Quỹ khen thưởng, phúc lợi | **`353`** | Quỹ khen thưởng, phúc lợi (`3531`, `3532`, `3533`) |
| `451` | Quỹ quản lý cấp trên | **`418`** | Các quỹ khác thuộc vốn chủ sở hữu (`41810010`) |
| `512` | Doanh thu bán hàng nội bộ | **`511`** | Doanh thu bán hàng và cung cấp dịch vụ |
| `611` | Mua hàng (Phương pháp KKĐK) | **`621` / `632`** | Chi phí nguyên vật liệu trực tiếp / Giá vốn |
| `631` | Giá thành sản xuất (KKĐK) | **`632`** | Giá vốn hàng bán |
