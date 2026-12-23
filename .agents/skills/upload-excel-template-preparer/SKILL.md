---
name: upload-excel-template-preparer
description: Tự động chuẩn bị hàng loạt file Upload Template Excel cho CFS theo từng đơn vị thành viên (công ty con và công ty liên kết) từ mẫu Upload Template gốc, GroupCoA, file Mapping GroupCoA vs SubsidiariesCoA và danh sách các bộ CoA cần tạo. Bảo toàn nguyên vẹn template gốc (chỉ cập nhật cột A, B, G, H, I, J sheet TrialBal), tự động khử trùng mã TK khi gộp nhiều đơn vị con dùng chung CoA, đọc được cả file đang mở trong Excel và kiểm tra chéo tính toàn vẹn dữ liệu.
---

# Hướng dẫn Skill: Chuẩn bị Template Upload Excel cho CFS (`upload-excel-template-preparer`)

Skill này tự động hóa việc nhân bản và cập nhật danh mục tài khoản `TrialBal` cho từng file Upload Template Excel của từng đơn vị trong hệ thống CFS mà **không chỉnh sửa file template gốc**.

---

## 1. Dữ liệu Đầu vào Bắt buộc (Input)

Trước khi chạy script, **luôn kiểm tra sự tồn tại đầy đủ của 4 file Excel đầu vào** (không dùng dữ liệu cũ/cache nếu thiếu file):

1. **GroupCoA**: File Hệ thống Tài khoản Tập đoàn (ví dụ: `GroupCoA_HPG 15.12.26 (Final).xlsx`).
2. **Mapping GroupCoA vs SubsidiariesCoA**: File ánh xạ tài khoản Tập đoàn vs Đơn vị thành viên (ví dụ: `Mapping_HPG_CoA_Tap_doan_22.12.26.xlsx`), gồm các sheet:
   - `CoA Tập đoàn` (dùng kiểm tra chéo mã TK Tập đoàn hợp lệ)
   - `Mapping_Cong_Ty_Con`
   - `Mapping_Cong_Ty_Lien_Ket`
3. **Danh sách các Template cần tạo**: File Excel chứa cột `Tên đơn vị` / `Mã ĐVCS` (ví dụ: `Danh sách các bộ CoA cần tạo Template Upload.xlsx`).
4. **Mẫu Upload Template**: File mẫu chuẩn CFS (ví dụ: `01.CFS_HPG_G3A_UploadTemplate.xlsx`). **Tuyệt đối không chỉnh sửa file này.**

---

## 2. Quy tắc Nghiệp vụ & Kỹ thuật (Workflow)

1. **Bảo toàn tuyệt đối Template gốc**:
   - Tạo bản sao độc lập cho từng đơn vị vào thư mục `Output/`.
   - Ghi nhận và đối chiếu mã băm `SHA-256` trước và sau khi chạy để chứng minh file mẫu không bị tác động.
   - Không sửa các sheet khác (`Mô tả dữ liệu`, `Rule`, `Mapping`, `Check`, `GroupCoA_HPG`, `Sales`, `Purchase`, `AR`, `AP`).
2. **Cập nhật phẫu thuật (Surgical XML Update) trên sheet `TrialBal`**:
   - Chỉ cập nhật dữ liệu trong sheet `TrialBal`, giữ nguyên toàn bộ style, màu ô, định dạng số, độ rộng cột, conditional formatting (`duplicateValues` cột A), `definedNames`, `customXml` và `externalLinks`.
   - Chi tiết từng cột trong `TrialBal` (từ dòng `2` trở đi):
     - **Cột A (`Account`)**: `Mã TK Đơn vị` — ghi dạng text (`inlineStr` + format `@` của template) để bảo toàn số 0 đầu và mã có dấu chấm.
     - **Cột B (`Account name`)**: `Tên TK Đơn vị` — ghi dạng text (`inlineStr`).
     - **Cột C, D, E (`OpeningValue`, `DrValue`, `CrValue`)**: `0`.
     - **Cột F (`ClosingValue`)**: Giữ công thức chuẩn `=IF(G{r}="Dr",C{r}+D{r}-E{r},C{r}+E{r}-D{r})`.
     - **Cột G (`Để tính ClosingValue`)**: Giá trị trực tiếp `Bên Dư` (`Dr` / `Cr`) từ sheet Mapping (tránh lỗi `#N/A` do công thức VLOOKUP cũ chỉ trỏ về sheet `Mapping` của đơn vị mẫu `G3A`).
     - **Cột H (`AcctType`)**: Giá trị trực tiếp `Thuộc tính` (`A` / `L` / `E` / `R` / `Exp`) từ sheet Mapping.
     - **Cột I (`ValidMovement`)**: Giữ công thức chuẩn kiểm tra phát sinh khớp với số dòng `{r}`:
       `=IF($A{r}<>"",IF(OR($H{r}="A",$H{r}="L",$H{r}="E"),\nIF($G{r}="Dr",$C{r}+$D{r}-$E{r},\nIF($G{r}="Cr",$C{r}+$E{r}-$D{r},"Error"))=F{r},0=0),"")`
     - **Cột J (`CoA Group`)**: Giá trị trực tiếp `Mã TK Tập đoàn (Group CoA)` dạng text (`inlineStr`).
     - **Cột K (`Mã BS`)**: Để trống như mẫu.
   - Tự động cập nhật `<dimension ref="A1:K{last_row}"/>` và `<autoFilter ref="A1:K{last_row}"/>`.
   - Xóa `xl/calcChain.xml` cũ và bật `fullCalcOnLoad="1"` để Microsoft Excel mở sạch không báo lỗi repair và tự tính lại toàn bộ công thức (bao gồm sheet `Check`).
3. **Quy tắc lọc & ánh xạ tài khoản**:
   - Tìm đơn vị theo `Mã ĐVCS` chính xác trước trong `Mapping_Cong_Ty_Con`, sau đó trong `Mapping_Cong_Ty_Lien_Ket`.
   - Chỉ lấy **tài khoản lá đã map** (có `Mã TK Tập đoàn (Group CoA)` khác rỗng), tự động loại bỏ tài khoản mẹ (`TK Mẹ? = ✔` / trống mapping) và các tài khoản kết chuyển chưa map (như `911*`).
   - **Gộp tiền tố đơn vị con (`<UNIT>-*`)**: Nếu không tìm thấy mã chính xác nhưng tồn tại các mã phân nhánh (ví dụ: `G3L` không có bản ghi riêng mà có `G3L-ICD` và `G3L-RAY`), mặc định gộp lại sau khi kiểm tra không xung đột `(GroupCoA, AcctType, BalanceSide)`. Có thể dùng cờ `--split-prefix` nếu muốn xuất tách riêng từng file.
   - **Khử trùng mã TK khi một bộ CoA dùng cho nhiều công ty** (ví dụ: `B1K`, `B1D` trong `Mapping_Cong_Ty_Lien_Ket`): Chỉ khử trùng khi `(GroupCoA, AcctType, BalanceSide)` đồng nhất 100%; nếu có khác biệt nhỏ về tên TK thì giữ tên phổ biến nhất và ghi log cảnh báo rõ ràng. Nếu xung đột ánh xạ, dừng báo `[CONFLICT]`.
   - **Bổ sung TK Bắt buộc phải có từ GroupCoA (mặc định bật)**:
     - Tự động trích xuất toàn bộ các tài khoản có `Loại TK` chứa `"Bắt buộc"` từ file `GroupCoA` (ví dụ: `GroupCoA_HPG 15.12.26 (Final).xlsx` có 29 TK).
     - Mặc định (`--mandatory-code-mode converted`), tự động quy đổi mã sang `CoA Tập đoàn` hiện hành qua sheet `Chi_Tiet_Thieu_TK_Bat_Buoc` (ví dụ: `12840010→12841010`, `12840020→12841020`, `12840030→12842010`, `33510003→33520010`) và lấy `Tên TK`, `Thuộc tính`, `Bên Dư` từ `CoA Tập đoàn` để tránh xung đột mã (như `12840020`) và đồng bộ `33120010` (`L/Cr`) với sheet `Rule`.
     - Ghi mã TK bắt buộc vào **cả cột A (`Account`) và cột J (`CoA Group`)**, kèm tên TK ở cột B, `Bên Dư` ở cột G, `Thuộc tính` ở cột H, `0` ở C/D/E và công thức chuẩn ở F/I. Chỉ bỏ qua nếu cột A đã có đúng mã đó để tránh trùng lặp.
   - **Sắp xếp toàn bộ `TrialBal` từ A → Z theo cột A (`Account`)**:
     - Toàn bộ dòng tài khoản (gồm cả TK đơn vị và TK bắt buộc bổ sung) được sắp xếp tăng dần theo thứ tự chuỗi `A → Z` trên cột A (`1*`, `2*`, `3*`, ..., `8*`, `9*`).
   - **Thiếu đơn vị**: Báo `[SKIPPED]` rõ ràng — tuyệt đối không tự bịa dữ liệu CoA.
4. **Hỗ trợ file đang mở trong Excel (Windows)**:
   - Nếu file `GroupCoA` hoặc `Mapping` đang bị Microsoft Excel khóa (`PermissionError`), script tự động đọc read-only qua COM (`Excel.Application`) mà không đóng hay chỉnh sửa cửa sổ Excel của người dùng.

---

## 3. Cách sử dụng Script

### Chạy tự động nhận diện 4 file trong cùng thư mục:
```powershell
python -X utf8 ".agents/skills/upload-excel-template-preparer/scripts/prepare_upload_templates.py" `
  --base-dir "Upload Excel Template Preparer"
```

### Chạy chỉ định rõ đường dẫn từng file / thư mục Output:
```powershell
python -X utf8 ".agents/skills/upload-excel-template-preparer/scripts/prepare_upload_templates.py" `
  --group-coa "Upload Excel Template Preparer/GroupCoA_HPG 15.12.26 (Final).xlsx" `
  --mapping "Upload Excel Template Preparer/Mapping_HPG_CoA_Tap_doan_22.12.26.xlsx" `
  --unit-list "Upload Excel Template Preparer/Danh sách các bộ CoA cần tạo Template Upload.xlsx" `
  --template "Upload Excel Template Preparer/01.CFS_HPG_G3A_UploadTemplate.xlsx" `
  --output-dir "Upload Excel Template Preparer/Output"
```

### Các tùy chọn bổ sung:
- `--units G3C G3F B1K`: Chỉ sinh template cho một nhóm đơn vị cụ thể.
- `--split-prefix`: Tách riêng file cho các mã phân nhánh `<UNIT>-*` (ví dụ xuất `G3L-ICD` và `G3L-RAY` riêng thay vì gộp vào `G3L`).
- `--template-unit-code G3A`: Token mã đơn vị trong tên file mẫu cần thay thế (mặc định `G3A`).
- `--no-mandatory-coa`: Tắt tính năng tự động bổ sung TK bắt buộc từ GroupCoA.
- `--mandatory-code-mode {converted,raw}`: `converted` (mặc định) quy đổi mã 15.12.26 sang `CoA Tập đoàn` 22.12.26; `raw` giữ nguyên mã gốc trong file GroupCoA.

---

## 4. Đầu ra & Kiểm tra Chất lượng (Output & Verification)

- Tất cả file kết quả lưu tại thư mục `Output/` theo chuẩn đặt tên từ file mẫu (ví dụ: `01.CFS_HPG_G3C_UploadTemplate.xlsx`, `01.CFS_HPG_B1K_UploadTemplate.xlsx`, ...).
- Sau khi chạy, **kiểm tra xác minh bắt buộc**:
  1. Hash `SHA-256` của template gốc không đổi.
  2. Mọi file sinh ra mở được bằng `openpyxl` / Microsoft Excel không báo lỗi.
  3. Không có mã TK trùng trong cột A (`TrialBal`).
  4. Toàn bộ các TK bắt buộc từ GroupCoA đều có mặt trong cả cột A và cột J (`TrialBal`), và cột A được sắp xếp đúng thứ tự A → Z (`1*` → `2*` → `3*`...).
  5. Không có giá trị `#N/A`, `#REF!`, `#VALUE!` trên `TrialBal` và `Check`.
  6. Báo cáo rõ cho người dùng các đơn vị bị `SKIPPED` (thiếu mapping), các đơn vị gộp tiền tố (`G3L`), và các đơn vị đã khử trùng (`B1K`, `B1D`).
