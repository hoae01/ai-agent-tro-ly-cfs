---
name: group-coa-generator
description: Tự động hóa toàn diện quy trình chuẩn hóa Hệ thống Tài khoản (Group CoA) 8 chữ số theo Thông tư 99/2025/TT-BTC, tự động ánh xạ (Mapping) danh mục tài khoản công ty con, phân định tài khoản mẹ và tài khoản lá, phát hiện rủi ro mapping và đánh giá tài khoản cần bổ sung trên PMKT cho các Tập đoàn / Tổng công ty.
---

# Hướng Dẫn Vận Hành Skill: Chuẩn Hóa Group CoA & Mapping Tài Khoản Đơn Vị (group-coa-generator)

Skill này cung cấp quy trình và bộ công cụ tự động hóa toàn diện cho việc thiết lập **Hệ thống Tài khoản Hợp nhất Tập đoàn (Group Chart of Accounts - Group CoA)** 8 chữ số chuẩn hóa theo **Thông tư 99/2025/TT-BTC** và thực hiện **Ánh xạ (Mapping) toàn bộ Hệ thống Tài khoản của các Công ty Con / Đơn vị thành viên** vào Group CoA phục vụ công tác lập Báo cáo tài chính hợp nhất trên hệ thống CFS (Consolidation Financial Statements).

---

## 1. Mục Tiêu Nghiệp Vụ & Năng Lực Cốt Lõi (Core Capabilities)

1. **Phân tích động đa nguồn dữ liệu CoA (Dynamic Multi-sheet Ingestion)**:
   - Tự động nhận diện cấu trúc danh mục tài khoản từ nhiều phần mềm kế toán khác nhau của các công ty con (Oracle, SAP, Fast, MISA, Bravo, ERP Custom, Symphony, ESS, v.v.).
   - Xử lý linh hoạt các độ sâu phân cấp tài khoản (từ cấp 3 đến cấp 7).
2. **Chuẩn hóa Group CoA 8 chữ số theo TT99/2025/TT-BTC**:
   - Xây dựng bộ mã tài khoản 8 chữ số đồng nhất (`XXXXYYYY`):
     - `XXXX` (4 số đầu): Nhóm tài khoản cấp 1/2 theo Chuẩn mực Kế toán Doanh nghiệp TT99/2025/TT-BTC.
     - `YYYY` (4 số đuôi): Chi tiết hóa bản chất kinh tế, loại tiền tệ, đối tượng hạch toán và phân định kỳ hạn.
   - Tuyệt đối tuân thủ nguyên tắc kế toán chuẩn mực, không tự ý sinh các mã tài khoản lạ hoặc gán tiền tố `[Auto]`.
3. **Phân tách Tài khoản Mẹ & Tài khoản Con Cấp Thấp Nhất (Parent vs. Leaf Accounts)**:
   - **Tài khoản Mẹ (Parent Accounts)**: Là tài khoản tổng hợp cấp trên (ví dụ: `138`, `1388`, `13881`), được giữ nguyên trên bảng mapping nhưng **tích dấu `✔` tại cột `TK mẹ?`** và **để trống mã/tên Group CoA** vì không trực tiếp hạch toán số dư/phát sinh.
   - **Tài khoản Lá (Leaf Accounts)**: Là tài khoản con ở cấp thấp nhất trực tiếp phát sinh số liệu (ví dụ: `1381`, `1388111`), được ánh xạ chính xác 100% vào mã Group CoA 8 số.
4. **Thuật toán Ánh xạ Ngữ nghĩa Chuyên sâu (Semantic Content-Aware Mapping)**:
   - Kết hợp chặt chẽ giữa **Mã số tài khoản** và **Nội dung / Ngữ nghĩa tên tài khoản** (`sub_name`):
     - **Nhóm 138**: Tên "Phải thu khác" $\rightarrow$ `13880040` (Ngắn hạn); tên "Tài sản thiếu / Thừa thiếu kiểm kê / Thiếu thu ngân" $\rightarrow$ `13810010`; tên "Cổ tức, lợi nhuận" $\rightarrow$ `13880011`; tên "Dài hạn / SXKD" $\rightarrow$ `13880020` / `13880030`.
     - **Nhóm 338**: Tên "Phải trả khác" $\rightarrow$ `33880010` (Ngắn hạn); tên "Tài sản thừa" $\rightarrow$ `33810010`; tên "Kinh phí công đoàn" $\rightarrow$ `33820010`; tên "Doanh thu chưa thực hiện" $\rightarrow$ `33870010` / `33870020`.
     - **Các nhóm khác (111, 112, 113, 131, 331, 156, 217, 632...)**: Phân loại chuẩn xác giữa tiền gửi POS, tiền clearing, ngoại tệ, người mua trả tiền trước, trả trước người bán, hao hụt fresh food, v.v.
5. **Động cơ Cảnh báo Rủi ro Mapping (`Rui_Ro_Mapping`)**:
   - Tự động phát hiện và cảnh báo các rủi ro: Lệch kỳ hạn (Ngắn hạn vs Dài hạn), Giao dịch nội bộ chưa map vào 136/336, Tài khoản kỹ thuật clearing chưa phân loại, Công nợ Voucher đối tác.
6. **Đánh giá Đơn vị & Xác định Tài khoản Cần Bổ Sung trên PMKT (`Cần bổ sung TK trên PMKT?`)**:
   - Đối chiếu danh mục tài khoản đơn vị với **48 TK Bắt buộc** và **34 TK Chi tiết** của Tập đoàn.
   - Tích dấu `✔` trực tiếp tại cột `Cần bổ sung TK trên PMKT?` để kế toán đơn vị biết chính xác tài khoản nào cần mở thêm tiểu khoản chi tiết trên phần mềm của họ.

---

## 2. Quy Chuẩn Cấu Trúc Mã Group CoA 8 Chữ Số (`XXXXYYYY`)

| Cấu phần | Độ dài | Ý nghĩa | Quy tắc & Ví dụ |
| :--- | :---: | :--- | :--- |
| **`XXXX`** (Prefix) | 4 số | Nhóm tài khoản cấp 1/2 theo TT99/2025/TT-BTC | `1111` (Tiền mặt VND), `1121` (TGNH VND), `1311` (Phải thu KH ngắn hạn), `1312` (Người mua trả tiền trước), `1381` (Tài sản thiếu), `1388` (Phải thu khác), `2111` (TSCĐ nhà cửa), `2171` (BĐSĐT), `3311` (Phải trả NB), `3411` (Vay ngắn hạn), `3412` (Vay dài hạn)... |
| **`YYYY`** (Suffix) | 4 số | Chi tiết nghiệp vụ, loại tiền tệ, tính chất đối tượng và phân định kỳ hạn | `0010` (VND / Đối tượng chính / Ngắn hạn mặc định), `0020` (Nội bộ / Dài hạn / Hạng mục 2), `0011`–`0017` (Ngoại tệ USD, EUR, GBP, HKD, JPY, SGD, AUD), `0030`–`0040` (Tiểu khoản chi tiết mở rộng)... |

### Bảng Phân Định Rõ Ràng Ngắn Hạn & Dài Hạn (Bắt buộc theo TT99):

| Nhóm nghiệp vụ | Mã Tập đoàn Ngắn hạn | Mã Tập đoàn Dài hạn |
| :--- | :--- | :--- |
| **Phải thu khách hàng** | `13110010` (Bên thứ 3) | `13110020` (Kỳ hạn còn lại > 12 tháng) |
| **Người mua trả tiền trước** | `13120010` (Ngắn hạn) | `13120020` (Kỳ hạn còn lại > 12 tháng) |
| **Phải thu khác** | `13880040` (Phải thu khác NH), `13880011` (Cổ tức) | `13880020` (> 12 tháng), `13880030` (SXKD dài hạn) |
| **Chi phí trả trước** | `24210010` (Ngắn hạn) | `24220010` (Dài hạn) |
| **Cầm cố, thế chấp, ký cược** | `24410010` (Ngắn hạn) | `24420010` (Dài hạn) |
| **Phải trả cho người bán** | `33110010` (Ngắn hạn) | `33110020` (Kỳ hạn còn lại > 12 tháng) |
| **Trả trước cho người bán** | `33120010` (Ngắn hạn) | `33120020` (Kỳ hạn còn lại > 12 tháng) |
| **Doanh thu chưa thực hiện** | `33870010` (Ngắn hạn) | `33870020` (Dài hạn) |
| **Phải trả, phải nộp khác** | `33880010` (Ngắn hạn) | `33880020` (Dài hạn) |
| **Vay và nợ thuê tài chính** | `34110010` (Vay NH NH), `34110030` (Thuê TC đến hạn) | `34120010` (Vay NH DH), `34120030` (Thuê TC dài hạn) |
| **Nhận ký quỹ, ký cược** | `34410010` (Ngắn hạn) | `34420010` (Dài hạn) |

---

## 3. Quy Trình Vận Hành Chuẩn 6 Bước (Standard Operating Procedure)

```mermaid
flowchart TD
    A["Bước 1: Tiếp nhận & Quét CoA Công ty Con\n(Subsidiaries CoA.xlsx)"] --> B["Bước 2: Phân tách TK Mẹ & TK Lá\n(Parent vs Leaf Separation Engine)"]
    B --> C["Bước 3: Nạp Group CoA Chuẩn TT99 & Tham khảo\n(GroupCoA_Ref.xlsx: 48 Bắt buộc + 34 Chi tiết)"]
    C --> D["Bước 4: Thực thi Semantic Mapping Ngữ nghĩa\n(138, 338, 111, 112, 113, 131, 331...)"]
    D --> E["Bước 5: Chạy Động cơ Cảnh báo Rủi ro & Xác định TK cần bổ sung\n(Risk Warning & Missing Detection Engine)"]
    E --> F["Bước 6: Xuất 2 Tệp Excel Đồng bộ Chuẩn CFS\n(Group_CoA_Tap_Doan.xlsx + Mapping_CoA_Don_Vi_vs_Group.xlsx)"]
```

### Chi Tiết Từng Bước:

1. **Bước 1: Tiếp nhận và Quét Động File CoA Đơn Vị**:
   - Đọc sheet `Danh mục` để nạp danh sách 128 đơn vị thành viên, mã đơn vị (PL), tên viết tắt, mã số thuế, phần mềm kế toán.
   - Quét tất cả các sheet CoA con (`ĐV sd Oracle`, `Các Sense`, `C.01`, `C.74`, `C.76`, `C.83`, `C.84`, `C.92`...).
   - Tự động nhận diện header row, cột mã TK, cột tên TK, loại bỏ các ký tự đặc biệt và chuẩn hóa chuỗi mã TK.
2. **Bước 2: Phân Tách Tài Khoản Mẹ & Tài Khoản Lá**:
   - Xét trong từng hệ thống: Nếu tài khoản $A$ là tiền tố của ít nhất một tài khoản $B$ khác dài hơn trong cùng hệ thống $\rightarrow$ $A$ là **Tài khoản Mẹ (Parent Account)**.
   - Nếu tài khoản không có bất kỳ tài khoản con nào trực thuộc $\rightarrow$ là **Tài khoản Lá (Leaf Account)**.
3. **Bước 3: Nạp Group CoA Tập Đoàn**:
   - Nạp danh mục Group CoA 8 số chuẩn TT99/2025/TT-BTC.
   - Nạp 48 TK Bắt buộc và 34 TK Phải chi tiết từ `GroupCoA_Ref.xlsx`.
   - Giữ nguyên các tài khoản đặc thù do người dùng đã cập nhật/bổ sung trong `Group_CoA_Tap_Doan.xlsx`.
4. **Bước 4: Thực Thi Thuật Toán Mapping Ngữ Nghĩa (Semantic Content-Aware Mapping)**:
   - Đối với TK Mẹ: **Để trống mã và tên Group CoA**, gắn cờ `TK mẹ? = ✔`.
   - Đối với TK Lá: Phân tích kết hợp mã số + ngữ nghĩa tên tài khoản để map chính xác vào Group CoA 8 số tương ứng.
5. **Bước 5: Phân Tích Rủi Ro Mapping & Xác Định TK Cần Bổ Sung Trên PMKT**:
   - Quét các rủi ro lệch kỳ hạn, giao dịch nội bộ, tài khoản clearing, công nợ voucher.
   - So sánh danh mục TK lá của từng hệ thống với danh mục TK Bắt buộc/Chi tiết của Tập đoàn.
   - Đánh dấu `✔` tại cột `Cần bổ sung TK trên PMKT?` cho các tài khoản đang thiếu chi tiết.
6. **Bước 6: Xuất Bộ Tệp Excel Kết Quả & Đồng Bộ**:
   - Áp dụng hàm lưu an toàn `safe_save_workbook` với cơ chế retry tự động chống lỗi khóa file do tiến trình khác (OneDrive/Excel).
   - Xuất đầy đủ định dạng: Font `Arial`, Phân cách số chuẩn tài chính, mã số định dạng Text (`@`) chống lỗi đổi thành ngày tháng.
   - Tự động đồng bộ sang thư mục `Output/GroupCoA` và `Skill-GroupCoA Generator/Output`.

---

## 4. Cấu Trúc Chi Tiết Các Tệp Đầu Ra Excel

### 1. Tệp `Group_CoA_Tap_Doan.xlsx` (3 Sheet)

- **`Data`** (281 dòng x 12 cột): Danh mục toàn bộ tài khoản Group CoA 8 số chuẩn TT99/2025/TT-BTC kèm 12 thuộc tính CFS: `Mã số Tài khoản`, `Tên Tài khoản`, `Phân loại Kỳ hạn`, `Thuộc tính` (A/L/E/R/Exp), `Bên Dư` (Dr/Cr), `Ngoại Bảng`, `Hoạt động?`, `Hiệu lực Từ`, `Chuẩn mực áp dụng`, `Bắt buộc`, `Phải chi tiết`, `Nguồn`.
- **`TK_Dac_Thu_Can_Bo_Sung`** (71 dòng x 13 cột): Bảng so sánh 70 tài khoản đặc thù của công ty con (POS, Clearing, Voucher, Hao hụt Fresh Food, Dịch vụ khách sạn C.92, BĐSĐT phân rã, Ngoại tệ AUD...) kèm mức độ ưu tiên (🔴 Cao, 🟡 Trung bình, 🟢 Tùy chọn), tác động nghiệp vụ CFS và khuyến nghị cho Tập đoàn.
- **`Info`** (14 dòng): Bảng metadata tổng quan, số lượng tài khoản, ngày xuất và chú thích màu sắc nghiệp vụ.

### 2. Tệp `Mapping_CoA_Don_Vi_vs_Group.xlsx` (7 Sheet Chuyên Sâu)

1. 📋 **`Tong_Hop_Mapping`** (3.480 dòng x 11 cột): Bảng tổng hợp toàn bộ 3.479 tài khoản công ty con:
   - `STT`, `Hệ thống/Phần mềm`, `Mã TK Công ty con`, `Tên TK Công ty con`
   - `TK mẹ?`: Tích `✔` cho 534 TK mẹ (khi đó mã/tên Group để trống)
   - `Kỳ hạn (gợi ý)`: Ngắn hạn / Dài hạn
   - `Mã TK Group CoA (8 số)`: Mã 8 số chuẩn TT99 (chỉ có cho TK lá)
   - `Tên TK Group CoA`: Tên chuẩn Group CoA (chỉ có cho TK lá)
   - `Bắt buộc?`: Tích `✔` nếu thuộc 48 TK Bắt buộc của Tập đoàn
   - `Phải chi tiết?`: Tích `✔` nếu thuộc 34 TK Phải chi tiết của Tập đoàn
   - `Cần bổ sung TK trên PMKT?`: Tích `✔` cho 1.043 TK cảnh báo đơn vị cần mở thêm tiểu khoản chi tiết trên PMKT của họ.
2. ⚠️ **`Rui_Ro_Mapping`** (62 dòng x 12 cột): Bảng cảnh báo 61 tài khoản lá có rủi ro sai mapping (lệch kỳ hạn, nội bộ, clearing, voucher) kèm Mức độ rủi ro (`Cao`, `Trung bình`), mô tả chi tiết và khuyến nghị điều chỉnh.
3. 🏢 **`Danh_Sach_TK_Me_Loai_Bo`** (535 dòng x 10 cột): Bảng thống kê 534 tài khoản mẹ tổng hợp, độ dài cấp mã, số lượng tài khoản con trực thuộc, danh sách tài khoản con đại diện và lý do loại bỏ khỏi mapping lá.
4. 📊 **`Danh_Gia_Don_Vi_Thieu_TK`** (129 dòng x 15 cột): Đánh giá 128 đơn vị thành viên theo tỷ lệ đạt/thiếu 48 TK Bắt buộc và 34 TK Chi tiết, điểm hoàn thành (%), trạng thái và khuyến nghị hành động.
5. 📋 **`Chi_Tiet_TK_Thieu`** (379 dòng x 9 cột): Bảng kê chi tiết từng tài khoản thiếu ở từng đơn vị/hệ thống kèm lý do nghiệp vụ CFS (F02, B01, Thuyết minh thuế, Khử trùng...).
6. 📈 **`Mapping_Theo_He_Thong`** (9 dòng x 9 cột): Thống kê số lượng đơn vị sử dụng, số lượng TK lá đã map và tỷ lệ hoàn thành theo 8 hệ thống phần mềm kế toán.
7. 🛡️ **`Kiem_Tra_Do_Bao_Phu`** (15 dòng x 3 cột): Dashboard kiểm soát chất lượng dữ liệu tổng thể (Coverage 100%, 0 TK `[Auto]`, phân định chuẩn xác TK Lá/Mẹ).

---

## 5. Hướng Dẫn Chạy Script (CLI Execution)

Để thực thi tạo mới hoặc cập nhật toàn bộ Group CoA và Mapping:

```powershell
python ".agents/skills/group-coa-generator/scripts/generate_group_coa_and_mapping.py"
```

### Script Kiểm Tra & Xác Minh (Verification Scripts):

- Kiểm tra tổng quan dữ liệu 7 sheet:
  ```powershell
  python scratch/verify_final_excel.py
  ```
- Ghi nhật ký cải tiến PDCA:
  ```powershell
  python ".agents/skills/pdca-log-tracker/scripts/log_pdca.py" --add --skill "group-coa-generator" --request "..." --plan "..." --do "..." --check "..." --act "..." --status "Done"
  ```

---

## 6. Tổng Hợp Nhật Ký Cải Tiến PDCA (Lessons Learned)

| Mã PDCA | Nội dung Cải tiến & Nghiệp vụ Chuẩn hóa | Bài học Rút ra (Act) |
| :--- | :--- | :--- |
| **`PDCA-001`** | Khởi tạo Skill Group CoA & Engine Mapping ban đầu. | Thiết lập khung 8 chữ số `XXXXYYYY` phân định Ngắn hạn / Dài hạn. |
| **`PDCA-002`** | Xóa bỏ hoàn toàn mã `[Auto]`, chuẩn hóa 100% Group CoA theo Thông tư 99/2025/TT-BTC. | Tuyệt đối không tự ý sinh mã TK ngoài chuẩn mực kế toán. |
| **`PDCA-003`** | Tích hợp 48 TK Bắt buộc & 34 TK Chi tiết từ `GroupCoA_Ref.xlsx`, tạo 2 sheet Đánh giá đơn vị thiếu TK. | Đánh giá độc lập 128 đơn vị thành viên theo chuẩn đối soát CFS. |
| **`PDCA-004`** | So sánh 70 TK đặc thù công ty con & đề xuất bổ sung vào Group CoA (`TK_Dac_Thu_Can_Bo_Sung`). | Nhận diện nghiệp vụ đặc thù (POS, Clearing, Voucher, Fresh Food, Khách sạn). |
| **`PDCA-005`** | Cải tiến Semantic Content-Aware Mapping cho nhóm TK 138 (`13880040` vs `13810010` vs `13880011` vs `13880020/30`). | Ưu tiên phân tích ngữ nghĩa và bản chất kinh tế của tên tài khoản hơn tiền tố số. |
| **`PDCA-006`** | Lọc chỉ lấy TK Con cấp thấp nhất (Leaf accounts), tách riêng TK Mẹ và tạo sheet `Rui_Ro_Mapping`. | Phân tách rành mạch tài khoản hạch toán thực tế và tài khoản mẹ tổng hợp. |
| **`PDCA-007`** | Giữ lại 3.479 TK trong `Tong_Hop_Mapping`, bổ sung cột `TK mẹ?` (mã Group trống) và `Cần bổ sung TK trên PMKT?`. | Cung cấp giao diện trực quan giúp kế toán đơn vị nhận diện ngay các TK cần mở thêm trên phần mềm kế toán. |
