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

### 1. Tệp `Group_CoA_Tap_Doan v2.xlsx` (6 Sheet)

- **`Data`** (402 dòng x 14 cột): Danh mục toàn bộ 401 tài khoản Group CoA 8 số chuẩn TT99/2025/TT-BTC & CFS kèm 14 thuộc tính: `Mã số Tài khoản`, `Tên Tài khoản`, `Phân loại Kỳ hạn` (chuẩn hóa 100% thành Ngắn hạn/Dài hạn/để trống), `Thuộc tính` (A/L/E/R/Exp), `Bên Dư` (Dr/Cr), `Ngoại Bảng`, `Hoạt động?`, `Hiệu lực Từ`, `Chuẩn mực áp dụng`, `TK hệ thống CFS` (Cột J: 20 TK), `Bắt buộc` (Cột K: 32 TK), `Phải chi tiết` (Cột L: 65 TK), `TK phục vụ Thuyết minh` (Cột M: 97 TK), `Nguồn`. Áp dụng nghiêm ngặt nguyên tắc **Loại trừ lẫn nhau (Mutually Exclusive)** theo thứ tự ưu tiên từ trái sang phải: `J > K > L > M`.
- **`Change_Log`** (195 dòng x 8 cột): Nhật ký thay đổi toàn diện ghi nhận 194 bản ghi điều chỉnh qua 6 đợt:
  - **Đợt 1 (96 records)**: Xóa bỏ 6 TK cũ, Tách chi tiết 1381 (4 TK), Dự phòng HTM 229 (4 TK), Vốn hóa 335/338 (6 TK), 18 TK CFS (Goodwill, VCSH, LNST CI/NCI), Hao mòn 214 1-1 (18 TK), Tài sản sinh học 215 TT99 (9 TK), CLTG đã thực hiện 515/635 (14 TK).
  - **Đợt 2 (70 records)**: TK 1388 (KPCĐ, BHXH, BHYT, CPH, Thu hộ chi hộ, Thuế TTĐB, Khác), Đầu tư CP/TP 128/228 & Dự phòng 229, Chi phí trả trước 2421/2422 (6 cặp NH/DH), Thuế hoãn lại 243/347 (5 cặp), Chi phí phải trả 335 (Lãi vay, Marketing, Lao động), Trái phiếu phát hành 343 (Mệnh giá, Chiết khấu Dư Nợ, Phụ trội Dư Có), Doanh thu chưa thực hiện 3387 (Thuê trước, Khác), Thu nhập khác 711 (6 TK) & Chi phí khác 811 (4 TK).
  - **Đợt 3 (3 records)**: Chuẩn hóa 100% Cột C Phân loại Kỳ hạn thành "Ngắn hạn", "Dài hạn" hoặc để trống (P&L, VCSH); Điền Cột J "TK hệ thống CFS" (18 TK); Điền Cột M "TK phục vụ Thuyết minh".
  - **Đợt 4 (5 records)**: Bổ sung 2 TK Thuyết minh Dự phòng đầu tư (`22921010` - Cty con, `22922010` - LDLK); Gộp 3 TK Lãi CLTG đã thực hiện 51531011-13 thành 1 TK `51531010`; Gộp 3 TK Lỗ CLTG đã thực hiện 63531011-13 thành 1 TK `63531010`; Chuẩn hóa tích chọn duy nhất 1 ô trong 4 ô J-M theo ưu tiên `J > K > L > M`.
  - **Đợt 5 (14 records)**: Bổ sung 13 TK Group CoA đối ứng Kỳ hạn Ngắn hạn / Dài hạn (`12810090`, `12880010`, `12882010`, `13610020`, `13680020`, `22920020`, `22920090`, `33610020`, `33680020`, `34311020`, `34312020`, `34313020`, `35240020`) và 1 bản ghi chuẩn hóa Mapping nhằm triệt tiêu 100% rủi ro Lệch Kỳ hạn trong Sheet `Rui_Ro_Mapping`.
  - **Đợt 6 (6 records)**: Loại bỏ 3 TK Quỹ KTPL trùng lặp (`43110010`, `43120010`, `43130010` - giữ nhóm 353*); Loại bỏ 1 TK bãi bỏ theo TT200/TT99 (`41510010` - Quỹ dự phòng tài chính); Bổ sung 2 TK Hệ thống [CFS] đối ứng (`22110090` - Loại trừ đầu tư cty con, `22210090` - Điều chỉnh đầu tư LDLK theo PP vốn chủ sở hữu).
- **`TK_Dac_Thu_Can_Bo_Sung`** (71 dòng x 13 cột): Bảng so sánh 70 tài khoản đặc thù của công ty con (POS, Clearing, Voucher, Hao hụt Fresh Food, Dịch vụ khách sạn C.92, BĐSĐT phân rã, Ngoại tệ AUD...) kèm mức độ ưu tiên (🔴 Cao, 🟡 Trung bình, 🟢 Tùy chọn), tác động nghiệp vụ CFS và khuyến nghị cho Tập đoàn.
- **`Info`** (16 dòng): Bảng metadata tổng quan, số lượng tài khoản (401 TK), 20 TK CFS, 32 TK Bắt buộc, 65 TK Phải chi tiết, 97 TK Thuyết minh, 194 bản ghi Change Log, ngày xuất 28/08/2026 và chú thích màu sắc nghiệp vụ.
- **`Comment`** & **`trunglv20 review`**: Sheet ghi nhận trao đổi nghiệp vụ và yêu cầu review.

### 2. Tệp `Mapping_CoA_Don_Vi_vs_Group v2.xlsx` (8 Sheet Chuyên Sâu)

1. 🌟 **`Summary_TK_Bat_Buoc_Bo_Sung`** (286 dòng x 14 cột): Executive Dashboard & Báo cáo tổng hợp toàn diện về danh mục tài khoản các đơn vị phải bổ sung trên PMKT phân rã theo **6 nhóm trọng điểm** trên toàn bộ **9 Hệ thống Phần mềm Kế toán** (bao gồm cả C.91 Odoo):
   - **Nhóm 1**: Nhóm TK Bắt buộc (32 TK cốt lõi theo Group CoA & CFS)
   - **Nhóm 2**: Nhóm TK Nguyên giá và HMLK (36 TK TSCĐ HH, TSCĐ VH, BĐS Đầu tư)
   - **Nhóm 3**: Nhóm các TK Chênh lệch Tỷ giá (16 TK đã chuẩn hóa & gộp CLTG)
   - **Nhóm 4**: Nhóm các TK Dự phòng Đầu tư và Dự phòng Công nợ Phải trả (25 TK)
   - **Nhóm 5**: Nhóm các TK Cần Chi Tiết (65 TK phải chi tiết theo Group CoA)
   - **Nhóm 6**: Nhóm các TK Cần Phục vụ Thuyết Minh BCTC (97 TK phục vụ thuyết minh)
2. 📋 **`Tong_Hop_Mapping`** (3.811 dòng x 11 cột): Bảng tổng hợp toàn bộ 3.810 tài khoản công ty con (bao gồm 331 tài khoản của C.91 Odoo) được ánh xạ theo Group CoA.
3. ⚠️ **`Rui_Ro_Mapping`** (43 dòng x 12 cột): Bảng cảnh báo 42 tài khoản lá có rủi ro nghiệp vụ cần rà soát (Đã triệt tiêu 100% rủi ro Lệch Kỳ hạn, cảnh báo TK chế độ cũ 415).
4. 🏢 **`Danh_Sach_TK_Me_Loai_Bo`** (592 dòng x 8 cột): Bảng thống kê 591 tài khoản mẹ tổng hợp (bao gồm 57 tài khoản mẹ của C.91).
5. 📊 **`Danh_Gia_Don_Vi_Thieu_TK`** (129 dòng x 14 cột): Đánh giá 128 đơn vị thành viên theo tỷ lệ đạt/thiếu chi tiết cho từng nhóm trong cả 6 nhóm tài khoản (Đơn vị C.91 được đánh giá theo hệ thống PMKT Odoo riêng).
6. 📋 **`Chi_Tiet_TK_Thieu`** (1.480 dòng x 9 cột): Bảng kê chi tiết từng tài khoản thiếu phân nhóm theo **9 Hệ thống Phần mềm Kế toán (PMKT)** và 6 nhóm trọng điểm (kèm số lượng đơn vị áp dụng, danh sách đơn vị đại diện và hướng dẫn mở chi tiết trên PMKT).
7. 📈 **`Mapping_Theo_He_Thong`** (10 dòng x 9 cột): Thống kê theo 9 hệ thống phần mềm kế toán (Oracle, Sense, C.01, C.74, C.76, C.83, C.84, C.91, C.92).
8. 🛡️ **`Kiem_Tra_Do_Bao_Phu`** (10 dòng x 3 cột): Dashboard kiểm soát chất lượng dữ liệu tổng thể (0 mã [Auto], 0 rủi ro kỳ hạn).

---

## 5. Hướng Dẫn Chạy Script (CLI Execution)

Để thực thi tạo mới hoặc cập nhật toàn bộ Group CoA và Mapping:

```powershell
python ".agents/skills/group-coa-generator/scripts/generate_group_coa_and_mapping.py"
```

### Script Kiểm Tra & Xác Minh (Verification Scripts):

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
| **`PDCA-008`** | Cập nhật Group CoA v2 theo 9 yêu cầu review của người dùng: tách 1381 (4 TK), dự phòng HTM (4 TK), lãi vay vốn hóa (6 TK), loại bỏ 6 TK (441, 461, 611, 631), bổ sung 18 TK chuẩn CFS, tách 1-1 TK 214 (18 TK), phân rã TK 215 TSSH TT99 (8 TK), bổ sung CLTG đã thực hiện 515/635 (6 TK) & tạo sheet Change_Log. | Chuẩn hóa Group CoA đạt 344 TK active, đồng bộ giữa Phụ lục 2, Phụ lục 4 TT99 và chuẩn mực hợp nhất CFS. |
| **`PDCA-009`** | Mở rộng Group CoA lên 392 TK active & 166 bản ghi Change_Log theo 9 yêu cầu nghiệp vụ đợt 2. | Đảm bảo nguyên tắc số đuôi cao nhất cho mọi TK Khác; đồng bộ chiết khấu trái phiếu mang số dư Nợ (contra-liability). |
| **`PDCA-010`** | Cập nhật Group CoA v2.2 (390 TK): Bổ sung 2 TK Thuyết minh Dự phòng 2292 (Cty con, LDLK); Gộp 3 TK Lãi CLTG đã thực hiện thành 1 TK `51531010`; Gộp 3 TK Lỗ CLTG đã thực hiện thành 1 TK `63531010`; Kế thừa tích Cột K (Bắt buộc) do người dùng chọn và chuẩn hóa quy tắc tích chọn Loại trừ lẫn nhau (Mutually Exclusive) theo thứ tự ưu tiên `J > K > L > M`. | Đảm bảo mỗi tài khoản chỉ thuộc duy nhất 1 nhóm phân loại (J/K/L/M/None); không coi TK CFS là TK bắt buộc của đơn vị; gộp CLTG đã thực hiện gọn gàng theo đúng thực tế hạch toán. |
| **`PDCA-011`** | Cập nhật Group CoA v2.3 lên 403 TK active, bổ sung 13 TK giải quyết rủi ro phân loại ngắn hạn vs dài hạn (128, 136, 229, 336, 343, 352); Tái tạo file Mapping với 8 sheet chuẩn; Triệt tiêu 100% (13/13) rủi ro lệch kỳ hạn trong sheet `Rui_Ro_Mapping`. | Mở đầy đủ các tài khoản đối ứng ngắn hạn/dài hạn để đảm bảo hạch toán và phân loại Bảng CĐKT B01 chính xác tuyệt đối; tinh chỉnh thuật toán mapping ngữ nghĩa để tự động khớp đúng kỳ hạn. |
| **`PDCA-012`** | Cập nhật phân rã toàn diện 6 nhóm tài khoản cần bổ sung trong 3 sheet `Summary_TK_Bat_Buoc_Bo_Sung`, `Danh_Gia_Don_Vi_Thieu_TK` (14 cột), `Chi_Tiet_TK_Thieu` theo yêu cầu thông báo đơn vị. | Phân nhóm mạch lạc 6 nhóm chuyên đề (Bắt buộc, TSCĐ & BĐSĐT, CL Tỷ giá, Dự phòng, Cần Chi Tiết, Thuyết Minh) giúp các công ty con nhanh chóng nắm bắt các tài khoản cần mở trên PMKT. |
| **`PDCA-013`** | Tối ưu hóa Sheet `Chi_Tiet_TK_Thieu` gom nhóm theo Hệ thống PMKT thay vì liệt kê lặp lại theo từng đơn vị thành viên. | Một hệ thống phần mềm kế toán dùng chung cho nhiều đơn vị (ví dụ Oracle 117 đơn vị, Sense 4 đơn vị), gom theo hệ thống giúp báo cáo gọn gàng, giảm kích thước file và thuận tiện cho bộ phận IT/Admin triển khai mở TK đồng loạt. |
| **`PDCA-014`** | Tích hợp hoàn chỉnh Hệ thống Phần mềm Kế toán Odoo của đơn vị `C.91` (TTTM Cái Bè) với 331 tài khoản (274 TK lá, 57 TK mẹ) vào `Mapping_CoA_Don_Vi_vs_Group v2.xlsx`. | Tách `C.91` thành 1 hệ thống PMKT độc lập (nâng tổng số hệ thống lên 9 PMKT); cập nhật ma trận 6 nhóm, đánh giá đơn vị và bảng chi tiết thiếu TK tương ứng. |
| **`PDCA-015`** | Cập nhật Group CoA v2.4 (401 TK): Loại bỏ 3 TK 431* (43110010, 43120010, 43130010 - giữ nhóm 353*); Loại bỏ 1 TK 41510010 (Quỹ dự phòng tài chính theo TT200/TT99); Bổ sung 2 TK Hệ thống [CFS] (`22110090` - Loại trừ đầu tư cty con, `22210090` - Điều chỉnh đầu tư LDLK theo PP vốn chủ sở hữu); Đồng bộ toàn diện 8 sheet file Mapping v2. | Loại bỏ hoàn toàn sự trùng lặp Quỹ KTPL (431 vs 353) và tài khoản đã bãi bỏ (415); bổ sung đầy đủ tài khoản CFS chuyên dụng để hạch toán bút toán khử trùng vốn và điều chỉnh LDLK trên BCĐKT hợp nhất. |
| **`PDCA-016`** | Mở rộng Group CoA Tập đoàn Hòa Phát (HPG) lên 761 TK chuẩn hóa 8 số (`XXXXYYYY`), tích hợp 87 TK đặc thù 5 khối ngành và 122 TK Thuyết minh phục vụ tự động lập Thuyết minh BCTC (`BS-TM*`, `PL-TM*`, `TSCD-TM*`). | Bổ sung phân loại mới `TK Thuyết minh` giúp liên kết trực tiếp giữa tài khoản kế toán với các chỉ tiêu thuyết minh CFS; phân định rõ ranh giới giữa TK Bắt buộc cốt lõi và TK Thuyết minh mở rộng. |
| **`PDCA-017`** | Chuẩn hóa toàn diện tên tài khoản để phân biệt tường minh giữa Ngắn hạn vs. Dài hạn trên 90+ tài khoản công nợ và đầu tư (128, 131, 136, 138, 228, 229, 331, 335, 336, 338, 341, 343, 352). | Tên tài khoản bắt buộc phải có từ khóa 'ngắn hạn' hoặc 'dài hạn' (ví dụ: `13880011` Phải thu ngắn hạn cổ tức vs `13880019` Phải thu dài hạn cổ tức) để tránh nhầm lẫn bản chất kỳ hạn khi lập Báo cáo tài chính hợp nhất. |
| **`PDCA-018`** | Thực thi Mapping 33 bộ sổ công ty con HPG (22.236 dòng) vào 1 sheet phẳng `Tong_Hop_Mapping`, loại trừ 100% công ty LDLK (`B00`), ánh xạ 100% 18.524 TK lá, lập sheet `Thong_Ke_TK_Thieu` (17.803 dòng) theo `Loại TK` và Summary Dashboard. | 1. Tự động nhận diện và loại trừ các bộ sổ LDLK (`cap_do = 'LK'`).<br>2. Xử lý tệp `.xls` thực chất là zip archive qua `io.BytesIO`.<br>3. Giải mã font TCVN3 (Bravo 6.0) trước khi map ngữ nghĩa.<br>4. Quét đệ quy các thư mục con lồng nhau (như `O30`).<br>5. Trong openpyxl, gán giá trị và định dạng ô trước khi gọi `merge_cells()` để tránh lỗi `MergedCell read-only`.<br>6. Định dạng Text `@` cho toàn bộ mã số TK. |






