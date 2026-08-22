---
name: group-coa-generator
description: Tự động hóa quy trình phân tích và chuẩn hóa Hệ thống Tài khoản (Chart of Accounts - CoA) cho các Tập đoàn / Tổng công ty, sinh bộ Group CoA 8 chữ số chuẩn hóa (phân định rõ ràng Ngắn hạn và Dài hạn) và tự động ánh xạ (Mapping) 100% tài khoản của tất cả các đơn vị thành viên / công ty con vào Group CoA.
---

# Hướng dẫn sử dụng Skill: Chuẩn hóa Group CoA & Mapping Tài khoản Đơn vị (group-coa-generator)

Skill này cung cấp quy trình và công cụ tự động hóa toàn diện cho việc thiết lập **Hệ thống Tài khoản Hợp nhất Tập đoàn (Group Chart of Accounts - Group CoA)** 8 chữ số và thực hiện **Ánh xạ (Mapping) toàn bộ Hệ thống Tài khoản của các Công ty Con / Đơn vị thành viên** vào Group CoA phục vụ công tác hợp nhất Báo cáo tài chính trên hệ thống CFS (Consolidation Financial Statements).

---

## 1. Mục tiêu Nghiệp vụ (Goals)

1. **Phân tích động đa nguồn dữ liệu CoA**: Đọc và nhận diện tự động cấu trúc danh mục tài khoản từ nhiều phần mềm kế toán khác nhau của các công ty con (Oracle, SAP, Fast, MISA, Bravo, ERP Custom, Cheery, Symphony, v.v.).
2. **Thiết kế Group CoA 8 chữ số chuẩn hóa**: Xây dựng bộ mã tài khoản 8 chữ số đồng nhất cho Tập đoàn theo Chuẩn mực Kế toán Việt Nam (VAS / TT200 / TT99) và thông lệ kế toán quốc tế:
   - 4 chữ số đầu (`XXXX`): Phản ánh tài khoản cấp 1/2 chuẩn mực kế toán.
   - 4 chữ số đuôi (`YYYY`): Chi tiết hóa bản chất kinh tế, đối tượng hạch toán và phân định kỳ hạn.
3. **Phân định rõ ràng Ngắn hạn và Dài hạn (Bắt buộc)**:
   - Tách biệt tuyệt đối các tài khoản công nợ (phải thu, phải trả), chi phí trả trước, doanh thu chưa thực hiện, vay và nợ thuê tài chính, nhận ký quỹ ký cược, dự phòng... thành các mã riêng biệt cho **Ngắn hạn** (Short-term) và **Dài hạn** (Long-term).
4. **Ánh xạ chính xác 100% (Full Coverage Mapping)**:
   - Đảm bảo mỗi tài khoản chi tiết của từng đơn vị thành viên được ánh xạ vào đúng một tài khoản Tập đoàn có cùng bản chất kinh tế và tính chất số dư.
5. **Xuất báo cáo chuẩn định dạng CFS**:
   - Tệp Excel **`Group_CoA_Tap_Doan.xlsx`**: Danh mục toàn bộ tài khoản Tập đoàn 8 số kèm đầy đủ thuộc tính chuẩn CFS (`A`/`L`/`E`/`R`/`Exp`, `Dr`/`Cr`, `False`/`True`, ngày hiệu lực, chuẩn mực áp dụng...).
   - Tệp Excel **`Mapping_CoA_Don_Vi_vs_Group.xlsx`**: Bảng tổng hợp ánh xạ chi tiết theo từng đơn vị và theo dõi tỷ lệ bao phủ.

---

## 2. Điều kiện Kích hoạt (Trigger Conditions)

Kích hoạt Skill này khi người dùng yêu cầu:
- Thiết lập, rà soát hoặc chuẩn hóa Bộ Hệ thống Tài khoản (Group CoA) cho Tập đoàn / Tổng công ty.
- Thực hiện Mapping / ánh xạ danh mục tài khoản các công ty con vào Group CoA.
- Xử lý tệp `Subsidiaries CoA.xlsx` và sinh bộ mã CoA Tập đoàn 8 số.
- Đánh giá tính cân đối, phân loại ngắn hạn/dài hạn của hệ thống tài khoản hợp nhất.
- Bổ sung đơn vị mới vào hệ thống Group CoA hiện có của Tập đoàn.

---

## 3. Quy chuẩn Thiết kế Mã Tài khoản Tập đoàn 8 Chữ số

### Cấu trúc Mã: `XXXXYYYY` (8 chữ số)

| Cấu phần | Độ dài | Ý nghĩa | Ví dụ |
| :--- | :---: | :--- | :--- |
| **`XXXX`** (Prefix) | 4 số | Nhóm tài khoản chuẩn theo VAS/TT200/TT99 (Cấp 1 & Cấp 2) | `1111` (Tiền mặt VND), `1121` (TGNH VND), `1311` (Phải thu KH ngắn hạn), `1312` (Phải thu KH dài hạn), `2421` (CP trả trước ngắn hạn), `2422` (CP trả trước dài hạn), `3311` (Phải trả NB ngắn hạn), `3312` (Phải trả NB dài hạn), `3411` (Vay ngắn hạn), `3412` (Vay dài hạn)... |
| **`YYYY`** (Suffix) | 4 số | Phân loại chi tiết nghiệp vụ, loại tiền tệ, tính chất đối tượng (bên thứ 3 / nội bộ) và chỉ dấu kỳ hạn | `0010` (VND / Bên thứ ba), `0020` (Nội bộ / Bên liên quan), `0011` (USD), `0012` (EUR), `1001`–`1099` (Chi tiết ngắn hạn), `2001`–`2099` (Chi tiết dài hạn)... |

### Nguyên tắc Phân định Ngắn hạn và Dài hạn (Short-term vs Long-term)

| Nhóm nghiệp vụ | Mã Tập đoàn Ngắn hạn | Mã Tập đoàn Dài hạn |
| :--- | :--- | :--- |
| **Phải thu khách hàng** | `13110010` (Bên thứ 3), `13110020` (Nội bộ) | `13120010` (Bên thứ 3), `13120020` (Nội bộ) |
| **Phải thu nội bộ khác** | `13681001` – `13681099` (Ngắn hạn) | `13682001` – `13682099` (Dài hạn) |
| **Phải thu khác** | `13881001` – `13881099` (Ngắn hạn) | `13882001` – `13882099` (Dài hạn) |
| **Chi phí trả trước** | `24210010` – `24210099` (Ngắn hạn) | `24220010` – `24220099` (Dài hạn) |
| **Cầm cố, thế chấp, ký cược** | `13860010` (Ký quỹ, ký cược ngắn hạn) | `24410010` (Ký quỹ, ký cược dài hạn) |
| **Phải trả người bán** | `33110010` (Bên thứ 3), `33110020` (Nội bộ) | `33120010` (Bên thứ 3), `33120020` (Nội bộ) |
| **Chi phí phải trả** | `33510001` – `33510099` (Ngắn hạn) | `33520001` – `33520099` (Dài hạn) |
| **Phải trả nội bộ khác** | `33681001` – `33681099` (Ngắn hạn) | `33682001` – `33682099` (Dài hạn) |
| **Doanh thu chưa thực hiện** | `33870110` – `33870199` (Ngắn hạn) | `33870210` – `33870299` (Dài hạn) |
| **Phải trả khác** | `33881001` – `33881099` (Ngắn hạn) | `33882001` – `33882099` (Dài hạn) |
| **Vay và nợ tài chính** | `34110001` (Vay ngắn hạn), `34130101` (Thuê TC ngắn hạn) | `34110010` (Vay dài hạn), `34130121` (Thuê TC dài hạn) |
| **Nhận đặt cọc, ký cược** | `34410010` (Nhận ký quỹ ngắn hạn) | `34420010` (Nhận ký quỹ dài hạn) |
| **Dự phòng phải trả** | `35211001` – `35211099` (Dự phòng ngắn hạn) | `35221001` – `35221099` (Dự phòng dài hạn) |

---

## 4. Quy trình Thực hiện (Workflow)

### Bước 1: Tiếp nhận và Quét Động File Excel Đầu vào
- Tự động nhận diện tất cả các Sheet trong file CoA công ty con (ví dụ: `Subsidiaries CoA.xlsx`).
- Tự động phát hiện dòng tiêu đề (Header row) và các cột dữ liệu: `Mã tài khoản`, `Tên tài khoản`, `Tài khoản mẹ` (nếu có), `Đơn vị tính / Ngoại tệ`, `Tính chất số dư`.
- Đọc danh mục đơn vị thành viên để xác định phạm vi các công ty con thuộc Tập đoàn.

### Bước 2: Chuẩn hóa & Sinh Group CoA 8 Số
- Phân tích bản chất kế toán và kinh tế của từng tài khoản công ty con.
- Đối chiếu với chuẩn mực kế toán và tệp tham khảo (nếu có `GroupCoA_Ref.xlsx`).
- Tự động gán/sinh mã 8 chữ số chuẩn hóa, phân định rõ Ngắn hạn / Dài hạn và gán đầy đủ thuộc tính:
  - `Thuộc tính`: `A` (Tài sản), `L` (Nợ phải trả), `E` (Vốn CSH), `R` (Doanh thu & Thu nhập khác), `Exp` (Chi phí).
  - `Bên Dư`: `Dr` (Dư Nợ), `Cr` (Dư Có).
  - `Ngoại Bảng`: `False` (Nội bảng), `True` (Ngoại bảng).
  - `Hoạt động?`: `True`.
  - `Hiệu lực Từ`: `01/01/2025` (hoặc ngày bắt đầu niên độ kế toán).
  - `Chuẩn mực áp dụng`: `TT200 / TT99`.
  - `Tài khoản tương đồng`: Mã TK mẹ hoặc nhóm tương đương.

### Bước 3: Ánh xạ (Mapping) Tài khoản Đơn vị vào Group CoA
- Áp dụng thuật toán khớp quy tắc nghiệp vụ kết hợp phân tích ngữ nghĩa tên tài khoản:
  - Khớp trực tiếp mã gốc VAS.
  - Phân tích từ khóa đặc thù (tiền tệ VND/ngoại tệ, công nợ khách hàng, người bán, nội bộ/bên thứ 3, chi phí lương, khấu hao, giá vốn, thuế, v.v.).
  - Kế thừa bản chất từ tài khoản mẹ nếu tài khoản con không đủ thông tin.
- Đảm bảo **100% tài khoản công ty con** có mã Group CoA đích tương ứng.

### Bước 4: Xuất 2 Tệp Excel Kết quả
Chạy script thực thi:
```powershell
python ".agents/skills/group-coa-generator/scripts/generate_group_coa_and_mapping.py" --subsidiary-coa "Skill-GroupCoA Generator/Subsidiaries CoA.xlsx" --ref-coa "Skill-GroupCoA Generator/GroupCoA_Ref.xlsx" --output-dir "Skill-GroupCoA Generator/Output"
```

---

## 5. Cấu trúc Đầu ra Excel Chuẩn CFS

### 1. Tệp `Group_CoA_Tap_Doan.xlsx`
Bao gồm 3 sheet:
- **`Data`**: Danh mục toàn bộ tài khoản Group CoA 8 số chuẩn TT99/2025/TT-BTC kèm đầy đủ 12 trường thuộc tính chuẩn CFS (`Mã số Tài khoản`, `Tên Tài khoản`, `Phân loại Kỳ hạn`, `Thuộc tính` A/L/E/R/Exp, `Bên Dư` Dr/Cr, `Ngoại Bảng`, `Hoạt động?`, `Hiệu lực Từ`, `Chuẩn mực áp dụng`, `Bắt buộc`, `Phải chi tiết`, `Nguồn`).
- **`TK_Dac_Thu_Can_Bo_Sung`**: **Bảng so sánh tài khoản đặc thù của Đơn vị và Đề xuất bổ sung vào Group CoA**:
  - Phát hiện các tài khoản đặc thù tại đơn vị (Tiền POS, Quầy thu ngân, Clearing phân hệ AP-AR-GL, Voucher/E-Voucher, Hao hụt hàng tươi sống Fresh Food, Dịch vụ khách sạn C.92, BĐS đầu tư theo hạng mục...).
  - Đối chiếu với tình trạng hiện tại trong Group CoA (đang gộp vào TK chung).
  - Đề xuất mã Group CoA 8 số mới kèm Tên chuẩn hóa, Mức độ ưu tiên (Cao / Trung bình / Tùy chọn), Mục đích/Tác động nghiệp vụ CFS và Khuyến nghị hành động cụ thể cho Tập đoàn.
- **`Info`**: Metadata tổng quan, ngày xuất, số lượng TK theo từng nhóm và bảng chú thích màu sắc, chỉ dẫn nghiệp vụ.

### 2. Tệp `Mapping_CoA_Don_Vi_vs_Group.xlsx`
Bao gồm **7 sheet** phân tích chuyên sâu:
1. **`Tong_Hop_Mapping`**: Bảng tổng hợp toàn bộ các dòng **Tài khoản con cấp thấp nhất (Leaf Accounts)** được dùng để hạch toán thực tế kèm mã Group CoA 8 số đích, tên Group CoA, gợi ý kỳ hạn (NH/DH), chỉ dấu TK Bắt buộc (`✔`) và TK Phải chi tiết (`✔`). Đã tự động loại bỏ các tài khoản mẹ tổng hợp cấp trên.
2. **`Rui_Ro_Mapping`**: **Bảng tổng hợp các Tài khoản có rủi ro sai về mặt Mapping**:
   - Cảnh báo các tài khoản lá có rủi ro lệch Kỳ hạn (Ngắn hạn vs Dài hạn), rủi ro Giao dịch Nội bộ (chưa map vào 136/336), rủi ro TK Kỹ thuật / Trung gian Clearing (AP-AR, AP-FA, Cash clearing), rủi ro Công nợ Voucher / Đối tác phát hành.
   - Phân loại Mức độ Rủi ro (`Cao`, `Trung bình`, `Thấp`), chỉ rõ Mô tả Rủi ro Chi tiết và Khuyến nghị Điều chỉnh / Kiểm tra.
3. **`Danh_Sach_TK_Me_Loai_Bo`**: **Bảng danh sách các Tài khoản mẹ tổng hợp được loại bỏ khỏi bảng mapping lá**:
   - Thống kê chi tiết các tài khoản mẹ cấp trên (ví dụ: `138`, `1388`, `13881`), độ dài cấp mã, số lượng tài khoản con trực thuộc, danh sách tài khoản con đại diện và lý do loại bỏ ("Là tài khoản mẹ tổng hợp, đơn vị chỉ hạch toán trên các tiểu khoản lá cấp chi tiết nhất").
4. **`Danh_Gia_Don_Vi_Thieu_TK`**: Đánh giá mức độ tuân thủ của từng Đơn vị thành viên (128 đơn vị) và Hệ thống phần mềm kế toán, thống kê tỷ lệ đạt/thiếu TK Bắt buộc (`x/48`) và TK Phải chi tiết (`y/34`), điểm hoàn thành (%), trạng thái đánh giá và khuyến nghị hành động cụ thể.
5. **`Chi_Tiet_TK_Thieu`**: Bảng kê chi tiết từng tài khoản Bắt buộc và tài khoản Chi tiết bị thiếu ở từng đơn vị/hệ thống, chỉ rõ mục đích nghiệp vụ CFS (dòng tiền F02, Bảng CĐKT B01, Thuyết minh thuế, Khử trùng nội bộ...) và khuyến nghị mở tiểu khoản tại đơn vị.
6. **`Mapping_Theo_He_Thong`**: Thống kê số lượng đơn vị sử dụng, số lượng TK lá đã map và tỷ lệ hoàn thành theo từng hệ thống phần mềm kế toán.
7. **`Kiem_Tra_Do_Bao_Phu`**: Bảng tổng hợp kiểm soát chất lượng (Độ bao phủ 100%, phân loại chuẩn xác Leaf/Parent Accounts, 0 TK `[Auto]`, đảm bảo 48/48 TK Bắt buộc và 34/34 TK Phải chi tiết).

---

## 6. Tham số Dòng lệnh (CLI Usage)

```powershell
python ".agents/skills/group-coa-generator/scripts/generate_group_coa_and_mapping.py"
```

