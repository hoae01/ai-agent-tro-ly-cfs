# Knowledge Base: Hướng Dẫn Xử Lý Chênh Lệch Chỉ Tiêu Nhóm CF Check - Lãi Tiền Gửi & Tiền Cho Vay

Tài liệu này hướng dẫn chi tiết cách phát hiện nguyên nhân, kiểm tra và xử lý các khoản chênh lệch kiểm tra chéo (Cross-check) giữa **Phát sinh Nợ TK 138/128 (Phải thu lãi tiền gửi, tiền cho vay)** và **Phát sinh Có TK 515 (Doanh thu từ lãi tiền gửi, tiền cho vay)** trong hệ thống Báo cáo Tài chính CFS.

---

## I. Nguyên Tắc Hạch Toán Chuẩn N mực & Nguyên Tắc Lên Báo Cáo

### 1. Quy tắc ghi nhận đúng nguyên tắc:
Để hệ thống Báo cáo Lưu chuyển tiền tệ (BCLCTT) lên số liệu tự động chính xác và không bị lỗi Kiểm tra chéo (CF Check), các giao dịch liên quan đến lãi tiền gửi và tiền cho vay phải được ghi nhận đầy đủ qua tài khoản trung gian công nợ phải thu:

- **Bước 1: Ghi nhận doanh thu lãi phát sinh:**
  - **Dr (Nợ) TK 1388xxx / 1284xxx**: Phải thu từ lãi tiền gửi, tiền cho vay
  - **Cr (Có) TK 515xxxx**: Doanh thu từ lãi tiền gửi, tiền cho vay
- **Bước 2: Ghi nhận tiền gửi ngân hàng thu về:**
  - **Dr (Nợ) TK 112xxxx**: Tiền gửi ngân hàng
  - **Cr (Có) TK 1388xxx / 1284xxx**: Phải thu từ lãi tiền gửi, tiền cho vay

### 2. Tác hại của bút toán ghi tắt:
Bất kỳ giao dịch nào không ghi theo nguyên tắc trên đều dẫn đến kiểm tra chéo cho ra giá trị sai do BCLCTT lên số tự động bị sai.
- **Cách kế toán ghi tắt (SAI NGUYÊN TẮC):**
  - **Dr (Nợ) TK 112xxxx**: Tiền gửi ngân hàng
  - **Cr (Có) TK 515xxxx**: Doanh thu từ lãi tiền gửi, tiền cho vay
- **Hệ quả**: Việc ghi tắt làm thiếu phát sinh Nợ của TK `1388xxx`/`1284xxx` – Phải thu từ lãi tiền gửi, tiền cho vay, dẫn đến BCLCTT lấy sai giá trị phát sinh và kiểm tra chéo báo lỗi chênh lệch.

---

## II. Các Nguyên Nhân Thường Gặp Gây Chênh Lệch

| STT | Nhóm nguyên nhân | Chi tiết bút toán & Hành vi | Ảnh hưởng lên CF Check |
| :--- | :--- | :--- | :--- |
| **1** | **Ghi tắt trực tiếp vào TK Tiền (112)** | Kế toán hạch toán Nợ 112 / Có 515 trực tiếp, bỏ qua TK trung gian 1388 / 1284. | PS Có 515 tăng nhưng PS Nợ 1388 / 1284 không tăng $\rightarrow$ **A < B** (Thiếu PS Nợ Nhóm A). |
| **2** | **Bút toán phân loại lại giữa các TK (Reclassification)** | Chuyển dư/phát sinh nội bộ giữa các khoản phải thu (vd: Dr 1388 / Cr 1388, Dr 1284 / Cr 1388) hoặc phân loại lại Doanh thu (Dr 515 / Cr 515). | Tăng PS Nợ 1388/1284 ảo mà không tăng 515 hoặc ngược lại $\rightarrow$ Lệch tổng phát sinh. |
| **3** | **Sai Tài khoản đối ứng (Incorrect Pair Account)** | Hạch toán Nợ 1388 / Có 5158 (Doanh thu tài chính khác) hoặc Nợ 1388116 (Phải thu khác) / Có 51511. | Một bên chỉ tiêu có phát sinh, bên kia không có phát sinh. |
| **4** | **Bút toán điều chỉnh Hợp nhất (ADJ)** | Bút toán điều chỉnh ghi âm / dương phân loại tài chính hoặc kết chuyển không đồng bộ giữa 138/128 và 515. | Gây chênh lệch giữa Phát sinh thô và Phát sinh Net sau điều chỉnh. |

---

## III. Hướng Dẫn Các Bước Phát Hiện & Truy Vết Nguyên Nhân

### Bước 1: Trích xuất Bảng Cân đối Thử (Trial Balance - TB) và Sổ Nhật ký chung (General Ledger - GL)
- Kế toán kết xuất file dữ liệu TB từ CFS hoặc phần mềm ERP.
- Lọc danh sách các tài khoản thuộc đối tượng kiểm tra chéo:
  - **Nhóm Cross-check A**: Phát sinh Nợ TK `1283121`, `1283122`, `1283222`, `1388132`, `1388133` (Phải thu lãi vay, lãi tiền gửi).
  - **Nhóm Cross-check B**: Phát sinh Có TK `51511`, `51512` (Doanh thu lãi tiền gửi, tiền cho vay).

### Bước 2: Phân tích đối ứng và tìm điểm lệch
- Đối chiếu cặp tài khoản đối ứng: Đảm bảo đối ứng của TK 1388/1284 là TK 515, và đối ứng của TK 515 là TK 1388/1284.
- Kiểm tra các dòng có `Nhóm nghiệp vụ` hoặc `Mã giao dịch` đặc biệt (như `ADJ`, `BF_ADJ`, bút toán điều chỉnh phân loại lại).

---

## IV. Quy Trình Xử Lý Chênh Lệch Trên CFS

Tùy thuộc vào phương thức đẩy dữ liệu của đơn vị (**Đồng bộ API** hay **Upload Excel**), kế toán lựa chọn cách xử lý tương ứng:

### 🎯 Trường hợp 1: Đơn vị Đồng bộ Dữ liệu tự động qua API (ERP: FAST, SAP, Oracle...)
Dữ liệu có thuộc tính `Mã giao dịch` hệ thống (như `FAST_BCONS_FBO`):

* **Cách 1.1: Hạch toán bút toán điều chỉnh bổ sung trực tiếp trên CFS (Khuyên dùng)**
  1. Trên giao diện CFS, truy cập: **`Hợp nhất` $\rightarrow$ `Bút toán Đ/chỉnh`**.
  2. Kế toán hạch toán bút toán bổ sung/điều chỉnh trên CFS để chỉnh lại phát sinh Nợ/Có của các TK ảnh hưởng đến BCLCTT mà không cần can thiệp lại dữ liệu gốc của kỳ đã đóng trên ERP.
  3. Bút toán bổ sung ví dụ:
     - **Dr TK 1388xxx**: $+\Delta$ (hoặc $-\Delta$)
     - **Cr TK 1388xxx**: $+\Delta$ (hoặc $-\Delta$)
  4. Lưu bút toán và kiểm tra lại màn hình Kiểm tra chéo.

* **Cách 1.2: Điều chỉnh trực tiếp trên phần mềm ERP đơn vị & Đồng bộ lại API**
  1. Trên phần mềm ERP (FAST, SAP...), kế toán hủy hoặc hạch toán điều chỉnh bổ sung bút toán chuẩn nguyên tắc.
  2. **Lưu ý quan trọng**: Khi hạch toán TK `1388xxx`/`1284xxx`, bắt buộc phải gán đúng mã đối tượng công nợ để CFS nhận diện đối tượng lên thuyết minh và thực hiện khử trùng giao dịch nội bộ.
  3. Trên giao diện CFS, truy cập: **`BÁO CÁO` $\rightarrow$ `B/cáo T.chính & T.minh` $\rightarrow$ `Bảng cân đối Thử` $\rightarrow$ `Đồng bộ số liệu`**.
  4. Kiểm tra lại kết quả trên màn hình kiểm tra chéo.

---

### 🎯 Trường hợp 2: Đơn vị Tải lên File Excel thủ công (Upload Excel)
Dữ liệu không qua kết nối API trực tiếp:

1. **Chỉnh sửa file Excel dữ liệu đầu vào**:
   - Kế toán bổ sung dòng hạch toán đúng nguyên tắc hoặc điều chỉnh lại số phát sinh Nợ/Có của TK 1388/1284 và 515 trong file Excel theo đúng thực tế.
2. **Tải lại file Excel lên CFS**:
   - Truy cập giao diện Upload dữ liệu của CFS $\rightarrow$ Chọn lại file Excel đã sửa $\rightarrow$ Thực hiện Upload lại.
3. **Kiểm tra kết quả**: Vào màn hình Kiểm tra chéo để xác nhận số liệu đã cân khớp ($A - B = 0$).

---

> [!NOTE]
> **Ghi chú nghiệp vụ**: Khi hạch toán các tài khoản phải thu công nợ (`1388`/`1284`), nếu là giao dịch với các công ty con/công ty liên kết trong cùng Tập đoàn, phải luôn chọn đúng thuộc tính công nợ nội bộ (`nội bộ`) để hệ thống CFS tự động khử trùng khi lập Báo cáo Tài chính Hợp nhất.
