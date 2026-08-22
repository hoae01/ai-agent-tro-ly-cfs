# Bộ Quy Tắc Ánh Xạ Ngữ Nghĩa & Phân Loại Rủi Ro Mapping (group-coa-generator)

Tài liệu này tổng hợp toàn bộ các quy tắc nghiệp vụ kế toán, động cơ ánh xạ ngữ nghĩa (Semantic Content-Aware Mapping) và ma trận phát hiện rủi ro mapping áp dụng trong Skill `group-coa-generator`.

---

## 1. Quy Tắc Ánh Xạ Ngữ Nghĩa Chuyên Sâu Theo Nhóm Tài Khoản

### Nhóm 138: Phải Thu Khác & Tài Sản Thiếu Chờ Xử Lý

1. **`13810010` - Tài sản thiếu chờ xử lý**:
   - Điều kiện: Mã TK bắt đầu bằng `1381` HOẶC tên tài khoản chứa một trong các từ khóa: `"thiếu chờ xử lý"`, `"thừa thiếu kiểm kê"`, `"thiếu thu ngân"`, `"tài sản thiếu"`, `"bình cash thu ngân"`, `"hàng hóa cho xử lý"`.
   - Ví dụ: `138100` (*Tài sản thiếu chờ xử lý*), `138110` (*Phải thu tiền thiếu từ thu ngân*), `138120` (*Hàng hóa hao hụt sau kiểm kê*), `13811` (*TK thừa thiếu thu ngân - Lễ Tân*).
2. **`13880011` - Phải thu khác/cổ tức và lợi nhuận được chia**:
   - Điều kiện: Tên chứa `"cổ tức"`, `"lợi nhuận được chia"`, `"lợi nhuận chia"` HOẶC mã chứa `1388121`, `1388221`.
3. **`13880020` - Phải thu khác có kỳ hạn còn lại trên 12 tháng (Dài hạn)**:
   - Điều kiện: Tên chứa từ khóa dài hạn (`"dài hạn"`, `"dai han"`, `"> 12"`, `"trên 12"`) nhưng không thuộc hoạt động SXKD chuyên biệt.
   - Ví dụ: `13882` (*Phải thu dài hạn khác*), `138822`, `138823`, `1388238`.
4. **`13880030` - Phải thu dài hạn khác - Hoạt động SXKD**:
   - Điều kiện: Tên chứa đồng thời từ khóa dài hạn và (`"sxkd"`, `"sản xuất kinh doanh"`, `"hđ sxkd"`).
   - Ví dụ: `138821` (*Phải thu dài hạn khác: HĐSXKD*), `1388218`, `1388228`.
5. **`13880040` - Phải thu khác - Ngắn hạn (Mặc định cho các khoản phải thu khác thông thường)**:
   - Điều kiện: Tất cả các tài khoản `138`, `138000`, `1388`, `13881`, `1382`, `1383`, `1385`, `1389` mang tên `"Phải thu khác"`, `"Phải thu ngắn hạn khác"`, `"Phải thu NCC"`, `"Phải thu cổ phần hóa"`, `"Phải thu người lao động"`, v.v.

---

### Nhóm 338: Phải Trả Khác & Các Khoản Phải Nộp

1. **`33810010` - Tài sản thừa chờ giải quyết**: Tên chứa `"thừa chờ giải quyết"`, `"tài sản thừa"`, `"thừa thu ngân"` hoặc mã `3381`.
2. **`33820010` - Kinh phí công đoàn**: Tên chứa `"công đoàn"` hoặc mã `3382`.
3. **`33830010` - Bảo hiểm xã hội**: Tên chứa `"xã hội"`, `"bhxh"` hoặc mã `3383`.
4. **`33840010` - Bảo hiểm y tế**: Tên chứa `"y tế"`, `"bhyt"` hoặc mã `3384`.
5. **`33850010` - Phải trả về cổ phần hoá**: Tên chứa `"cổ phần hoá"`, `"cổ phần hóa"` hoặc mã `3385`.
6. **`33860010` - Bảo hiểm thất nghiệp**: Tên chứa `"thất nghiệp"`, `"bhtn"` hoặc mã `3386`.
7. **`33870010` / `33870020` - Doanh thu chưa thực hiện (Ngắn hạn / Dài hạn)**: Tên chứa `"chưa thực hiện"`.
8. **`33880010` / `33880020` - Phải trả, phải nộp khác (Ngắn hạn / Dài hạn)**: Mặc định cho các khoản phải trả khác.

---

### Nhóm 111, 112, 113: Tiền Mặt, Tiền Gửi & Tiền Đang Chuyển

- **`11210020` - Tiền thu từ máy POS / Cổng thanh toán**: Tên chứa `"pos"`, `"máy pos"`, `"cổng thanh toán"`.
- **`11220011`–`11220017` - Ngoại tệ chi tiết**: Khớp chính xác theo mã ngoại tệ USD, EUR, GBP, HKD, JPY, SGD, AUD.
- **`11310020` - Tiền đang chuyển trung gian Cash Clearing**: Tên chứa `"cash clearing"`, `"clearing"`.

---

## 2. Ma Trận Phát Hiện & Phân Loại Rủi Ro Mapping (`Rui_Ro_Mapping`)

| Nhóm Rủi ro | Dấu hiệu Nhận diện | Mức độ | Khuyến nghị Hành động |
| :--- | :--- | :---: | :--- |
| **1. Lệch Kỳ hạn (Ngắn hạn vs Dài hạn)** | Tên đơn vị ghi `Dài hạn` nhưng Group CoA là `Ngắn hạn` (hoặc ngược lại). | **Cao** | Chuyển mapping sang mã Group CoA đúng kỳ hạn để bảo đảm tính chuẩn xác của Bảng CĐKT B01. |
| **2. Giao dịch Nội bộ chưa phân loại** | Tên đơn vị chứa `"nội bộ"`, `"liên hiệp"`, `"chi nhánh phụ thuộc"` nhưng Group CoA là tài khoản bên thứ 3 (không thuộc 136/336). | **Cao** | Kiểm tra phạm vi khử trùng giao dịch nội bộ CFS và chuyển sang TK 136/336 nếu là nội bộ tập đoàn. |
| **3. Tài khoản Kỹ thuật / Trung gian Clearing** | Tên đơn vị chứa `"clearing"`, `"ar-ap"`, `"ap-fa"`, `"fa tool"`, `"ar-gl"`, `"ap-cm"` nhưng đang map vào TK tài sản/chi phí thông thường. | **Trung bình** | Bắt buộc đối soát số dư TK clearing về 0 trước khi lập BCTC hợp nhất hoặc chuyển sang TK `11310020`. |
| **4. Công nợ Voucher & Đối tác phát hành** | Tên đơn vị chứa `"voucher"`, `"e-voucher"`, `"phiếu mua hàng"`, `"payoo"` đang map gộp vào tài khoản chung. | **Trung bình** | Khuyến nghị Tập đoàn mở mã chi tiết `13110040` (Thu Voucher) và `33880030` (Thu hộ quầy thuê). |

---

## 3. Quy Tắc Phân Tách Tài Khoản Mẹ vs Tài Khoản Lá

```
Một tài khoản A trong Hệ thống S:
  - Nếu TỒN TẠI tài khoản B trong S sao cho len(B) > len(A) và B.startswith(A):
      => A là TÀI KHOẢN MẸ (Parent Account).
      => Xử lý: Tích 'TK mẹ? = ✔', để trống mã và tên Group CoA trong Tong_Hop_Mapping.
      => Đồng thời ghi 1 dòng vào sheet Danh_Sach_TK_Me_Loai_Bo.
  - Ngược lại:
      => A là TÀI KHOẢN LÁ (Leaf Account).
      => Xử lý: Cột 'TK mẹ?' để trống, thực hiện ánh xạ 100% vào Group CoA 8 số.
```
