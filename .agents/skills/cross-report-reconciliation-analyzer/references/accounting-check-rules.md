# Accounting Cross-Check Rules & Audit Hypotheses

Tài liệu này tổng hợp các quy tắc kiểm tra chéo kế toán và các giả thuyết nguyên nhân tiềm năng phục vụ việc định hướng xử lý chênh lệch số liệu báo cáo tài chính.

> [!IMPORTANT]
> Mọi nguyên nhân đề xuất trong báo cáo phải được ghi nhận dưới dạng **"Giả thuyết / Nguyên nhân tiềm năng cần kiểm tra"**. Tuyệt đối không khẳng định chắc chắn nguyên nhân khi chưa có dữ liệu bút toán chi tiết (nhật ký chung, sổ cái).

---

## 1. BS Equation Check (Kiểm tra Cân đối Bảng Cân đối kế toán)
- **Công thức đối chiếu**:
  `Tổng tài sản = Tổng nguồn vốn`
- **Tình trạng chênh lệch xảy ra khi**:
  `Tổng tài sản - Tổng nguồn vốn != 0`
- **Các nguyên nhân tiềm năng cần kiểm tra**:
  - **Lỗi Bảng Cân đối số phát sinh (Trial Balance)**: Cân đối số phát sinh của đơn vị nguồn chưa cân.
  - **Thiếu tài khoản trong sơ đồ ánh xạ (Mapping)**: Một hoặc nhiều tài khoản sổ cái chưa được cấu hình đưa vào chỉ tiêu tài sản hoặc nguồn vốn.
  - **Nhầm lẫn trong ánh xạ chỉ tiêu**: Tài khoản tài sản bị phân loại nhầm sang nguồn vốn hoặc ngược lại.
  - **Lỗi xử lý Lợi nhuận sau thuế chưa phân phối**: Chưa kết chuyển hoặc kết chuyển sai lợi nhuận sau thuế chưa phân phối của kỳ hiện tại.
  - **Bút toán điều chỉnh hợp nhất một phía**: Bút toán điều chỉnh hoặc loại trừ tại cấp tập đoàn mới ghi nhận một vế (Tài sản hoặc Nguồn vốn).
  - **Lỗi carry-forward**: Số dư đầu kỳ của tài sản hoặc nguồn vốn bị lấy sai lệch so với số dư cuối kỳ trước đã kiểm toán.
  - **Lỗi tổng hợp dữ liệu (Rollup Error)**: Công thức tính tổng hợp của các đơn vị cấp trên bị cộng thiếu/thừa đơn vị thành viên.

---

## 2. Lợi nhuận trước thuế trên CF so với P&L
- **Công thức đối chiếu**:
  `Lợi nhuận trước thuế (Lưu chuyển tiền tệ) = Lợi nhuận trước thuế (Kết quả kinh doanh)`
- **Các nguyên nhân tiềm năng cần kiểm tra**:
  - **Không đồng nhất trong sơ đồ ánh xạ (Mapping)**: Chỉ tiêu Lợi nhuận trước thuế ở báo cáo CF và báo cáo P&L tham chiếu đến các nguồn tài khoản hoặc chỉ tiêu khác nhau.
  - **Lưu chuyển tiền tệ lấy sai chỉ tiêu**: Bản báo cáo lưu chuyển tiền tệ (nhất là theo phương pháp gián tiếp) bị lấy sai lệch điểm bắt đầu (chỉ tiêu Lợi nhuận trước thuế).
  - **Bút toán điều chỉnh chưa đồng bộ**: Một điều chỉnh kết quả kinh doanh (ảnh hưởng PBT) đã được thực hiện nhưng chưa cập nhật vào báo cáo lưu chuyển tiền tệ.
  - **Sai lệch phiên bản dữ liệu**: Dữ liệu P&L và CF được lấy từ các phiên bản cập nhật khác nhau của cùng một đơn vị.
  - **Chênh lệch phạm vi hợp nhất**: Có sự không nhất quán về các đơn vị thành viên được đưa vào phạm vi tổng hợp của hai báo cáo.

---

## 3. Tiền & Tương đương tiền trên CF so với BS
- **Công thức đối chiếu**:
  `Tiền và tương đương tiền cuối kỳ (Lưu chuyển tiền tệ) = Tiền và tương đương tiền (Bảng cân đối kế toán)`
- **Các nguyên nhân tiềm năng cần kiểm tra**:
  - **Mapping tài khoản tiền không đồng nhất**: Các tài khoản tiền gửi, tiền mặt hoặc tương đương tiền (ví dụ: các khoản đầu tư ngắn hạn dưới 3 tháng) được phân loại khác nhau giữa BS và CF.
  - **Thiếu hoặc thừa tài khoản tiền**: Sổ cái có tài khoản tiền mới phát sinh nhưng chưa được cấu hình vào báo cáo tiền tệ.
  - **Phân loại sai tiền gửi có kỳ hạn**: Tiền gửi có kỳ hạn dài hơn 3 tháng bị nhầm là tương đương tiền hoặc ngược lại.
  - **Chênh lệch tỷ giá đánh giá lại**: Chênh lệch tỷ giá hối đoái chưa thực hiện đối với các khoản mục tiền ngoại tệ chưa được phản ánh đúng vế hoặc đồng bộ giữa hai báo cáo.
  - **Chưa cập nhật số dư cuối kỳ trên CF**: Báo cáo CF chưa chạy cập nhật công thức hoặc chạy thiếu bút toán kết chuyển dòng tiền.
  - **Bút toán điều chỉnh một phía**: Bút toán điều chỉnh số dư tiền chỉ được hạch toán ở BS mà chưa cập nhật vào dòng tiền CF tương ứng.

---

## 4. Số dư TK Chi phí trung gian (621, 622, 623, 627) bằng 0
- **Công thức đối chiếu**:
  `Số dư cuối kỳ của các tài khoản 621, 622, 623, 627 = 0`
- **Các nguyên nhân tiềm năng cần kiểm tra**:
  - **Chưa thực hiện kết chuyển**: Đơn vị chưa chạy bút toán kết chuyển chi phí cuối kỳ.
  - **Kết chuyển thiếu hoặc sai tỷ lệ**: Bút toán kết chuyển được lập nhưng không kết chuyển hết 100% số dư sang TK 154 (Chi phí SXKD dở dang) hoặc TK 632 (Giá vốn hàng bán).
  - **Hạch toán trực tiếp vào tài khoản trung gian sau khi đã khóa sổ**: Phát sinh bút toán hạch toán tay vào tài khoản 62x sau khi đã chạy bút toán kết chuyển tự động.
  - **Lỗi dữ liệu chưa khóa sổ (Open Ledger)**: Kỳ kế toán chưa được đóng, dữ liệu đang trong quá trình điều chỉnh.
  - **Mapping sai lệch**: Tài khoản khác bị gán nhầm mã hoặc cấu trúc danh mục tài khoản (Chart of Accounts) bị thay đổi dẫn đến lấy sai tài khoản.

---

## 5. Đối chiếu số dư Bảng Cân đối kế toán và Thuyết minh AR/AP
- **Công thức đối chiếu**:
  `Số dư chỉ tiêu trên BS (Phải thu khách hàng, Phải trả người bán, Vay nợ,...) = Tổng số dư tương ứng trên Thuyết minh chi tiết AR/AP`
- **Các nguyên nhân tiềm năng cần kiểm tra**:
  - **Thiếu hoặc thừa tài khoản trong thuyết minh**: Một số tài khoản chi tiết (ví dụ: phải thu khách hàng nội bộ hoặc phải thu khác) bị bỏ sót khi lập bảng thuyết minh chi tiết.
  - **Sai lệch phân loại Ngắn hạn / Dài hạn**: Một khoản mục được phân loại là ngắn hạn trên BS nhưng lại thuyết minh ở phần dài hạn (hoặc ngược lại).
  - **Sai lệch phân loại Phải thu / Phải trả**: Việc bù trừ công nợ hoặc phân loại nhầm tài khoản lưỡng tính (như 131, 331) dẫn đến số liệu tổng hợp BS lệch so với thuyết minh chi tiết.
  - **Điều chỉnh hợp nhất chưa đồng bộ**: Bút toán loại trừ công nợ nội bộ mới hạch toán ở cấp tổng hợp mà chưa điều chỉnh ở bảng thuyết minh chi tiết tương ứng của đơn vị.
  - **Sai phiên bản hoặc phạm vi dữ liệu**: Bảng thuyết minh được chiết xuất từ hệ thống quản trị công nợ chi tiết ở một thời điểm khác so với thời điểm chốt số liệu sổ cái BS.
