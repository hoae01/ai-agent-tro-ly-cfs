---
name: Daily Reconciliation Assistant
description: Tự động hóa quy trình đối soát dữ liệu CFS hàng ngày cho các dự án (BCons, OAG, VIMC), cập nhật lịch sử file Control, so sánh với ngày trước đó, xác định các đơn vị cần ưu tiên xử lý và tạo email báo cáo HTML.
---

# Hướng dẫn sử dụng Skill Đối soát Hàng ngày (Daily Reconciliation Assistant)

Skill này hỗ trợ đối soát dữ liệu CFS, ghi nhận lịch sử vào các file Control, và tạo email báo cáo HTML tự động.

## Khi nào kích hoạt Skill
Kích hoạt skill này khi người dùng yêu cầu thực hiện một trong các tác vụ sau:
- "đối soát dữ liệu hôm nay" / "chạy báo cáo đối soát"
- "tổng hợp tình trạng dự án"
- "tách dữ liệu theo dự án BCons, OAG, VIMC"
- "tạo email báo cáo đối soát"

## Các quy tắc nghiêm ngặt bắt buộc tuân thủ (Constraints)
Khi trình bày báo cáo hoặc email, AI Agent **phải tuân thủ các nguyên tắc nghiệp vụ và định dạng** sau:
1. **Bắt buộc phải có file Excel đầu vào**: Chỉ thực hiện phân tích và sinh báo cáo khi có ít nhất một trong các tệp Excel đầu vào trong thư mục `Project/[Tên_Dự_Án]/Input/` tương ứng (ví dụ: `inter-ar-ap.xlsx`, `inter-sale-pur.xlsx`). AI Agent phải chủ động nhắc nhở người dùng cung cấp/kiểm tra đầy đủ dữ liệu trong folder Input trước khi chạy.
2. **Không tự tạo số liệu**: Mọi số liệu trong báo cáo và email phải được truy xuất trực tiếp từ các file Excel trong thư mục `Input/`. Tuyệt đối không giả định hay tự điền số liệu.
3. **Không tự suy đoán nguyên nhân**: Chỉ chỉ ra chênh lệch dữ liệu (ví dụ: số giao dịch chưa khớp, chưa ghi sổ), tuyệt đối không phỏng đoán hay đưa ra nguyên nhân chênh lệch (như lỗi hệ thống, nhập liệu chậm, v.v.).
4. **Không tự đặt thời hạn**: Không tự ý đặt thời hạn xử lý chênh lệch trong email (ví dụ: "yêu cầu xử lý trước 17h ngày mai") trừ khi người dùng chỉ định rõ ràng.
5. **Không kết luận đơn vị sai**: Khi có chênh lệch giữa hai đơn vị, chỉ hiển thị thông tin chênh lệch mà không đưa ra kết luận đơn vị nào làm sai hoặc chịu trách nhiệm.
6. **So sánh lịch sử trung thực**: Chỉ tính toán phần trăm tăng/giảm nếu có dữ liệu lịch sử đối soát của ngày hôm trước trong file Control. Nếu không có dữ liệu lịch sử, ghi chú rõ ràng.
7. **Cấu trúc HTML gộp duy nhất**: Báo cáo lưu tại `Output/[Tên_Dự_Án]/Đối chiếu giao dịch nội bộ/Bao_cao_doi_chieu_noi_bo_YYYY-MM-DD.html` và `Project/[Tên_Dự_Án]/Output/Bao_cao_doi_chieu_noi_bo_YYYY-MM-DD.html` phải được chia thành 2 phần rõ rệt:
   - **Phần 1: Tin nhắn gửi Tập đoàn (Zalo/Teams/Viber)**: Định dạng Rich Text HTML có thưa gửi, nút **📋 Sao chép tin nhắn**, hộp cảnh báo màu cam nổi bật chỉ ra top 3-5 đơn vị có số giao dịch lỗi/chưa khớp/chưa ghi sổ lớn nhất để ưu tiên đôn đốc xử lý trước. Không liệt kê danh sách chênh lệch chi tiết của tất cả các đơn vị trong tin nhắn.
   - **Phần 2: Báo cáo chi tiết các đơn vị**: Bảng biểu HTML chi tiết đầy đủ (Đơn vị, Số GD, Giá trị), các dòng dữ liệu chênh lệch được sắp xếp top-down theo số lượng giao dịch lỗi giảm dần và highlight top 5 đơn vị lệch lớn nhất.

## Quy trình Thực hiện (Workflow)

### Bước 1: Chạy script phân tích đối soát
Chạy script Python nằm tại:
`[reconciliation_analyzer.py](file:///.agents/skills/daily_reconciliation/scripts/reconciliation_analyzer.py)`

Lệnh chạy:
```powershell
python ".agents/skills/daily_reconciliation/scripts/reconciliation_analyzer.py" --date "YYYY-MM-DD"
```

### Bước 2: Kiểm tra kết quả
Script sẽ quét tất cả các dự án trong thư mục `Project/`, cập nhật tệp tin `Daily_Reconciliation_Control.xlsx` tương ứng và xuất tệp báo cáo HTML hợp nhất riêng lẻ cho từng dự án vào thư mục `Output/<Tên_Dự_Án>/Đối chiếu giao dịch nội bộ/` và `Project/<Tên_Dự_Án>/Output/` dưới định dạng tên file kèm theo ngày đối soát (ví dụ: `Bao_cao_doi_chieu_noi_bo_YYYY-MM-DD.html`).

### Bước 3: Phản hồi cho người dùng
- Hiển thị tóm tắt ngắn gọn về kết quả chạy đối soát của từng dự án cho người dùng.
- Cung cấp liên kết trực tiếp tới các file HTML báo cáo được tạo ra trong thư mục `Output/` để người dùng có thể nhấp vào mở và copy sang Outlook/Zalo.
- Khẳng định các quy tắc nghiệp vụ và cấu trúc báo cáo 2 phần đã được áp dụng đầy đủ.
