---
name: data-upload-progress-analyzer
description: Phân tích và theo dõi tiến độ Upload dữ liệu tài chính (TB, AP, AR, SAL, PUR) của các đơn vị từ tệp Status_Company.xlsx. Phân loại theo khối đơn vị, loại trừ nút hợp nhất .CS, xác định đơn vị hoàn thành và chưa thực hiện, xuất báo cáo HTML 3 phần và tệp Excel chuyên nghiệp. Sử dụng khi người dùng yêu cầu kiểm tra tiến độ upload dữ liệu, tình hình nộp file của các đơn vị hoặc đôn đốc nộp dữ liệu CFS.
---

# Hướng dẫn sử dụng Skill Phân tích Tiến độ Upload Dữ liệu (data-upload-progress-analyzer)

Skill này hỗ trợ theo dõi, đánh giá và tổng hợp tiến độ hoàn thành upload các phân hệ dữ liệu tài chính phục vụ hệ thống CFS (Bảng cân đối phát sinh TB, Công nợ phải trả AP, Công nợ phải thu AR, Doanh thu bán hàng SAL, Chi phí mua hàng PUR) từ file Excel đầu vào `Status_Company.xlsx`. Tự động nhận diện các đơn vị chưa nộp, phân loại theo khối/nhóm đơn vị và xuất báo cáo HTML gộp 3 phần cùng tệp Excel (.xlsx) chuẩn CFS UI/UX.

## 1. Goal (Mục tiêu nghiệp vụ)
- Đọc dữ liệu từ file Excel `Status_Company.xlsx` trong thư mục `Project/[Project]/Input/` hoặc `Project/[Project]/`.
- Quy ước giá trị dữ liệu:
  - `0`: Chưa Upload.
  - `1`: Đã Upload (Upload rồi).
- Đánh giá 5 phân hệ dữ liệu chuẩn:
  1. `TB`: Bảng cân đối số phát sinh (Trial Balance).
  2. `AP`: Công nợ phải trả nội bộ (Intercompany Accounts Payable).
  3. `AR`: Công nợ phải thu nội bộ (Intercompany Accounts Receivable).
  4. `SAL`: Doanh thu bán hàng nội bộ (Intercompany Sales).
  5. `PUR`: Mua hàng & Chi phí nội bộ (Intercompany Purchase).
- Lọc đơn vị:
  - Chỉ giữ lại các đơn vị đơn lẻ để đánh giá.
  - Tự động loại bỏ các bộ sổ hợp nhất kết thúc bằng `.CS` (như `SGC.CS`, `A.00-VPLH.CS`...) khỏi danh sách đơn vị nộp dữ liệu đơn lẻ.
- Phân loại khối đơn vị (vd: Khối A - Chi nhánh VP Liên hiệp, Khối B - Co.opMart tỉnh, Khối C - Công ty con/liên kết).
- Thống kê tỷ lệ hoàn thành theo phân hệ, theo khối và xác định danh sách đơn vị đạt 100%, đang thực hiện (>0%), chưa thực hiện (0%).
- Xuất báo cáo HTML 3 phần độc lập chuẩn CFS và tệp Excel (.xlsx) 3 sheet trực quan.

## 2. Trigger Conditions (Điều kiện kích hoạt)
Kích hoạt skill này khi người dùng yêu cầu:
- Kiểm tra tiến độ upload dữ liệu tài chính của các đơn vị.
- Đọc file `Status_Company.xlsx` hoặc tổng hợp tình trạng nộp file của các đơn vị.
- Lập báo cáo tiến độ nộp dữ liệu cho dự án SGC (Saigon Co.op), BCons, OAG, VIMC.
- Đôn đốc các đơn vị nộp file trước hạn chót (Deadline).

## 3. Input Requirements (Yêu cầu đầu vào)
- **Đầu vào bắt buộc**:
  - File Excel trạng thái upload: `Project/[Project]/Input/Status_Company.xlsx` hoặc `Project/[Project]/Status_Company.xlsx`.
- **Đầu vào tùy chọn**:
  - Mã dự án (`--project`, mặc định: `SGC`).
  - Thời hạn hoàn thành (`--deadline`, vd: `09/10/2026`).
  - Ngày lập báo cáo (`--report-date`, mặc định: ngày hệ thống hiện tại).

## 4. Workflow (Quy trình thực hiện)

### Bước 1: Nhắc nhở và Kiểm tra Dữ liệu Đầu vào
1. Luôn chủ động nhắc nhở người dùng kiểm tra file `Status_Company.xlsx` trong thư mục `Project/[Project]/Input/`.
2. Kiểm tra sự tồn tại thực tế của file Excel trước khi chạy. Nếu thiếu, thông báo bỏ qua (SKIP).

### Bước 2: Chạy Script Phân tích & Sinh Báo cáo
Chạy script Python phân tích tiến độ:
```powershell
python "Project/SGC/scripts/analyze_upload_progress.py" --project SGC --deadline "09/10/2026"
```

### Bước 3: Kiểm tra Kết quả Đầu ra
Xác minh tệp HTML được lưu vào thư mục `Output` của dự án:
- `Project/[Project]/Output/Bao_cao_tien_do_upload_du_lieu_YYYY-MM-DD.html`
*(Mặc định không xuất file Excel `.xlsx` ra đĩa trừ khi có cờ `--export-excel`)*.

## 5. Output Requirements (Chuẩn thiết kế HTML CFS)
- **Phần 1: Tin nhắn gửi Tập đoàn (Zalo/Teams/Viber)**:
  - Ngắn gọn, có thưa gửi, highlight các đơn vị đã hoàn thành 100%, đơn vị đang thực hiện và số lượng đơn vị chưa làm.
  - Tích hợp nút **📋 Sao chép tin nhắn** sử dụng thuộc tính `data-raw-msg` (mã hóa `&#10;`) và hàm JS chuẩn hóa xuống dòng chống nhảy dòng trống liên tiếp.
- **Phần 2: Báo cáo chi tiết theo Phân hệ và Khối**:
  - Khối KPI Cards tóm tắt tổng quan chỉ số (Tổng đơn vị, Tổng chỉ tiêu, Đã upload %, Còn lại, Đạt 100%, Thời hạn).
  - Bảng tiến độ theo 5 phân hệ dữ liệu (kèm thanh progress bar và danh sách đơn vị đã nộp).
  - Bảng tiến độ theo từng Khối đơn vị.
  - Box khuyến nghị hành động đôn đốc cụ thể.
- **Phần 3: Danh sách Chi tiết 130 Đơn vị**:
  - Bảng ma trận 130 đơn vị đầy đủ các cột STT, Mã đơn vị, Tên đơn vị, Khối, TB, AP, AR, SAL, PUR, Đã nộp/5, Tỷ lệ %, Trạng thái.
  - Badge trực quan cho giá trị 1 (✔ Đã Upload - xanh) và 0 (✖ Chưa Upload - đỏ/hồng).
  - Bộ lọc tương tác (Lọc trạng thái, Lọc khối) và ô tìm kiếm nhanh.
  - **Bộ lọc Trạng thái & Nút bấm nhanh (Quick Filter Pills - Bắt buộc)**:
    - Menu chọn trạng thái `#filterStatus` bắt buộc phải có tùy chọn lọc gộp: `⏳⚠️ Chưa hoàn thành (Đang làm & Chưa làm)` (value: `NOT_COMPLETED`), tự động khớp với các đơn vị có trạng thái `IN_PROGRESS` (>0%) hoặc `NOT_STARTED` (0%).
    - Bố trí thanh nút bấm nhanh 1 chạm (Quick Filter Pills) nổi bật ngay trên bảng: `Tất cả`, `⏳⚠️ Chưa hoàn thành ([count])`, `⏳ Đang làm ([count])`, `⚠️ Chưa làm ([count])`, `✅ Đạt 100% ([count])`. Khi bấm nút, tự động đồng bộ giá trị dropdown và lọc ngay lập tức.
  - Nút **Xuất Excel (Phần 3)**: Tải xuống file Excel (.xls) có định dạng màu sắc trực quan (Xanh cho 100%, Vàng cho >0%, Đỏ cho 0%). Chỉ xuất các dòng dữ liệu đang hiển thị theo bộ lọc hiện tại.
- **Quy chuẩn Định dạng Bắt buộc**:
  - Gán thuộc tính `mso-number-format:'\@';` cho toàn bộ các ô tỷ số (như `0/5`, `1/5`, `5/5`), mã đơn vị, STT trong báo cáo HTML và xuất Excel để chống Microsoft Excel tự động chuyển thành ngày tháng.
  - Font chữ đồng nhất `Arial, sans-serif`.
  - Icon đơn vị ⭐ gắn liền với tên bằng `&nbsp;` và `white-space: nowrap`.
  - Số liệu phân cách phần nghìn bằng dấu phẩy `,` và thập phân bằng dấu chấm `.`.
