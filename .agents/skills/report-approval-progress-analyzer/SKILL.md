---
name: report-approval-progress-analyzer
description: Phân tích và tổng hợp tiến độ hoàn thành phê duyệt các báo cáo tài chính và thuyết minh của các đơn vị từ tệp Result.xlsx. Tự động loại bỏ các báo cáo BS-MGTRP, PL-MGTRP, NOTE 01 và lọc các đơn vị đơn lẻ. Xuất báo cáo HTML 3 phần theo chuẩn thiết kế CFS. Sử dụng khi người dùng yêu cầu kiểm tra tiến độ phê duyệt báo cáo, tiến độ hoàn thành thuyết minh BCTC hoặc theo dõi các đơn vị chưa phê duyệt.
---

# Hướng dẫn sử dụng Skill Phân tích Tiến độ Phê duyệt Báo cáo Tài chính (report-approval-progress-analyzer)

Skill này hỗ trợ theo dõi, đánh giá và tổng hợp tiến độ hoàn thành phê duyệt các báo cáo tài chính (BS, PL, CF) và các bảng thuyết minh tài chính từ file Excel đầu vào `Result.xlsx`. Tự động nhận diện các báo cáo chưa phê duyệt, xếp hạng các đơn vị chậm tiến độ nhất và xuất báo cáo HTML gộp 3 phần chuyên nghiệp.

## 1. Goal
Mục tiêu nghiệp vụ của skill này là:
- Đọc dữ liệu từ file Excel `Result.xlsx` trong thư mục `Project/[Project]/Input/`.
- Loại bỏ 3 báo cáo/thuyết minh không đánh giá: `BS-MGTRP`, `PL-MGTRP`, `NOTE 01`.
- Lọc danh sách đơn vị: Chỉ giữ lại các đơn vị đơn lẻ (loại bỏ các bộ sổ hợp nhất `.CS` và các dòng bút toán điều chỉnh `ADJ@`).
- Phân loại 34 báo cáo/thuyết minh còn lại thành 3 nhóm chỉ tiêu:
  1. **Nhóm Báo cáo tài chính chính** (`BS-TT99`, `PL-TT99`, `CF-TT99`, `BS_OPEN`) - 4 chỉ tiêu.
  2. **Nhóm Thuyết minh Bảng cân đối kế toán** (`NOTE BS-*`) - 19 chỉ tiêu.
  3. **Nhóm Thuyết minh Báo cáo KQKD** (`NOTE PL-*`) - 11 chỉ tiêu.
- Thống kê tỷ lệ hoàn thành và xác định Top 5 đơn vị chậm tiến độ nhất (số lượng báo cáo chưa duyệt nhiều nhất).
- Lập tệp báo cáo HTML duy nhất chứa 3 phần độc lập chuẩn CFS UI/UX.

## 2. Trigger Conditions
Skill này sẽ được tự động kích hoạt khi người dùng yêu cầu:
- Kiểm tra tiến độ phê duyệt báo cáo tài chính hoặc tiến độ hoàn thành thuyết minh BCTC.
- Phân tích file `Result.xlsx` hoặc tổng hợp tình hình phê duyệt báo cáo của các đơn vị.
- Đôn đốc tiến độ nộp/phê duyệt báo cáo BCTC Tập đoàn.

## 3. Input Requirements
- **Đầu vào bắt buộc**:
  - File Excel kết quả kiểm tra phê duyệt: `Project/[Project]/Input/Result.xlsx`.
- **Đầu vào tùy chọn**:
  - Mã dự án (`--project`, ví dụ: `OAG`, `BCons`, `VIMC`). Mặc định tự động nhận diện dựa trên thư mục dự án hiện tại.

## 4. Workflow

### Bước 1: Kiểm tra File Đầu vào
1. Kiểm tra sự tồn tại thực tế của tệp `Project/[Project]/Input/Result.xlsx`.
2. Nếu thiếu tệp đầu vào, in thông báo bỏ qua (SKIP) dự án và phản hồi cho người dùng theo quy tắc Workspace Rules.

### Bước 2: Chạy Script Phân tích & Sinh Báo cáo
Chạy script Python phân tích tiến độ phê duyệt:
```powershell
python ".agents/skills/report-approval-progress-analyzer/scripts/analyze_approval_progress.py" --project OAG
```

### Bước 3: Kiểm tra Kết quả Đầu ra
Xác minh tệp HTML báo cáo được lưu đúng vị trí quy định:
- `Project/[Project]/Output/Bao_cao_tien_do_phe_duyet_YYYY-MM-DD.html`

## 5. Output Requirements (Chuẩn thiết kế HTML CFS Rút Gọn)
File HTML đầu ra gồm 3 phần độc lập, ngang cấp:
- **Phần 1: Tin nhắn gửi Tập đoàn (Rich Text HTML)**:
  - Ngắn gọn, có thưa gửi, highlight Top 5 đơn vị chậm tiến độ phê duyệt nhất (nhiều báo cáo chưa duyệt nhất). Tích hợp nút **📋 Sao chép tin nhắn** sử dụng `data-raw-msg` (mã hóa `&#10;`) và tự động chuẩn hóa ngắt dòng chống nhảy dòng trống liên tiếp khi dán vào Zalo/Viber.
  - Link tài liệu hướng dẫn và thời hạn phê duyệt: BCons là `30/8/2026`, OAG là `14/8/2026`, VIMC là `16/10/2026 (Đã quá hạn)` (Link hướng dẫn VIMC: `https://docs.google.com/spreadsheets/d/1xkxm3_mbTiPYUaEuwAE0uX_FBRniNTynkNfEvogCskc/edit?usp=drive_link`). Hỗ trợ tham số `--deadline` và `--guideline`.
- **Phần 2: Thống kê Tiến độ Phê duyệt Các Đơn vị Đơn lẻ**:
  - Khối Mini KPI Bar tóm tắt: Tổng số đơn vị đơn lẻ, Đã duyệt 100%, Hoàn thành một phần, Chưa thực hiện (0%), Tỷ lệ hoàn thành chung.
  - Bảng HTML trực quan với màu sắc trực quan (Xanh lá `#DCFCE7` cho 100%, Vàng cam `#FEF3C7` cho hoàn thành 1 phần, Đỏ nhạt `#FEE2E2` cho 0%). Highlight ⭐ cho Top 5 đơn vị chậm nhất.
  - **Bộ lọc Trạng thái & Nút bấm nhanh (Quick Filter Pills - Bắt buộc)**:
    - Menu chọn trạng thái `#filterStatus` bắt buộc phải có tùy chọn lọc gộp: `⏳⚠️ Chưa hoàn thành (Đang duyệt & Chưa duyệt)` (value: `NOT_COMPLETED`), khớp với các đơn vị có trạng thái `PARTIAL` hoặc `ZERO`.
    - Bố trí thanh nút bấm nhanh 1 chạm (Quick Filter Pills) nổi bật ngay trên bảng: `Tất cả`, `⏳⚠️ Chưa hoàn thành ([count])`, `⏳ Đang làm ([count])`, `⚠️ Chưa làm ([count])`, `✅ Đạt 100% ([count])`. Khi bấm nút, tự động đồng bộ giá trị dropdown và lọc ngay lập tức.
  - Tích hợp 3 nút thao tác:
    - **📊 Xuất Excel Đơn Vị Đơn Lẻ**: Tải xuống tệp Excel (`.xls`) định dạng màu sắc trực quan (mã hóa UTF-8 BOM `\uFEFF`, chống lỗi tự chuyển ngày tháng bằng `mso-number-format:'\@';`). Chỉ xuất các dòng dữ liệu đang hiển thị theo bộ lọc hiện tại.
    - **📋 Sao chép ảnh vào Clipboard (Ctrl+V)**: Dán trực tiếp ảnh màu vào Zalo/Viber/Teams/Email.
    - **📥 Tải ảnh PNG**: Tải ảnh bảng thống kê đơn vị đơn lẻ về máy.
  - Ảnh bảng thống kê trực quan nhúng trực tiếp Base64.
- **Phần 3: Thống kê Tiến độ Phê duyệt Các Bộ Sổ Hợp Nhất (.CS)**:
  - Bảng thống kê riêng cho các bộ sổ hợp nhất cấp Tập đoàn & Tổng công ty con (`.CS`).
  - Khối Mini KPI Bar tóm tắt riêng cho khối `.CS`.
  - Tích hợp đầy đủ các nút:
    - **📊 Xuất Excel Bộ Sổ Hợp Nhất .CS**: Kết xuất ra file Excel độc lập.
    - **📋 Sao chép ảnh vào Clipboard (Ctrl+V)**: Sao chép ảnh bảng `.CS`.
    - **📥 Tải ảnh PNG**: Tải ảnh bảng `.CS` về máy.
  - Ảnh bảng thống kê `.CS` trực quan nhúng trực tiếp Base64.

- **Kế thừa trạng thái phê duyệt từ bộ sổ .CS**: Nếu một báo cáo/thuyết minh đã được phê duyệt ở cấp bộ sổ hợp nhất `.CS` (ví dụ: `Hanoia.CS` đã duyệt 33/34 báo cáo, `TS.CS` đã duyệt 24/34 báo cáo), các đơn vị trực thuộc cấp dưới (như `Hanoia_HO`, `TSHN`, `TSHCM`) tự động kế thừa trạng thái đã duyệt cho các báo cáo đó và không cần phải phê duyệt lại.
- **Chỉ lọc giữ các đơn vị đơn lẻ**: Loại bỏ tất cả mã đơn vị có đuôi `.CS` và tiền tố `ADJ@` khỏi danh sách hiển thị đánh giá độc lập, nhưng dùng dữ liệu của `.CS` để kế thừa cho các đơn vị con.
- **Không tự ý thay đổi tên/mã chỉ tiêu**.
- **Chống lỗi ngắt dòng UI**: Dùng `white-space: nowrap` và `&nbsp;` cho icon/badge tên đơn vị (ví dụ `⭐&nbsp;Opal_HO`).
- **Đồng nhất Font chữ**: Toàn bộ báo cáo dùng `Arial, sans-serif`.
- **Định dạng ô và xuất Excel (Bắt buộc)**:
  - Tất cả các cột chứa ô tỷ số (như `2/41`, `39/41`, `0/41`), mã đơn vị và mã số khi xuất tệp Excel qua trình duyệt phải có thuộc tính `mso-number-format:'\@';` để ngăn Excel tự động chuyển thành ngày tháng (như `Feb-41`, `Mar-41`).
  - Số liệu tài chính phải sử dụng chuẩn phân cách phần nghìn bằng dấu phẩy `,` và phân cách phần thập phân bằng dấu chấm `.`.
- **Lưu trữ chuẩn (Chỉ xuất tệp HTML duy nhất)**: Mặc định script chỉ xuất tệp HTML báo cáo duy nhất và tệp ảnh PNG phục vụ chia sẻ nhanh. Không tự động kết xuất tệp Excel `.xlsx` ra đĩa trừ khi có cờ `--export-excel`. Luôn dọn dẹp các tệp ngày cũ để giữ thư mục Output sạch sẽ.

