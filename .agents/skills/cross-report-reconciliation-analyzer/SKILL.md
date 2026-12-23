---
name: cross-report-reconciliation-analyzer
description: Phân tích file Excel kiểm tra chéo báo cáo tài chính, phát hiện chênh lệch giữa BS, PL, CF và thuyết minh, gom các chênh lệch bị lặp qua nhiều cấp đơn vị, xác định đơn vị nguồn có khả năng gây chênh lệch, xếp hạng mức độ ưu tiên và lập báo cáo kiểm tra chéo. Sử dụng khi người dùng yêu cầu phân tích file kiểm tra chéo, cross-check báo cáo tài chính, chênh lệch giữa các báo cáo hoặc lập danh sách lỗi theo đơn vị.
---

# Hướng dẫn sử dụng Skill Phân tích Kiểm tra chéo Báo cáo Tài chính (cross-report-reconciliation-analyzer)

Skill này hỗ trợ phân tích chênh lệch số liệu kiểm tra chéo giữa các báo cáo tài chính (BS, PL, CF) và các thuyết minh tài chính, tự động phát hiện lỗi lan truyền, xác định đơn vị nguồn phát sinh lỗi và lập báo cáo có cấu trúc.

## 1. Goal
Mục tiêu nghiệp vụ của skill này là:
- Đọc và phân tích động file Excel đối chiếu số liệu kiểm tra chéo báo cáo tài chính.
- Tự động phát hiện và gom cụm các chênh lệch để tránh đếm trùng một lỗi khi xuất hiện ở nhiều cấp hợp nhất (đơn vị gốc -> đơn vị tổng hợp -> công ty mẹ -> báo cáo hợp nhất).
- Nhận diện các chênh lệch cấu thành (chênh lệch cấp tổng hợp bằng tổng chênh lệch các đơn vị cấp dưới).
- Xếp hạng ưu tiên xử lý của các lỗi dựa trên tính chất và mức độ ảnh hưởng của chúng đến Báo cáo tài chính hợp nhất.
- Hỗ trợ chuyên gia CFS nhanh chóng định vị đơn vị cần xử lý và lập báo cáo rõ ràng.

## 2. Trigger Conditions
Skill này sẽ được tự động kích hoạt khi người dùng yêu cầu:
- Phân tích file kiểm tra chéo báo cáo tài chính.
- Kiểm tra chênh lệch giữa các báo cáo (ví dụ: BS vs. Note, CF vs. BS, CF vs. PL).
- Xác định đơn vị đang lệch số liệu hoặc lập báo cáo lỗi kiểm tra chéo.
- Phân tích nguồn gây chênh lệch trên báo cáo hợp nhất và loại bỏ các lỗi bị đếm trùng.
- Lập danh sách hành động theo đơn vị từ dữ liệu kiểm tra chéo.
- Xuất kết quả kiểm tra chéo thành JSON để chuyển cho các skill khác (ví dụ: skill lập email hướng dẫn).

## 3. Input Requirements
- **Đầu vào bắt buộc**:
  - Một đường dẫn đến file Excel kiểm tra chéo (`.xlsx`).
- **Đầu vào tùy chọn**:
  - `Tolerance` (Ngưỡng sai số kỹ thuật): Mặc định là 0.
  - `Materiality` (Ngưỡng trọng yếu kế toán): Nếu không có, không tự gán và hiển thị tất cả chênh lệch.
  - `Entity Map` (Bản đồ cấu trúc đơn vị / cây tập đoàn).
  - Kỳ báo cáo (`Period`).
  - Số lượng vấn đề ưu tiên cần trình bày (`Top` - mặc định 20).

## 4. Workflow

### Bước 1: Khởi động và Đọc dữ liệu
1. Quét và phân tích động cấu trúc của file Excel (không giả định cố định số dòng/cột hay tên sheet).
2. Phát hiện các phép kiểm tra có trong sheet bằng cách duyệt qua các hàng và nhận diện:
   - Tên nhóm kiểm tra (Category Header).
   - Tên phép kiểm tra (Control Test Title).
   - Dòng tiêu đề bảng (Table Header) để xác định cột đơn vị, cột Value A, Value B và cột Chênh lệch.
   - Các dòng dữ liệu tương ứng.

### Bước 2: Chạy Script phân tích
Chạy script phân tích chênh lệch thông qua dòng lệnh Python:
```powershell
python ".agents/skills/cross-report-reconciliation-analyzer/scripts/analyze_cross_checks.py" --input "<Đường dẫn file Excel>"
```
Bổ sung các tham số tùy chọn `--tolerance`, `--output-dir`, `--materiality`, `--top` khi cần thiết.

### Bước 3: Phân tích & Gom cụm chênh lệch
1. Tính toán lại chênh lệch và đối chiếu với chênh lệch trong file Excel nguồn. Ghi nhận cảnh báo `DIFFERENCE_RECALCULATION_MISMATCH` nếu phát hiện sai lệch công thức.
2. Gom các dòng chênh lệch vào các cụm vấn đề (`Issue Clusters`):
   - **Lan truyền trực tiếp**: Nhóm các dòng có cùng Base Name (sau khi loại bỏ hậu tố `.CS`, `.HO`, `.HO.CS` và tiền tố `ADJ@`) và có cùng trị số chênh lệch.
   - **Chênh lệch cấu thành**: Kiểm tra xem chênh lệch ở đơn vị tổng hợp có bằng tổng chênh lệch của các đơn vị cấp dưới hay không để gom thành cụm cấu thành.
3. Xác định đơn vị nguồn có khả năng (`Source Unit Candidate`) gây lỗi kèm mức độ tin cậy (`HIGH`, `MEDIUM`, `LOW`).

### Bước 4: Kiểm soát chất lượng & Xuất báo cáo
Xác minh rằng tất cả chênh lệch gốc đều được đưa vào một cụm vấn đề (hoặc đánh dấu `UNCLASSIFIED_DISCREPANCY`) và xuất báo cáo đầy đủ:
- **Markdown**: `output/cross-check-report/cross-check-report.md`
- **Excel**: `output/cross-check-report/cross-check-analysis.xlsx`
- **JSON**: `output/cross-check-report/cross-check-analysis.json`

## 5. Output Requirements
- **File HTML gộp duy nhất**: `output/cross-check-report/Bao_cao_cross_check_YYYY-MM-DD.html` (và tại `Project/[Project]/Output/`) gồm 3 phần độc lập, ngang cấp:
  - **Phần 1: Tin nhắn gửi Tập đoàn (Rich Text HTML)**: Có thưa gửi, hộp cảnh báo màu cam nổi bật chỉ ra 5 đơn vị có số lượng khoản chênh lệch (ItemCount) nhiều nhất xếp trước (nếu số lượng bằng nhau thì xếp theo tổng trị tuyệt đối chênh lệch). Thời hạn xử lý mặc định là `30/10/2026 (Đã quá hạn)` (đối với SGC, VIMC và các dự án chưa có quy định riêng); BCons là `22/8/2026 (Đã quá hạn)`; OAG là `17/7/2026 (Đã quá hạn)`. Tích hợp link tài liệu hướng dẫn cụ thể theo từng dự án (SGC: `https://docs.google.com/spreadsheets/d/1V87wJxT0uqkQixCUp9KNcvdq3zR4yisNENnPwysDa0s/edit?usp=drive_link`, mặc định: `https://docs.google.com/spreadsheets/d/1GWuKwjLA61xXwfQgfpjHWRJSjO4uJwdH/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true`). Tích hợp nút **📋 Sao chép tin nhắn** giúp người dùng sao chép nhanh toàn bộ nội dung tin nhắn vào bộ nhớ tạm (clipboard), lưu text chuẩn vào thuộc tính `data-raw-msg` (mã hóa `&#10;`) và tự động chuẩn hóa loại bỏ lỗi nhảy dòng dư thừa khi dán sang Zalo/Viber. Không liệt kê danh sách chi tiết các đơn vị ở phần này.
  - **Phần 2: Báo cáo chi tiết các đơn vị (Email HTML)**: Bảng tóm tắt chỉ số chung và các bảng biểu chi tiết từng nhóm kiểm tra (Đơn vị, Chỉ tiêu kiểm tra chéo, Giá trị A, Giá trị B, Chênh lệch) sắp xếp top-down theo trị tuyệt đối chênh lệch giảm dần. Dưới mỗi bảng đối chiếu chỉ hiển thị một box khuyến nghị chung cho cả bảng. Tích hợp badge **HD** liên kết tài liệu hướng dẫn tương ứng. Báo cáo kiểm tra chéo được phân chia chính xác thành 6 nhóm (Sale vs AR nội bộ, Purchase vs AP nội bộ, BS, PL, CF, CF Check, Biến động vốn chủ sở hữu, Phải thu phải trả). Tích hợp nút **Xuất Excel Chi Tiết (Phần 2)** để tải xuống toàn bộ dữ liệu chi tiết dạng CSV mã hóa UTF-8 BOM `\uFEFF` chống lỗi tự đổi ngày tháng.
  - **Phần 3: Thống kê đơn vị lệch tại nhiều phép kiểm tra nhất**: Bảng danh sách thống kê **tất cả** đơn vị có chênh lệch sắp xếp ưu tiên theo số lượng khoản chênh lệch giảm dần (hiển thị rõ số chỉ tiêu và số nhóm lệch, mẫu số động dựa trên tổng số nhóm thực tế xuất hiện). Highlight top 5 đơn vị trọng điểm trùng khớp với Phần 1. Tích hợp nút **Xuất Excel** (tải xuống tệp CSV mã hóa UTF-8 có BOM `\uFEFF`) để lưu và thao tác ngoại tuyến. Dưới bảng có box lưu ý hướng dẫn xử lý.
- **Quy định tệp đính kèm**: Mặc định script chỉ xuất tệp HTML báo cáo duy nhất. Không tự động xuất tệp `cross-check-analysis.xlsx` ra đĩa trừ khi có tham số `--export-excel`. Định kỳ dọn bớt các tệp báo cáo cũ tại các thư mục Output của dự án.

## 6. Constraints
- **Bắt buộc phải có file Excel đầu vào**: Chỉ thực hiện phân tích và sinh báo cáo HTML/Excel khi có file Excel đầu vào `Project/[Project]/Input/cross-check.xlsx`. Không sử dụng số liệu JSON cũ để sinh báo cáo khi thiếu file đầu vào của ngày hiện tại.
- **Không sửa đổi hoặc ghi đè file Excel nguồn**.
- **Không sử dụng các thuật ngữ mơ hồ** như "nhóm chênh lệch", "nhóm lỗi", "cụm vấn đề" trong báo cáo và tin nhắn. Thay thế bằng thuật ngữ kế toán chuyên nghiệp và dễ hiểu như "danh sách chỉ tiêu chênh lệch", "đơn vị bị lệch", "chi tiết chênh lệch".
- **Không liệt kê danh sách đơn vị bị lệch ở Phần 1 (tin nhắn)** để giữ tin nhắn cực kỳ ngắn gọn; chỉ cung cấp các đơn vị trọng điểm cần xử lý trước ở đầu tin nhắn và các khuyến nghị chung.
- **Sắp xếp chênh lệch giảm dần**: Trình bày chênh lệch của các đơn vị sắp xếp top-down theo trị tuyệt đối chênh lệch giảm dần trong các bảng biểu chi tiết.
- **Khuyến nghị chung theo nhóm check**: Mỗi phép kiểm tra chỉ cần một đề xuất tương ứng hiển thị ở box khuyến nghị chung, không liệt kê hành động lặp đi lặp lại cho từng đơn vị riêng lẻ.
- **Không tự ý gán ngưỡng trọng yếu kế toán** nếu không được cung cấp. Báo cáo toàn bộ chênh lệch.
- **Không khẳng định nguyên nhân chắc chắn** khi chưa có dữ liệu bút toán chi tiết; sử dụng cụm từ "nguyên nhân tiềm năng cần kiểm tra".
- **Không cộng tổng các dòng chênh lệch bị lặp** để tránh phóng đại sai lệch số liệu.
- **Lọc bộ sổ hợp nhất**: Bỏ qua các bộ sổ hợp nhất kết thúc bằng `.CS` (case-insensitive), ngoại trừ các bộ sổ bắt đầu bằng tiền tố `ADJ@` (ví dụ: `ADJ@...CS` - các bút toán điều chỉnh hợp nhất thì vẫn phải giữ lại và phân tích bình thường).
- **Định dạng số tài chính và xuất Excel**: Sử dụng chuẩn phân cách phần nghìn bằng dấu phẩy `,` và phân cách phần thập phân bằng dấu chấm `.`. Tất cả các ô mã đơn vị, mã số và tỷ lệ khi xuất Excel phải dùng `mso-number-format:'\@';` chống lỗi định dạng tự động của Excel.
- Phân biệt rõ giữa dữ liệu quan sát được, phép tính thực hiện, suy luận logic và giả thuyết nguyên nhân.
- Báo cáo viết bằng tiếng Việt với phong cách chuyên nghiệp.

## 7. Usage Examples
- *Ví dụ 1*: "Phân tích file Kiểm tra chéo.xlsx và cho tôi biết những đơn vị nào đang có chênh lệch."
- *Ví dụ 2*: "Lập báo cáo kiểm tra chéo, gom các lỗi bị lặp ở nhiều cấp và xác định đơn vị có khả năng là nguồn phát sinh."
- *Ví dụ 3*: "Phân tích file kiểm tra chéo và xuất JSON để chuyển cho skill lập email hướng dẫn đơn vị."
