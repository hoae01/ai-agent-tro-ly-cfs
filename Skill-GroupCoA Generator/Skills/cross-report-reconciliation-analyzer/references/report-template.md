# Report Template: cross-report-reconciliation-analyzer Markdown Output

Tài liệu này quy định cấu trúc và khuôn mẫu định dạng cho báo cáo quản trị bằng Markdown (`cross-check-report.md`). Báo cáo phải được lập bằng tiếng Việt và điền đầy đủ các thông tin động tương ứng.

---

```markdown
# BÁO CÁO PHÂN TÍCH KIỂM TRA CHÉO BÁO CÁO TÀI CHÍNH

## 1. Thông tin chung

- **File nguồn**: [Tên file nguồn Excel]
- **Sheet được phân tích**: [Tên sheet, e.g., Sheet1]
- **Kỳ báo cáo**: [Giá trị kỳ báo cáo hoặc N/A]
- **Thời điểm phân tích**: [Thời gian phân tích, e.g., YYYY-MM-DD HH:MM:SS]
- **Ngưỡng sai số (Tolerance)**: [Giá trị ngưỡng, e.g., 0]
- **Ngưỡng trọng yếu**: [Giá trị hoặc "Không áp dụng (Báo cáo toàn bộ chênh lệch)"]

## 2. Tóm tắt điều hành

- **Tổng số phép kiểm tra**: [Số lượng]
- **Số phép kiểm tra có chênh lệch**: [Số lượng]
- **Tổng số dòng chênh lệch gốc**: [Số lượng dòng trong file Excel gốc có chênh lệch]
- **Tổng số cụm vấn đề sau khi loại trùng**: [Số lượng cụm lỗi thực tế sau khi gom cụm]
- **Số vấn đề P1 (Ưu tiên cao nhất)**: [Số lượng]
- **Số vấn đề P2 (Ưu tiên cao)**: [Số lượng]
- **Số vấn đề P3 (Theo dõi và xử lý)**: [Số lượng]
- **Các đơn vị cần ưu tiên xử lý**: [Danh sách đơn vị nguồn phát sinh nhiều lỗi nhất, e.g., VNB, PHP, VLC]

## 3. Tổng hợp theo phép kiểm tra

Dưới đây là bảng tổng hợp tình trạng chênh lệch theo từng phép kiểm tra được phát hiện trong file:

| STT | Phép kiểm tra | Số dòng chênh lệch | Số cụm vấn đề | Chênh lệch lớn nhất | Đơn vị nguồn dự kiến | Mức ưu tiên |
|---:|---|---:|---:|---:|---|---|
| [1] | [Tên phép kiểm tra] | [Số dòng] | [Số cụm] | [Giá trị chênh lệch tối đa] | [Tên đơn vị] | [P1/P2/P3] |

## 4. Các vấn đề ưu tiên

Danh sách các vấn đề chênh lệch xếp hạng theo thứ tự ưu tiên xử lý:

| Ưu tiên | Phép kiểm tra | Đơn vị nguồn dự kiến | Giá trị A | Giá trị B | Chênh lệch | Cấp tổng hợp bị ảnh hưởng | Độ tin cậy |
|---|---|---|---:|---:|---:|---|---|
| [P1] | [Tên phép kiểm tra] | [Đơn vị] | [Số liệu] | [Số liệu] | [Số chênh lệch] | [Danh sách đơn vị tổng hợp bị lệch lan truyền] | [HIGH/MEDIUM/LOW] |

## 5. Phân tích chi tiết từng cụm vấn đề

### [Mã Cụm Vấn Đề (ví dụ: ISSUE-001)]
- **Phép kiểm tra**: [Tên phép kiểm tra]
- **Đơn vị nguồn có khả năng**: [Đơn vị]
- **Các đơn vị tổng hợp bị ảnh hưởng**: [Danh sách đơn vị tổng hợp]
- **Giá trị chênh lệch**: [Giá trị chênh lệch của đơn vị nguồn]
- **Phân tích**: [Phân tích về chiều hướng chênh lệch, giá trị tuyệt đối, và sự lan truyền số liệu lên cấp trên]
- **Bằng chứng**: [Mô tả chi tiết bằng chứng số liệu từ các dòng trong Excel, e.g., Đơn vị nguồn lệch X, cấp tổng hợp lệch X]
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - [Giả thuyết nguyên nhân 1]
  - [Giả thuyết nguyên nhân 2]
- **Hành động đề xuất**:
  - [Hành động 1]
  - [Hành động 2]
- **Mức độ tin cậy**: [HIGH/MEDIUM/LOW]

---

## 6. Danh sách hành động theo đơn vị

Bảng tổng hợp công việc chi tiết cần gửi cho từng đơn vị thành viên để rà soát:

| Đơn vị | Số vấn đề | Khoản mục cần kiểm tra | Giá trị chênh lệch | Ưu tiên | Hành động đề xuất |
|---|---:|---|---:|---|---|
| [Đơn vị] | [Số lượng] | [Tên các khoản mục] | [Giá trị chênh lệch] | [P1/P2/P3] | [Mô tả hành động cần đơn vị thực hiện] |

## 7. Cảnh báo chất lượng dữ liệu

[Liệt kê các cảnh báo kỹ thuật như: lệch công thức tự tính chênh lệch so với file gốc, các dòng chênh lệch không thể phân loại, hoặc các phép kiểm tra không có dữ liệu]

## 8. Giới hạn phân tích

> [!NOTE]
> Báo cáo này được lập hoàn toàn dựa trên thuật toán phân tích số liệu tĩnh từ file Excel kiểm tra chéo và các heuristics về cấu trúc đơn vị trong tập đoàn.
> - Các kết luận về "Đơn vị nguồn phát sinh" mang tính đề xuất hỗ trợ điều phối rà soát, không thay thế cho việc đối chiếu chứng từ trực tiếp.
> - Xếp hạng ưu tiên (P1, P2, P3) nhằm mục đích định hướng tập trung nguồn lực xử lý, không phản ánh tính trọng yếu kiểm toán hoặc trọng yếu lập Báo cáo tài chính.
> - Giả thuyết nguyên nhân là các tình huống kỹ thuật kế toán phổ biến cần kiểm tra, không phải là kết luận chắc chắn.
```
