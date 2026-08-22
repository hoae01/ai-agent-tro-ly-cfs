# Skill: Phân tích Kiểm tra chéo Báo cáo Tài chính (cross-report-reconciliation-analyzer)

Skill này giúp tự động hóa việc rà soát chênh lệch báo cáo tài chính chéo, phân tích lan truyền lỗi, gom cụm lỗi cấu thành, và đề xuất định hướng rà soát chi tiết cho các chuyên gia CFS.

## 1. Thành phần của Skill

Thư mục skill bao gồm các thành phần:
- `SKILL.md`: File cấu hình định nghĩa hành vi và trigger cho Agent.
- `scripts/analyze_cross_checks.py`: Script Python cốt lõi thực hiện logic quét dữ liệu và phân tích chênh lệch.
- `scripts/requirements.txt`: Khai báo các thư viện Python cần thiết (`pandas`, `openpyxl`).
- `references/`: Tài liệu nghiệp vụ kế toán (`accounting-check-rules.md`), đặc tả dữ liệu đầu ra (`data-contract.md`), và mẫu báo cáo Markdown (`report-template.md`).
- `examples/`: Chứa file Markdown mẫu (`sample-output.md`) và dữ liệu JSON mẫu (`sample-output.json`).

---

## 2. Cách chạy Script phân tích chênh lệch

### Yêu cầu hệ thống
Đảm bảo đã cài đặt các thư viện phụ thuộc bằng cách chạy lệnh:
```powershell
pip install -r .agents/skills/cross-report-reconciliation-analyzer/scripts/requirements.txt
```

### Cú pháp chạy lệnh cơ bản
Chỉ đường dẫn đến file Excel đầu vào và chạy lệnh:
```powershell
python ".agents/skills/cross-report-reconciliation-analyzer/scripts/analyze_cross_checks.py" --input "Input Template/Kiểm tra chéo.xlsx"
```

### Các tham số cấu hình nâng cao
Script hỗ trợ các tham số:
- `--input` (Bắt buộc): Đường dẫn đến file Excel kiểm tra chéo cần đối chiếu.
- `--output-dir` (Tùy chọn): Thư mục lưu kết quả. Mặc định là `output/cross-check-report`.
- `--tolerance` (Tùy chọn): Ngưỡng sai số kỹ thuật để bỏ qua chênh lệch (mặc định là 0). Ví dụ: `--tolerance 100` để bỏ qua các chênh lệch dưới 100 đồng.
- `--materiality` (Tùy chọn): Ngưỡng trọng yếu kế toán (nếu có). Chỉ các chênh lệch vượt quá ngưỡng này mới được báo cáo chi tiết.
- `--entity-map` (Tùy chọn): Đường dẫn file mapping cây cấu trúc đơn vị (`.json` hoặc `.xlsx`).
- `--period` (Tùy chọn): Kỳ báo cáo (ví dụ: `Q2/2026`).
- `--top` (Tùy chọn): Số lượng vấn đề ưu tiên hiển thị chi tiết (mặc định là 20).

---

## 3. Cấu trúc kết quả đầu ra

Sau khi chạy xong, kết quả phân tích sẽ được xuất ra thư mục `--output-dir` gồm 3 tệp tin:
1. **`cross-check-report.md`**: Báo cáo Markdown tổng hợp chi tiết bằng tiếng Việt, phân loại ưu tiên P1, P2, P3, gom cụm lan truyền lỗi và lập danh sách hành động chi tiết theo từng đơn vị thành viên.
2. **`cross-check-analysis.xlsx`**: File Excel báo cáo phân tích trực quan có định dạng bảng chuyên nghiệp (gồm Dashboard tóm tắt KPI, Control Summary, các Issue Clusters và danh sách Unit Actions chi tiết).
3. **`cross-check-analysis.json`**: File JSON chứa toàn bộ dữ liệu có cấu trúc phục vụ việc tích hợp với các công cụ/skills khác (ví dụ: skill gửi email thông báo tự động cho từng đơn vị).
