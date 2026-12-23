# Data Contract: cross-report-reconciliation-analyzer Output Specifications

Tài liệu này định nghĩa cấu trúc dữ liệu đầu ra cho skill `cross-report-reconciliation-analyzer` bao gồm định dạng JSON, Excel, và Markdown.

## 1. Directory Structure
Mọi file kết quả phải được xuất ra thư mục:
`output/cross-check-report/`

Các file bao gồm:
- `cross-check-report.md`: Báo cáo quản trị bằng Markdown.
- `cross-check-analysis.xlsx`: Bảng phân tích chi tiết bằng Excel.
- `cross-check-analysis.json`: Dữ liệu có cấu trúc bằng JSON.

---

## 2. JSON Schema (`cross-check-analysis.json`)
JSON đầu ra phải tuân thủ cấu trúc sau để có thể được sử dụng bởi các skill tiếp theo (ví dụ: skill lập email):

```json
{
  "metadata": {
    "source_file": "string (Đường dẫn file đầu vào)",
    "reporting_period": "string hoặc null (Kỳ báo cáo)",
    "analysis_time": "string (Thời điểm phân tích dạng ISO)",
    "tolerance": "number (Ngưỡng sai số kỹ thuật)",
    "materiality_threshold": "number hoặc null (Ngưỡng trọng yếu)"
  },
  "summary": {
    "total_controls": "number (Tổng số phép kiểm tra được phát hiện)",
    "controls_with_discrepancies": "number (Số phép kiểm tra có chênh lệch)",
    "raw_discrepancy_rows": "number (Tổng số dòng chênh lệch gốc)",
    "distinct_issue_clusters": "number (Tổng số cụm vấn đề sau khi loại trùng)",
    "priority_1": "number (Số lượng vấn đề ưu tiên P1)",
    "priority_2": "number (Số lượng vấn đề ưu tiên P2)",
    "priority_3": "number (Số lượng vấn đề ưu tiên P3)"
  },
  "controls": [
    {
      "control_id": "string (Mã kiểm tra, e.g. control_1)",
      "control_name": "string (Tên phép kiểm tra)",
      "category": "string (Tên nhóm kiểm tra hoặc loại)",
      "has_discrepancies": "boolean",
      "raw_rows_count": "number",
      "discrepant_rows_count": "number",
      "max_difference": "number (Chênh lệch tuyệt đối lớn nhất)"
    }
  ],
  "issue_clusters": [
    {
      "issue_id": "string (Mã cụm lỗi, e.g. cluster_1_1)",
      "control_id": "string (Liên kết với phép kiểm tra)",
      "control_name": "string",
      "value_a_name": "string (Tên cột A đối chiếu)",
      "value_b_name": "string (Tên cột B đối chiếu)",
      "value_a": "number hoặc null (Giá trị của đơn vị nguồn tại cột A)",
      "value_b": "number hoặc null (Giá trị của đơn vị nguồn tại cột B)",
      "difference": "number (Giá trị chênh lệch của đơn vị nguồn)",
      "absolute_difference": "number",
      "relative_difference": "number hoặc null (Tỷ lệ chênh lệch nếu tính được)",
      "source_unit_candidate": "string (Đơn vị nguồn có khả năng nhất)",
      "affected_rollup_units": [
        "string (Danh sách các đơn vị cấp tổng hợp bị ảnh hưởng bởi lỗi lan truyền)"
      ],
      "component_units": [
        {
          "unit": "string",
          "difference": "number",
          "share_percentage": "number"
        }
      ],
      "priority": "string (P1, P2, P3)",
      "confidence": "string (HIGH, MEDIUM, LOW)",
      "cause_hypotheses": [
        "string (Các giả thuyết nguyên nhân kế toán tiềm năng)"
      ],
      "recommended_actions": [
        "string (Các hành động đề xuất)"
      ],
      "evidence": [
        "string (Bằng chứng số liệu để kết luận)"
      ]
    }
  ],
  "unit_actions": [
    {
      "unit": "string (Đơn vị cần thực hiện hành động)",
      "issues_count": "number",
      "actions": [
        {
          "issue_id": "string",
          "control_name": "string",
          "difference": "number",
          "priority": "string",
          "recommended_action": "string"
        }
      ]
    }
  ],
  "data_quality_warnings": [
    {
      "warning_type": "string (e.g. DIFFERENCE_RECALCULATION_MISMATCH, UNCLASSIFIED_DISCREPANCY)",
      "control_name": "string hoặc null",
      "details": "string"
    }
  ]
}
```

---

## 3. Excel Workbook Structure (`cross-check-analysis.xlsx`)
File Excel được tạo ra bằng `openpyxl` và `pandas` để hỗ trợ phân tích trực quan. Định dạng bảng chuyên nghiệp và không chứa dữ liệu thô bị gộp.

Các sheet cần có:
1. **Dashboard**:
   - Chứa bảng tóm tắt chỉ số (KPI Cards): Tổng số kiểm tra, Số kiểm tra lỗi, Tổng số dòng chênh lệch, Số cụm lỗi theo ưu tiên (P1, P2, P3).
   - Top các đơn vị có số lượng lỗi nhiều nhất.
   - Top các khoản chênh lệch lớn nhất.
2. **Control Summary**:
   - Cột: `STT`, `Phép kiểm tra`, `Số dòng chênh lệch gốc`, `Số cụm lỗi`, `Chênh lệch lớn nhất`, `Đơn vị nguồn dự kiến`, `Mức ưu tiên`.
3. **Issue Clusters**:
   - Cột: `Mã Cụm Lỗi`, `Phép kiểm tra`, `Đơn vị nguồn`, `Giá trị A`, `Giá trị B`, `Chênh lệch`, `Cấp tổng hợp bị ảnh hưởng`, `Mức ưu tiên`, `Độ tin cậy`, `Phân tích & Giả thuyết`.
4. **Unit Actions**:
   - Cột: `Đơn vị`, `Khoản mục`, `Số chênh lệch`, `Ưu tiên`, `Hành động đề xuất`, `Mã Cụm Lỗi`.
5. **Raw Discrepancies**:
   - Bản ghi đầy đủ của mọi dòng có chênh lệch được phát hiện trong file nguồn.
   - Cột: `Sheet`, `Phép kiểm tra`, `Đơn vị/Công ty`, `Giá trị A (raw)`, `Giá trị B (raw)`, `Chênh lệch (raw)`, `Chênh lệch (tính lại)`, `Trạng thái`.
6. **Data Quality**:
   - Cột: `Loại Cảnh Báo`, `Phép kiểm tra`, `Chi tiết`.

---

## 4. Markdown Report (`cross-check-report.md`)
Báo cáo Markdown phải theo đúng mẫu được quy định trong `references/report-template.md`. Nội dung báo cáo phải hoàn toàn bằng tiếng Việt và tuân thủ các ràng buộc nghiệp vụ.
