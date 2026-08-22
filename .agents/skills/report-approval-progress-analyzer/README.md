# Report Approval Progress Analyzer Skill

Skill hỗ trợ phân tích và tổng hợp tiến độ hoàn thành phê duyệt các báo cáo tài chính và thuyết minh tài chính từ tệp `Result.xlsx`.

## Cấu trúc Thư mục

```
report-approval-progress-analyzer/
├── SKILL.md                          # Tài liệu hướng dẫn định nghĩa skill
├── README.md                         # Tài liệu giới thiệu tổng quan
└── scripts/
    ├── analyze_approval_progress.py  # Script chính đọc Excel, phân tích và xuất báo cáo HTML
    └── requirements.txt              # Thư viện Python phụ thuộc
```

## Cách sử dụng

Chạy lệnh Python để sinh báo cáo tiến độ phê duyệt cho dự án:

```powershell
python ".agents/skills/report-approval-progress-analyzer/scripts/analyze_approval_progress.py" --project OAG
```

Hoặc chỉ định đường dẫn tệp trực tiếp:

```powershell
python ".agents/skills/report-approval-progress-analyzer/scripts/analyze_approval_progress.py" --input "Project/OAG/Input/Result.xlsx" --output-dir "Project/OAG/Output"
```

## Kết quả Đầu ra
Tệp HTML duy nhất được tạo tại `Project/[Project]/Output/Bao_cao_tien_do_phe_duyet_YYYY-MM-DD.html`.
