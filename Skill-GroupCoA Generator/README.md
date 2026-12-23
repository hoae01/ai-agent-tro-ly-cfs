# HỆ THỐNG QUẢN LÝ DỰ ÁN & SKILLS — GROUP COA GENERATOR (CFS)

Thư mục này được quy hoạch và chuẩn hóa nhằm tách biệt rõ ràng dữ liệu của từng dự án Tập đoàn (**HPG**, **SGC**), quản lý các tài liệu tham khảo chung và lưu trữ toàn bộ các **Skill tự động hóa** do AI Agent tạo ra phục vụ giải pháp Hợp nhất Báo cáo Tài chính (CFS).

---

## CẤU TRÚC THƯ MỤC CHUẨN HÓA

```text
Skill-GroupCoA Generator/
├── Project - HPG/                         # Phân hệ dữ liệu & kết quả dự án Tập đoàn Hòa Phát
│   ├── Input/                             # Dữ liệu nguồn của các đơn vị thành viên HPG
│   │   ├── Danh muc TKKT/                 # 33 bộ sổ danh mục tài khoản công ty con HPG
│   │   ├── CFS_HPG_Reports_Notes_...      # Phụ lục biểu mẫu BCTC & Thuyết minh HPG
│   │   └── GroupCoA_HPG cmt V1.xlsx       # Tệp góp ý / comment bổ sung của khách hàng
│   ├── Output/                            # Toàn bộ sản phẩm đầu ra đã chuẩn hóa của HPG
│   │   ├── GroupCoA_HPG.xlsx              # Hệ thống Group CoA 8 số chuẩn hóa (789 TK)
│   │   ├── Mapping_CoA_HPG.xlsx           # Bảng tổng hợp Mapping 22,236 dòng của 33 đơn vị
│   │   ├── Checklist_Xay_Dung_...pdf      # Checklist xây dựng Group CoA HPG dạng PDF
│   │   └── GroupCoA_HPG_v2.xlsx           # Bản lưu trữ tiến độ
│   └── scripts/                           # Toàn bộ mã nguồn script sinh dữ liệu và kiểm tra
│       ├── build_hpg_mapping_workbook.py  # Script chính sinh bảng Mapping & thống kê thiếu
│       ├── update_group_coa_hpg_full.py   # Script cập nhật danh mục Group CoA 789 TK
│       ├── verify_output_workbook.py      # Script kiểm toán và xác minh tính toàn vẹn
│       ├── build_hpg_checklist_pdf.py     # Script kết xuất file PDF Checklist
│       └── scratch/                       # Thư mục lưu các script nháp, thử nghiệm kỹ thuật
│
├── Project - SGC/                         # Phân hệ dữ liệu & kết quả dự án Saigon Co.op
│   ├── Input/                             # Dữ liệu danh mục tài khoản các công ty con SGC
│   │   ├── C.91-TTTM CÁI BÈ-...xlsx       # Danh mục tài khoản Odoo TTTM Cái Bè
│   │   ├── Subsidiaries CoA.xlsx          # Danh mục tài khoản các bộ sổ thành viên SGC
│   │   └── Subsidiaries CoA_work.xlsx     # Sổ làm việc phụ trợ SGC
│   └── Output/                            # Toàn bộ sản phẩm đầu ra của dự án SGC
│       ├── Group_CoA_Tap_Doan Final v2.xlsx  # Group CoA Saigon Co.op hoàn thiện
│       ├── Mapping_CoA_Don_Vi_vs_Group v2.xlsx # Bảng Mapping chi tiết đơn vị vs Group
│       ├── Tài khoản Oracle.xlsx          # Danh mục tài khoản hệ thống Oracle SGC
│       └── Backup v1 .. v5/               # Lịch sử các phiên bản sao lưu
│
├── Skills/                                # Thư mục lưu lại toàn bộ các Skill do AI Agent tạo ra
│   ├── group-coa-generator/               # Skill chuẩn hóa Group CoA & Ánh xạ tự động (TT99)
│   ├── daily_reconciliation/              # Skill đối soát dữ liệu giao dịch nội bộ hàng ngày
│   ├── cross-check-discrepancy-root-.../  # Skill truy vết nguyên nhân chênh lệch kiểm tra chéo
│   ├── cross-report-reconciliation-.../   # Skill phân tích kiểm tra chéo Báo cáo Tài chính
│   ├── bs-equation-discrepancy-.../       # Skill phân tích chênh lệch cân đối BS Equation
│   ├── tb-source-checker/                 # Skill kiểm tra cân đối Bảng cân đối thử (Trial Balance)
│   ├── tb-discrepancy-reporter/           # Skill lập báo cáo chi tiết chênh lệch TB
│   ├── reconcile-bs-ar-ap-detail/         # Skill đối soát chi tiết công nợ BS với AR/AP
│   ├── reconcile-finance-report/          # Skill đối soát báo cáo tài chính gốc vs CFS
│   ├── data-upload-progress-analyzer/     # Skill theo dõi tiến độ nộp dữ liệu các đơn vị
│   ├── report-approval-progress-.../      # Skill theo dõi tiến độ phê duyệt BCTC & Thuyết minh
│   ├── pdca-log-tracker/                  # Skill quản lý nhật ký cải tiến liên tục PDCA
│   └── README.md                          # Mục lục và hướng dẫn chi tiết toàn bộ các skill
│
└── References/                            # Tài liệu chuẩn mực, quy chuẩn và biểu mẫu tham chiếu chung
    ├── TT99_2025_TT-BTC/                  # Toàn văn Phụ lục 2 & Phụ lục 4 Thông tư 99/2025/TT-BTC
    ├── CFS_DEMO CoA.xlsx                  # Bảng tài khoản mẫu chuẩn giải pháp CFS
    └── Checklist_GroupCoA_Ref.xlsx        # Checklist mẫu chuẩn xây dựng Group CoA
```

---

## HƯỚNG DẪN TRUY CẬP VÀ VẬN HÀNH

1. **Dự án HPG (Hòa Phát)**:
   - Dữ liệu nguồn: xem tại `Project - HPG/Input/Danh muc TKKT`.
   - Kết quả bảng ánh xạ 33 công ty con: mở tệp `Project - HPG/Output/Mapping_CoA_HPG.xlsx`.
   - Cập nhật số liệu tự động: chạy lệnh `python "Project - HPG/scripts/build_hpg_mapping_workbook.py"`.
2. **Dự án SGC (Saigon Co.op)**:
   - Dữ liệu nguồn: xem tại `Project - SGC/Input/`.
   - Kết quả Group CoA & Mapping: xem tại `Project - SGC/Output/`.
3. **Tra cứu & Sử dụng Skills**:
   - Truy cập thư mục `Skills/` để xem toàn văn tài liệu nghiệp vụ, hướng dẫn và mã nguồn script của từng skill mà không bị ẩn trong hệ thống.
