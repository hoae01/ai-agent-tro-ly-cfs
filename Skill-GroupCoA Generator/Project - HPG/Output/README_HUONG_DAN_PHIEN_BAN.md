# 📌 HƯỚNG DẪN TRA CỨU PHIÊN BẢN HỆ THỐNG TÀI KHOẢN TẬP ĐOÀN HÒA PHÁT (HPG)

Tài liệu này giải thích cấu trúc và phân biệt các tệp **Group CoA** và **Mapping CoA** mới nhất trong thư mục `Project - HPG/Output`.

---

## 🚀 DANH SÁCH CÁC BẢN MỚI NHẤT (OFFICIAL LATEST)

| STT | Tên Tệp Excel Mới Nhất | Đối Tượng Áp Dụng | Số Lượng TK / Dòng | Trạng Thái / Nội Dung Cập Nhật |
| :---: | :--- | :--- | :---: | :--- |
| **1** | [GroupCoA_HPG_CongTyCon_LATEST.xlsx](file:///c:/Users/HoangVD8/OneDrive%20-%20FPT%20Corporation/Documents/AI%20Agent%20-%20Tr%E1%BB%A3%20l%C3%BD%20CFS/Skill-GroupCoA%20Generator/Project%20-%20HPG/Output/GroupCoA_HPG_CongTyCon_LATEST.xlsx) | **33 Công ty Con** (Thép, Nông nghiệp, Gia dụng, Cảng biển...) | **753 TK** | **Bản mới nhất** sau khi xử lý triệt để 52 comments (xóa 41 TK thừa, bổ sung 8 TK thiếu, chuyển 16 TK sang Đặc thù HPG, loại bỏ 11 TK trùng lặp). |
| **2** | [GroupCoA_HPG_CongTyLienKet_LATEST.xlsx](file:///c:/Users/HoangVD8/OneDrive%20-%20FPT%20Corporation/Documents/AI%20Agent%20-%20Tr%E1%BB%A3%20l%C3%BD%20CFS/Skill-GroupCoA%20Generator/Project%20-%20HPG/Output/GroupCoA_HPG_CongTyLienKet_LATEST.xlsx) | **21 Công ty Liên kết (B00)** (Khối BĐS, Hạ tầng KCN, Xây lắp, Dịch vụ tòa nhà) | **698 TK** | **Bản mới nhất** thiết kế chuyên biệt cho phương pháp Vốn chủ sở hữu (Equity Method) và bao quát toàn diện các dự án KCN, BĐS đô thị, kho xưởng cho thuê, xử lý nước thải. |
| **3** | [Mapping_CoA_HPG_CongTyCon_LATEST.xlsx](file:///c:/Users/HoangVD8/OneDrive%20-%20FPT%20Corporation/Documents/AI%20Agent%20-%20Tr%E1%BB%A3%20l%C3%BD%20CFS/Skill-GroupCoA%20Generator/Project%20-%20HPG/Output/Mapping_CoA_HPG_CongTyCon_LATEST.xlsx) | **33 Công ty Con** | **22,236 dòng** | **Bản mới nhất** ma trận ánh xạ 33 công ty con vào Group CoA 8 số (100% tài khoản lá đã map, 0 unmapped, có cột Confidence Score, loại sạch liên doanh B00). |

---

## 📂 QUY ƯỚC ĐỒNG BỘ TÊN GỐC (SYSTEM SYNC)

Để đảm bảo các script tự động hóa trong hệ thống CFS luôn hoạt động ổn định, các tệp mang tên gốc cũng luôn được đồng bộ 100% nội dung với các bản `_LATEST`:
- `GroupCoA_HPG.xlsx` $\equiv$ `GroupCoA_HPG_CongTyCon_LATEST.xlsx` (753 TK)
- `GroupCoA_LDLK_HPG.xlsx` $\equiv$ `GroupCoA_HPG_CongTyLienKet_LATEST.xlsx` (698 TK)
- `Mapping_CoA_HPG.xlsx` $\equiv$ `Mapping_CoA_HPG_CongTyCon_LATEST.xlsx` (22,236 dòng)

---

## 🗄️ CÁC BẢN CŨ ĐÃ LƯU TRỮ VÀO THƯ MỤC `Archive_Old_Versions/`

Các tệp nháp cũ đã được chuyển vào thư mục [Archive_Old_Versions/](file:///c:/Users/HoangVD8/OneDrive%20-%20FPT%20Corporation/Documents/AI%20Agent%20-%20Tr%E1%BB%A3%20l%C3%BD%20CFS/Skill-GroupCoA%20Generator/Project%20-%20HPG/Output/Archive_Old_Versions/) để không gây nhầm lẫn:
- `GroupCoA_HPG_Updated_Draft_20261118.xlsx`: Bản nháp cũ ngày 18/11/2026 (762 TK).
- `GroupCoA_HPG_v2_Temp_20261123.xlsx`: Bản tạm v2 trong quá trình cập nhật comment.
