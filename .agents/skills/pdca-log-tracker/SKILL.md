---
name: pdca-log-tracker
description: Tự động ghi nhận và quản lý nhật ký PDCA (Plan - Do - Check - Act) cho mọi quá trình bổ sung, chỉnh sửa hoặc cải tiến các skill và quy tắc workspace. Giúp AI Agent tra cứu lịch sử cải tiến, kiểm tra các bài học rút ra và đảm bảo chất lượng liên tục.
---

# Hướng dẫn ghi nhận Nhật ký Cải tiến Skill theo chu trình PDCA (PDCA Log Tracker)

Skill này quy định quy trình bắt buộc AI Agent phải thực hiện **mỗi khi nhận được yêu cầu bổ sung, chỉnh sửa hoặc cải tiến bất kỳ skill nào** trong workspace CFS.

---

## 1. Mục tiêu (Goal)
- **Quản lý lịch sử cải tiến tập trung**: Lưu vết lại toàn bộ các lần thêm mới, sửa đổi logic, nâng cấp giao diện hoặc khắc phục lỗi đối với các skill.
- **Tái sử dụng bài học (Act & Lessons Learned)**: Giúp AI Agent dễ dàng tra cứu lại các quyết định thiết kế và quy tắc đã được đúc kết từ các lần cải tiến trước đó.
- **Đảm bảo chất lượng liên tục**: Theo dõi chu trình PDCA (Plan -> Do -> Check -> Act) đầy đủ để tránh bỏ sót các bước kiểm tra (Check) và chuẩn hóa (Act).

---

## 2. Nơi lưu trữ Nhật ký PDCA Log
Nhật ký PDCA được lưu trữ cố định tại 2 tệp trong workspace:
1. **Tệp cấu trúc JSON (Dùng cho Agent tra cứu & cập nhật)**:
   - Path: `[pdca_log.json](file:///.agents/pdca_log.json)`
2. **Tệp giao diện Markdown (Dùng cho người dùng theo dõi & tra cứu nhanh)**:
   - Path: `[pdca_log.md](file:///.agents/pdca_log.md)`

---

## 3. Điều kiện kích hoạt (Trigger Conditions)
Skill này sẽ **tự động được áp dụng** bất cứ khi nào người dùng yêu cầu:
- "Tạo skill mới...", "Thêm skill..."
- "Chỉnh sửa skill...", "Cải tiến skill...", "Nâng cấp skill..."
- "Fix lỗi trong skill...", "Cập nhật logic đối soát/báo cáo trong skill..."
- "Bổ sung quy tắc mới cho skill/workspace..."

---

## 4. Quy trình Thực hiện Chu trình PDCA (Workflow)

### 📌 Bước 0: Kiểm tra Lịch sử PDCA cũ (Before Action Check)
Trước khi tiến hành sửa đổi hoặc thêm mới skill:
1. Đọc tệp `[pdca_log.json](file:///.agents/pdca_log.json)` hoặc chạy script tra cứu:
   ```powershell
   python ".agents/skills/pdca-log-tracker/scripts/log_pdca.py" --list --skill "<Tên_Skill>"
   ```
2. Rà soát các bài học kinh nghiệm (bước **Act**) của các lần cải tiến trước để đảm bảo không vi phạm quy tắc cũ hoặc lặp lại lỗi đã sửa.

---

### 📌 Bước 1: Plan (P - Lập kế hoạch)
Xác định rõ ràng:
- **Mục tiêu / Vấn đề cần xử lý (Objective)**: Lý do người dùng yêu cầu cải tiến skill.
- **Phạm vi tác động (Scope)**: Tên skill bị ảnh hưởng (`SKILL.md`, các script Python trong `scripts/`, quy tắc trong `AGENTS.md`).
- **Phương án giải quyết (Proposed Plan)**: Các bước dự kiến thực hiện và các ràng buộc nghiệp vụ cần tuân thủ.

---

### 📌 Bước 2: Do (D - Thực hiện)
Tiến hành cập nhật/tạo mới:
- Viết hoặc sửa đổi tệp `SKILL.md`.
- Cập nhật code trong thư mục `scripts/` của skill tương ứng.
- Cập nhật thêm các quy tắc chung trong `AGENTS.md` (nếu yêu cầu cải tiến mang tính chất toàn bộ workspace).

---

### 📌 Bước 3: Check (C - Kiểm tra & Xác minh)
Thực hiện kiểm thử thực tế:
- Chạy thử nghiệm script Python vừa sửa/tạo bằng dữ liệu thực tế hoặc dữ liệu mẫu.
- Xác minh kết quả đầu ra:
  - File HTML/Excel/CSV có đúng định dạng và đáp ứng các quy chuẩn thiết kế CFS không?
  - Có bị lỗi đè chữ, rơi icon (`&nbsp;`), sai mẫu số động hay thiếu link hướng dẫn không?
- Đánh giá trạng thái: `SUCCESS` (Thành công) hoặc `NEEDS_REFINEMENT` (Cần chỉnh sửa tiếp).

---

### 📌 Bước 4: Act (A - Chuẩn hóa & Ghi nhận Log)
1. **Rút ra bài học kinh nghiệm (Lessons Learned / Action Items)**: Ghi lại các phát hiện quan trọng, nguyên nhân lỗi và giải pháp đã áp dụng.
2. **Ghi nhật ký PDCA mới**: Chạy script helper để tự động ghi log vào `pdca_log.json` và cập nhật file `pdca_log.md`:
   ```powershell
   python ".agents/skills/pdca-log-tracker/scripts/log_pdca.py" --add `
     --skill "<Tên_Skill>" `
     --request "<Tóm_tắt_yêu_cầu_người_dùng>" `
     --plan "<Nội_dung_Plan>" `
     --do "<Nội_dung_Do>" `
     --check "<Nội_dung_Check>" `
     --act "<Nội_dung_Act>" `
     --status "SUCCESS"
   ```
3. Phản hồi kết quả cho người dùng kèm liên kết tới `[pdca_log.md](file:///.agents/pdca_log.md)`.

---

## 5. Cấu trúc một Log Entry tiêu chuẩn

```json
{
  "id": "PDCA-YYYYMMDD-001",
  "timestamp": "YYYY-MM-DD HH:mm:ss",
  "skill_name": "tên-skill",
  "user_request": "Mô tả yêu cầu cải tiến từ người dùng",
  "plan": "Mục tiêu và phương án thay đổi",
  "do": "Các tệp đã chỉnh sửa và chi tiết code/hướng dẫn",
  "check": "Kết quả chạy test và kiểm tra định dạng",
  "act": "Bài học kinh nghiệm và quy tắc được chuẩn hóa",
  "status": "SUCCESS"
}
```

---

## 6. Ràng buộc nghiêm ngặt (Constraints)
1. **Không bỏ sót bước Check**: Tuyệt đối không ghi nhận trạng thái `SUCCESS` nếu chưa chạy thử nghiệm verification script.
2. **Tự động đồng bộ Markdown**: Mọi thay đổi trong `pdca_log.json` phải luôn được ghi nhận/đồng bộ sang `pdca_log.md`.
3. **Hiển thị liên kết clickable**: Trong phản hồi người dùng, phải dẫn link tới `[pdca_log.md](file:///.agents/pdca_log.md)`.
