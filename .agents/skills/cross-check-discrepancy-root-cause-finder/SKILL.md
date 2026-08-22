---
name: cross-check-discrepancy-root-cause-finder
description: >
  Truy vết và xác định chính xác các dòng giao dịch/bút toán gây ra chênh lệch kiểm tra chéo (Cross-check)
  giữa các chỉ tiêu Báo cáo Tài chính (như Dòng tiền 02 vs Khấu hao TSCĐ/LTTM, Doanh thu/Chi phí nội bộ vs Công nợ,
  BS Equation Check, CF Check...). Đọc dữ liệu chi tiết CSV/Excel, áp dụng quy tắc nghiệp vụ cho từng phép kiểm tra
  và xuất báo cáo Excel giải trình nguyên nhân chênh lệch chi tiết. Sử dụng khi người dùng yêu cầu tìm các dòng tạo ra
  khoản chênh lệch, giải trình nguyên nhân chênh lệch kiểm tra chéo, hoặc phân tích chi tiết dữ liệu phát sinh.
---

# Skill: Truy vết Nguyên nhân Chênh lệch Kiểm tra chéo (Cross-check Discrepancy Root Cause Finder)

## 1. Bối cảnh & Mục tiêu Nghiệp vụ
Báo cáo kiểm tra chéo (Cross-check) hàng ngày tổng hợp các sai lệch giữa các chỉ tiêu Báo cáo tài chính (BS, PL, CF, Thuyết minh). Tuy nhiên, số chênh lệch trên báo cáo tổng hợp chỉ là **con số tổng cộng**. 

Mục tiêu của skill này là:
1. **Đào sâu (Drill-down)** từ con số chênh lệch tổng hợp xuống dữ liệu phát sinh chi tiết (CSV / Sổ chi tiết / Trial Balance Detail).
2. **Áp dụng bộ Quy tắc Nghiệp vụ riêng biệt** cho từng phép kiểm tra chéo để lọc và khớp nối dữ liệu 2 phía.
3. **Định vị chính xác dòng giao dịch gây lệch**: Mã đơn vị phát sinh, Mã tài khoản, Tên tài khoản, Phát sinh Nợ/Có, Mã giao dịch, Nhóm nghiệp vụ và Diễn giải.
4. **Xuất báo cáo Excel giải trình chuyên nghiệp** lưu vào thư mục `Output` của dự án tương ứng.

---

## 2. Các Quy tắc Phân tích Chênh lệch theo từng Phép kiểm tra (Category Rules)

### Quy tắc 1: Dòng tiền số 02 vs Khấu hao TSCĐ & Phân bổ Goodwill (CF 02 vs Depr/Amort)
- **Bản chất nghiệp vụ**:
  - *Chỉ tiêu Dòng tiền số 02*: Lên từ phát sinh các Tài khoản Chi phí khấu hao TSCĐ và Chi phí phân bổ Lợi thế thương mại (Goodwill) đầu `6` (chủ yếu là `64240001` - CP Khấu hao TSCĐ, `64240080` - Chi phí phân bổ Goodwill...).
  - *Chỉ tiêu Khấu hao trong kỳ (Thuyết minh/CF)*: Lên từ Phát sinh Có của các Tài khoản Hao mòn lũy kế `214...` và Phân bổ lũy kế LTTM `29000090`.
- **Công thức Chênh lệch**:
  $$\text{Chênh lệch} = \sum \text{PS Nợ (TK 6424...)} - \sum \text{PS Có (TK 214... + TK 29000090...)}$$
- **Cách tìm nguyên nhân**:
  1. Lọc toàn bộ các dòng phát sinh của TK `6424...` và TK `214...`/`29000090` thuộc sổ/công ty bị lệch (đặc biệt là các sổ bút toán điều chỉnh hợp nhất `ADJ@...`).
  2. Ghép cặp (Matching) từng đơn vị phát sinh và chi tiết nghiệp vụ giữa 2 nhóm tài khoản.
  3. Xác định các bút toán điều chỉnh khử LNNB / Giao dịch nội bộ chỉ ghi nhận ở 1 phía tài khoản chi phí `6424` mà KHÔNG ghi nhận bút toán đối ứng ở phía tài khoản khấu hao lũy kế `214`/`29000090` (hoặc ngược lại).

---

### Quy tắc 2: Doanh thu / Chi phí Nội bộ vs Công nợ Nội bộ (Sale vs AR / Purchase vs AP)
- **Nhóm I [Sale vs AR nội bộ]**:
  - *Tài khoản Doanh thu/Lãi*: `51510001`, `51510003` (Lãi tiền gửi, lãi cho vay nội bộ).
  - *Tài khoản Công nợ đối ứng*: `13830001`, `12830001` (Phải thu/Cho vay nội bộ).
- **Nhóm II [Purchase vs AP nội bộ]**:
  - *Tài khoản Chi phí/Lãi*: `63510001` (Chi phí lãi vay nội bộ).
  - *Tài khoản Công nợ đối ứng*: `33880002`, `34110011`, `33880022` (Phải trả lãi vay, vay nội bộ).
- **Cách tìm nguyên nhân**:
  1. So sánh tổng doanh thu/chi phí phát sinh nội bộ với tổng công nợ phát sinh theo từng cặp đơn vị (`Đ.vị phát sinh` - `Đ.vị tham chiếu`).
  2. Tìm các giao dịch lệch kỳ (một bên đã ghi nhận doanh thu/chi phí nhưng bên kia chưa ghi nhận công nợ) hoặc lệch mã đối tượng giao dịch nội bộ.

---

### Quy tắc 3: Cân đối Bảng Cân đối kế toán (BS Equation Check)
- **Bản chất**: $\text{Tổng Tài sản} \neq \text{Tổng Nguồn vốn}$.
- **Cách tìm nguyên nhân**:
  1. Kiểm tra hạch toán sai cấp tài khoản: Do Kế toán hạch toán vào **Tài khoản cha** (Parent Account) thay vì **Tài khoản lá** (Leaf Account).
  2. Bút toán kết chuyển TK 911 trên hệ thống API không đọc được TK cha $\rightarrow$ dẫn đến Nguồn vốn thiếu hoặc LNST chưa phân phối lệch đúng bằng giá trị bút toán hạch toán trên TK cha.

---

### Quy tắc 4: Các Phép kiểm tra Dòng tiền & Thuyết minh khác (CF & Note Checks)
- **Lãi tiền gửi / Chi phí lãi vay**: So sánh PS TK `515` / `635` với Dòng tiền từ hoạt động đầu tư / tài chính trên Báo cáo Lưu chuyển tiền tệ.
- **Chi phí Thuế TNDN hoãn lại**: So sánh TK `82120001` với biến động TK `243` / `347`.
- **Người mua trả tiền trước / Trả trước cho nhà cung cấp**: Bắt buộc thuộc **VI. Nhóm [Phải thu phải trả]** (không xếp nhầm vào CF Check).

---

### Quy tắc 5: Kiểm tra Tiền & Tương đương tiền (Cash/CF vs Cash/BS)
- **Bản chất nghiệp vụ**:
  - *Giá trị Cash/CF*: Tương ứng với **Chỉ tiêu 70** (Tiền và tương đương tiền cuối năm/kỳ) trên Báo cáo Lưu chuyển tiền tệ (LCTT). Công thức: $\text{Chỉ tiêu 70} = \text{Chỉ tiêu 50 (Lưu chuyển thuần trong kỳ)} + \text{Chỉ tiêu 60 (Dư đầu kỳ)} + \text{Chỉ tiêu 61 (Ảnh hưởng tỷ giá)}$.
  - *Giá trị Cash/BS*: Tương ứng với **Chỉ tiêu 110** (Tiền và các khoản tương đương tiền) trên Báo cáo Tình hình tài chính (BCTC). Được cấu hình từ tổng Số dư cuối kỳ các tài khoản Tiền (`111`, `112`, `113`, `1281`).
  - *Nguyên tắc cân đối*: $\text{Giá trị Cash/CF (Chỉ tiêu 70)} = \text{Giá trị Cash/BS (Chỉ tiêu 110)}$.
- **Các nguyên nhân chênh lệch thường gặp**:
  1. **Bỏ sót Dư đầu kỳ (Chỉ tiêu 60 = 0)**: Báo cáo LCTT bị bỏ sót hoặc tính thiếu số dư đầu kỳ của các tài khoản Tiền (Chỉ tiêu 60), dẫn đến Chỉ tiêu 70 bị lệch đúng bằng Tổng Dư đầu kỳ các tài khoản Tiền trên Bảng cân đối thử (TB).
  2. **Thiếu/Lệch cấu hình tài khoản**: Tệp `Cấu hình BS.xlsx` và `Cấu hình CF.xlsx` mapping thiếu các sub-account phát sinh mới (ví dụ: TK 112102071, 112111031...).
  3. **Lệch công thức tính Chỉ tiêu 50/70**: Chỉ tiêu 50 không cộng đủ các dòng dòng tiền hoạt động KD (20), ĐT (30), TC (40).
- **Cách truy vết**:
  1. Đọc tệp `Cấu hình BS.xlsx` và `Cấu hình CF.xlsx` để trích xuất danh sách tài khoản cấu thành Chỉ tiêu 110 và Chỉ tiêu 60/70.
  2. Đọc tệp `TB` (Trial Balance) của đơn vị, lọc toàn bộ các tài khoản tiền `111...`, `112...`, `113...`, `1281...`.
  3. Tính tổng Dư đầu kỳ và Dư cuối kỳ của các tài khoản Tiền trên TB:
     - $\text{Cash/BS (TB)} = \sum \text{Dư cuối kỳ (TK 111, 112, 113, 1281)}$.
     - $\text{Cash Đầu kỳ (TB)} = \sum \text{Dư đầu kỳ (TK 111, 112, 113, 1281)}$.
  4. Đã đối chiếu: So sánh $\text{Cash/BS (TB)}$ với Chỉ tiêu 110 BCTC, và so sánh $(\text{Chỉ tiêu 50 LCTT} + \text{Cash Đầu kỳ TB})$ với Chỉ tiêu 70 LCTT. Nếu Chỉ tiêu 60 LCTT đang bằng 0, kết luận nguyên nhân do bỏ sót Dư đầu kỳ.

---

### Quy tắc 6: Kiểm tra Lợi nhuận trước thuế (PBT/CF vs PBT/PnL)
- **Bản chất nghiệp vụ**:
  - *PBT/CF*: Lợi nhuận trước thuế dòng tiền (Chỉ tiêu 01 trên Báo cáo LCTT).
  - *PBT/PnL*: Tổng lợi nhuận kế toán trước thuế (Chỉ tiêu 50 trên Báo cáo PnL/KQKD).
  - *Nguyên tắc cân đối*: $\text{PBT/CF (Chỉ tiêu 01)} = \text{PBT/PnL (Chỉ tiêu 50)}$.
- **Các nguyên nhân chênh lệch thường gặp**:
  1. **Cấu hình LCTT trừ nhầm bút toán kết chuyển LNST kỳ trước**: `Cấu hình CF.xlsx` cho Chỉ tiêu 01 lấy LNST kết chuyển TK `42120011` cộng thuế TNDN rồi trừ đi số dư/bút toán điều chỉnh kỳ trước của TK `42120011`. Trong khi PnL Chỉ tiêu 50 chỉ lấy số phát sinh doanh thu/chi phí thuần trong kỳ.
  2. **Bỏ sót doanh thu/chi phí khác**: Một số TK thu nhập/chi phí khác (711, 811) được ghi nhận trên PnL nhưng chưa đưa vào Chỉ tiêu 01 LCTT.
- **Cách truy vết**:
  1. So sánh Chỉ tiêu 01 LCTT và Chỉ tiêu 50 PnL, tính $\Delta = \text{PBT/CF} - \text{PBT/PnL}$.
  2. Quét dữ liệu TB tại các TK `4211`, `42120011` và các TK loại `5`, `6`, `7`, `8` để tìm các dòng có giá trị tuyệt đối đúng bằng $|\Delta|$.
  3. Kiểm tra công thức trong `Cấu hình CF.xlsx` đối với Chỉ tiêu 01 để điều chỉnh lại nguồn lấy dữ liệu chuẩn.

---

### Quy tắc 7: Kiểm tra Biến động Vốn chủ sở hữu (Note BS-26A vs BS Chỉ tiêu 420)
- **Bản chất nghiệp vụ**:
  - *Thuyết minh VCSH*: Thể hiện biến động các cấu phần VCSH từ Đầu kỳ đến Cuối kỳ (Vốn góp, Thặng dư, Quỹ, LNST chưa phân phối...).
  - *BCTC Chỉ tiêu 420*: Lợi nhuận sau thuế chưa phân phối cuối kỳ trên Bảng cân đối kế toán.
  - *Nguyên tắc cân đối*: $\text{LNST chưa phân phối Số dư cuối kỳ (Note BS-26A)} = \text{BCTC Chỉ tiêu 420}$.
- **Các nguyên nhân chênh lệch thường gặp**:
  1. **Thiếu số dư đầu kỳ trên Thuyết minh**: Thuyết minh VCSH để Dư đầu năm cột LNST chưa phân phối bằng 0 VND trong khi BCTC Chỉ tiêu 420a có số dư.
  2. **Dòng "- Biến động khác" trên Thuyết minh tự hạch toán giảm trừ**: Thuyết minh xuất hiện dòng biến động khác giảm trừ LNST không tương ứng với các giao dịch trên TB.
- **Cách truy vết**:
  1. Lấy $\Delta = \text{LNST Cuối kỳ (Note BS-26A)} - \text{LNST Cuối kỳ (BCTC Chỉ tiêu 420)}$.
  2. Kiểm tra Dư đầu kỳ: $\Delta_{\text{Đầu kỳ}} = \text{Dư đầu kỳ Note} - \text{Chỉ tiêu 420a BCTC}$.
  3. Lọc dòng "- Biến động khác" trên Cột LNST chưa phân phối của Thuyết minh ($V_{\text{biến động khác}}$).
  4. Xác định phương trình chênh lệch: $\Delta = V_{\text{biến động khác}} - \Delta_{\text{Đầu kỳ}}$.

---

## 3. Quy trình Thực hiện Chuẩn (Workflow)

### Bước 1: Nhắc nhở Người dùng & Kiểm tra Dữ liệu Đầu vào (Bắt buộc)
- Chủ động nhắc nhở người dùng kiểm tra các tệp Excel/CSV trong thư mục `Input` tương ứng (`Project/[Project]/Input/` hoặc `Reconcile Cross-check/Input/`).
- Kiểm tra sự tồn tại thực tế của tệp dữ liệu chi tiết (ví dụ: `59cf40de-7813-44ad-b65e-64ded6636374.csv` hoặc `cross-check.xlsx`).

### Bước 2: Chạy Script Phân tích Truy vết
Sử dụng script Python đi kèm skill:
```powershell
python ".agents/skills/cross-check-discrepancy-root-cause-finder/scripts/find_discrepancy_cause.py" --input "<Đường dẫn file CSV/Excel chi tiết>" --rule <Mã quy tắc: dt02|sale_ar|pur_ap|bs_eq> --entity "<Tên công ty lệch, VD: ADJ@OAG.CS>"
```

### Bước 3: Định vị Dòng gây Lệch & Xuất Báo cáo Excel
- Script sẽ tự động quét, khớp nối dữ liệu 2 phía, tính toán chênh lệch và trích xuất đúng các dòng giao dịch thiếu/lệch đối ứng.
- Xuất kết quả ra file Excel 3 sheet lưu tại thư mục `Output` của dự án (`Project/[Project]/Output/` và `Reconcile Cross-check/Output/`).

---

## 4. Quy chuẩn Báo cáo Excel Đầu ra

File Excel xuất ra phải tuân thủ các quy chuẩn thiết kế chuyên nghiệp:
- **Sheet 1: `Tong_hop_Chenh_lech`**:
  - Bảng tổng hợp số liệu 2 phía và giá trị chênh lệch.
  - Bảng chi tiết các dòng giao dịch trực tiếp gây ra chênh lệch (Highlight màu da cam/đỏ `FCE4D6` / `C00000`).
  - Hộp văn bản giải trình nguyên nhân kế toán và khuyến nghị điều chỉnh.
- **Sheet 2: `Chi_tiet_Tieu_chi_A`**: Chi tiết toàn bộ các dòng thuộc vế A (VD: Dòng tiền 02 / TK 6424...).
- **Sheet 3: `Chi_tiet_Tieu_chi_B`**: Chi tiết toàn bộ các dòng thuộc vế B (VD: Khấu hao / TK 214, 290...).
- **Định dạng số**: `#,#0` cho nguyên tệ/VND, font Arial, tự động căn chỉnh độ rộng cột (`auto-fit width`).

---

### Quy tắc 8: CF Check Lãi tiền gửi & Tiền cho vay (PS Nợ TK 128/138 vs DT TK 515)

- **Bản chất nghiệp vụ**:
  - *Nhóm A — PS Nợ TK 128/138 Lãi*: CFS lấy **Gross PS Nợ** (không trừ PS Có) của các TK: `1283121` (Lãi cho vay ngắn hạn - ngoài), `1283122` (Lãi cho vay ngắn hạn - nội bộ), `1283222` (Lãi cho vay dài hạn - nội bộ), `1388132` (Phải thu lãi - ngoài), `1388133` (Phải thu lãi - nội bộ).
  - *Nhóm B — DT TK 515 Lãi*: CFS lấy **Net PS Có** (Có trừ Nợ) của các TK: `51511` (Lãi ngoài), `51512` (Lãi nội bộ).

- **Nguyên tắc hạch toán chuẩn** (để CF Check = 0):
  ```
  Bước 1: Dr TK 128xxx / 138xxx  —  Cr TK 515xxx  (Ghi nhận lãi phát sinh)
  Bước 2: Dr TK 112xxx           —  Cr TK 128xxx / 138xxx  (Thu tiền về)
  ```
  Bất kỳ bút toán nào bỏ qua bước 1 (ghi thẳng Dr 112 / Cr 515) đều gây chênh lệch (thiếu PS Nợ Nhóm A).

- **Phân tách chênh lệch thành 2 thành phần (QUAN TRỌNG — đã kiểm chứng)**:
  1. **Thành phần 1 — PS Có TK 128/138 bị loại trừ (CFS lấy Gross Nợ mà không trừ Có)**: Khi có bút toán chuyển sổ nội bộ `Dr 1388133 / Cr 1283222`, CFS vẫn tính toàn bộ Gross PS Nợ 1283222 vào Nhóm A mà không khấu trừ PS Có đó → tạo ra phần chênh lệch bằng đúng giá trị PS Có bị "không trừ". Xử lý: kiểm tra bút toán trên ERP, bổ sung `Dr 1388133 / Cr 515xxx` tương ứng.
  2. **Thành phần 2 — Thiếu ghi nhận Doanh thu 515**: PS Nợ NET thực tế của nhóm 128/138 Lãi vẫn lớn hơn Net DT 515 → tức là có khoản lãi cho vay đã ghi nhận phải thu (`Dr 128xxx`) nhưng chưa ghi nhận doanh thu (`Cr 515xxx`). Xử lý: tìm trong GL để bổ sung bút toán `Dr 128xxx / Cr 515xxx` còn thiếu.

  > **⚠️ CẢNH BÁO**: Không đơn giản hóa bằng cách chỉ hướng dẫn khách hàng điều chỉnh 1 thành phần. Phải xử lý ĐỦ CẢ 2 THÀNH PHẦN để tổng chênh lệch về 0 VND.

- **Xác định phương thức Upload dữ liệu từ trường `Mã giao dịch`**:
  - `FAST_BCONS_FBO`, `SAP_xxx`, `ORACLE_xxx`, `MISA_xxx`... → **Đồng bộ tự động qua API** → Ưu tiên điều chỉnh trên ERP & Đồng bộ lại.
  - Giá trị trống hoặc tự điền → **Upload Excel thủ công** → Điều chỉnh file Excel & Upload lại.

- **Thứ tự ưu tiên hướng dẫn xử lý**:
  1. 🥇 **CÁCH 1 (ƯU TIÊN)**: Điều chỉnh bút toán trên phần mềm kế toán ERP → đồng bộ lại API. Luôn gán đúng mã đối tượng công nợ khi hạch toán TK 138/128.
  2. 🥈 **CÁCH 2 (DỰ PHÒNG — Bất khả kháng)**: Hạch toán bút toán điều chỉnh trực tiếp trên CFS (Hợp nhất → Bút toán Đ/chỉnh). Chỉ dùng khi kỳ đã đóng trên ERP.
  > **TUYỆT ĐỐI không khuyến nghị Bút toán điều chỉnh CFS là phương án chính.**

- **Tham chiếu Knowledge Base**: [`Knowledge-Base-CF-Crosscheck.md`](file:///c:/Users/PC/OneDrive%20-%20FPT%20Corporation/Documents/AI%20Agent%20-%20Tr%E1%BB%A3%20l%C3%BD%20CFS/.agents/Knowledge-Base-CF-Crosscheck.md)

---

## 5. Ràng buộc & Lưu ý quan trọng
1. **Luôn lưu vào thư mục `Output`**: Kết quả phân tích Excel phải luôn được xuất vào thư mục `Output` của dự án tương ứng.
2. **Không kết luận cảm tính**: Tất cả kết luận nguyên nhân phải dựa trên dòng dữ liệu phát sinh có thật trong tệp đầu vào.
3. **Cung cấp Markdown Link**: Phải cung cấp đường dẫn clickable theo chuẩn `file:///...` đến các tệp Excel đã sinh.
4. **Phân tách đủ thành phần**: Với CF Check Lãi tiền gửi, bắt buộc phân tách chênh lệch thành ít nhất 2 thành phần (Gross vs Net Nợ 128/138 và thiếu DT 515) trước khi hướng dẫn xử lý.
5. **Ràng buộc Chính xác Tuyệt đối (TUYỆT ĐỐI CẤM SỐ LỆCH LÀM TRÒN)**: Tất cả các số liệu chênh lệch kiểm tra chéo bắt buộc phải chính xác tuyệt đối tới từng đồng (VND). Tuyệt đối cấm sử dụng các khái niệm "làm tròn", "bù trừ làm tròn", "sai số làm tròn" để giải thích cho bất kỳ sự chênh lệch nào. Mọi khoản chênh lệch phải được chứng minh đầy đủ 100% bằng các dòng giao dịch thực tế và công thức toán học kế toán chuẩn xác.

