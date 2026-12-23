# BÁO CÁO PHÂN TÍCH KIỂM TRA CHÉO BÁO CÁO TÀI CHÍNH

## 1. Thông tin chung

- **File nguồn**: Kiểm tra chéo.xlsx
- **Sheet được phân tích**: Sheet1
- **Kỳ báo cáo**: N/A
- **Thời điểm phân tích**: 2026-07-14 11:09:27
- **Ngưỡng sai số (Tolerance)**: 0
- **Ngưỡng trọng yếu**: Không áp dụng (Báo cáo toàn bộ chênh lệch)

## 2. Tóm tắt điều hành

- **Tổng số phép kiểm tra**: 16
- **Số phép kiểm tra có chênh lệch**: 7
- **Tổng số dòng chênh lệch gốc**: 41
- **Tổng số cụm vấn đề sau khi loại trùng**: 21
- **Số vấn đề P1 (Ưu tiên cao nhất)**: 10
- **Số vấn đề P2 (Ưu tiên cao)**: 8
- **Số vấn đề P3 (Theo dõi và xử lý)**: 3
- **Các đơn vị cần ưu tiên xử lý**: VNB, PHP.CS, VIMC.HO, PHP, TTYT

## 3. Tổng hợp theo phép kiểm tra

| STT | Phép kiểm tra | Số dòng chênh lệch | Số cụm vấn đề | Chênh lệch lớn nhất | Đơn vị nguồn dự kiến | Mức ưu tiên |
|---:|---|---:|---:|---:|---|---|
| 1 | 1. BS Equation Check - TT99 | 3 | 1 | 1.854.316.935 | VNB | P1 |
| 2 | 2. PBT/CF vs. PBT/PnL | 0 | 0 | 0 | - | P3 |
| 3 | 3. Cash/CF vs. Cash/BS | 21 | 15 | 18.181.724.133 | ADJ@VIMC.CS, VIMC.HO, VIMC.CS, VIMC_LINES.CS, VMD, VIMC.DV, VINASHIP, PHP.CS, SGN_PORT.HO, SGN_PORT.CS, SAMSET, SP.TECSERCO, SPL, SASTECO, CCT | P1 |
| 4 | 4. BS Open Equation Check | 0 | 0 | 0 | - | P3 |
| 5 | 5. Số dư TK Chi phí trung gian phải = 0 | 4 | 1 | 157.123.359.457 | VIMC.HO + VLC | P1 |
| 6 | Phải thu khách hàng ngắn hạn  EA | 3 | 1 | 622.666.304 | VNB | P2 |
| 7 | 8. Phải trả người bán ngắn hạn  EA | 0 | 0 | 0 | - | P3 |
| 8 | 9. Người mua trả tiền trước ngắn hạn  EA | 0 | 0 | 0 | - | P3 |
| 9 | 10. Trả trước cho nhà cung cấp ngắn hạn  EA | 0 | 0 | 0 | - | P3 |
| 10 | 11. Phải thu về cho vay ngắn hạn  EA | 0 | 0 | 0 | - | P3 |
| 11 | 12. Phải thu về cho vay dài hạn  EA | 0 | 0 | 0 | - | P3 |
| 12 | 13. Vay và nợ thuê tài chính ngắn hạn  EA | 0 | 0 | 0 | - | P3 |
| 13 | 14. Vay và nợ thuê tài chính dài hạn  EA | 2 | 1 | 12.230.901.183 | PHP.CS | P1 |
| 14 | 15. Phải trả ngắn hạn khác (Không bao gồm KPCĐ, BHXH, BHYT, BHTN)   EA | 5 | 1 | 1.066.438.709 | PHP + VNB | P1 |
| 15 | 16. Phải trả dài hạn khác  EA | 0 | 0 | 0 | - | P3 |
| 16 | 17. Phải thu ngắn hạn khác  EA | 3 | 1 | 379.601.930 | TTYT | P2 |

## 4. Các vấn đề ưu tiên

| Ưu tiên | Phép kiểm tra | Đơn vị nguồn dự kiến | Giá trị A | Giá trị B | Chênh lệch | Cấp tổng hợp bị ảnh hưởng | Độ tin cậy |
|---|---|---|---:|---:|---:|---|---|
| P1 | 5. Số dư TK Chi phí trung gian phải = 0 | VIMC.HO + VLC | 18.806.363.184 | - | 157.123.359.457 | VIMC.HO.CS, VIMC.CS | MEDIUM |
| P1 | 3. Cash/CF vs. Cash/BS | VIMC.CS | 3.756.180.212.464 | 3.737.998.488.331 | 18.181.724.133 | - | LOW |
| P1 | 14. Vay và nợ thuê tài chính dài hạn  EA | PHP.CS | 1.683.786.854.721 | 1.696.017.755.904 | -12.230.901.183 | VIMC.CS | LOW |
| P1 | 3. Cash/CF vs. Cash/BS | VIMC.HO | 215.604.334.809 | 206.233.359.769 | 9.370.975.040 | VIMC.HO.CS | HIGH |
| P1 | 3. Cash/CF vs. Cash/BS | SGN_PORT.CS | 514.303.036.250 | 509.113.294.115 | 5.189.742.135 | - | LOW |
| P1 | 3. Cash/CF vs. Cash/BS | SGN_PORT.HO | 482.461.764.676 | 477.924.289.260 | 4.537.475.416 | SGN_PORT.HO.CS | HIGH |
| P1 | 1. BS Equation Check - TT99 | VNB | 43.234.393.146 | 41.380.076.211 | 1.854.316.935 | VIMC.CS, VNB.CS | HIGH |
| P1 | 3. Cash/CF vs. Cash/BS | VINASHIP | 162.316.269.862 | 160.750.615.068 | 1.565.654.794 | VINASHIP.CS | HIGH |
| P1 | 3. Cash/CF vs. Cash/BS | PHP.CS | 589.407.561.517 | 588.215.986.264 | 1.191.575.253 | ADJ@PHP.CS | LOW |
| P1 | 15. Phải trả ngắn hạn khác (Không bao gồm KPCĐ, BHXH, BHYT, BHTN)   EA | PHP + VNB | 87.638.868.867 | 88.621.307.576 | -1.066.438.709 | PHP.CS, VIMC.CS, VNB.CS | MEDIUM |
| P2 | Phải thu khách hàng ngắn hạn  EA | VNB | 8.923.304.872 | 9.545.971.176 | -622.666.304 | VIMC.CS, VNB.CS | HIGH |
| P2 | 3. Cash/CF vs. Cash/BS | SAMSET | 4.305.868.068 | 3.767.173.837 | 538.694.231 | - | HIGH |
| P2 | 3. Cash/CF vs. Cash/BS | VIMC.DV | 5.692.692.109 | 5.163.749.217 | 528.942.892 | - | HIGH |
| P2 | 3. Cash/CF vs. Cash/BS | VIMC_LINES.CS | 220.710.638.193 | 220.183.453.220 | 527.184.973 | - | LOW |
| P2 | 17. Phải thu ngắn hạn khác  EA | TTYT | 456.901.930 | 77.300.000 | 379.601.930 | PHP.CS, VIMC.CS | HIGH |
| P2 | 3. Cash/CF vs. Cash/BS | ADJ@VIMC.CS | 183.032.189 | - | 183.032.189 | - | LOW |
| P2 | 3. Cash/CF vs. Cash/BS | CCT | 57.150.105.766 | 56.996.546.017 | 153.559.749 | CCT.CS | HIGH |
| P2 | 3. Cash/CF vs. Cash/BS | SPL | 382.481.109 | 286.948.232 | 95.532.877 | - | HIGH |
| P3 | 3. Cash/CF vs. Cash/BS | SP.TECSERCO | 6.618.637.202 | 6.605.748.276 | 12.888.926 | - | HIGH |
| P3 | 3. Cash/CF vs. Cash/BS | SASTECO | 12.548.788.149 | 12.543.637.464 | 5.150.685 | - | HIGH |

## 5. Phân tích chi tiết từng cụm vấn đề

### ISSUE-005

- **Phép kiểm tra**: 5. Số dư TK Chi phí trung gian phải = 0
- **Đơn vị nguồn có khả năng**: VIMC.HO + VLC
- **Các đơn vị tổng hợp bị ảnh hưởng**: VIMC.HO.CS, VIMC.CS
- **Giá trị chênh lệch**: 157.123.359.457
- **Phân tích**: Phát hiện chênh lệch 157.123.359.457 tại đơn vị VIMC.HO + VLC. Chênh lệch này tại cấp tổng hợp được cấu thành từ các đơn vị thành viên: VIMC.HO (18.806.363.184 - chiếm 11.97%), VLC (138.316.996.273 - chiếm 88.03%).
- **Bằng chứng**:
  - Dòng 86:  VIMC.CS | A: 157.123.359.457 | B: - | Lệch: 157.123.359.457
  - Dòng 87:  VIMC.HO.CS | A: 157.123.359.457 | B: - | Lệch: 157.123.359.457
  - Dòng 89:  VIMC.HO | A: 18.806.363.184 | B: - | Lệch: 18.806.363.184
  - Dòng 88:  VLC | A: 138.316.996.273 | B: - | Lệch: 138.316.996.273
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Chưa thực hiện bút toán kết chuyển chi phí cuối kỳ sang TK 154 hoặc 632.
  - Bút toán kết chuyển bị thiếu hoặc sai tỷ lệ.
  - Có phát sinh bút toán hạch toán thủ công sau khi đã khóa sổ và kết chuyển.
- **Hành động đề xuất**:
  - Yêu cầu đơn vị VIMC.HO + VLC rà soát số dư các tài khoản đầu 62x (621, 622, 623, 627) và thực hiện kết chuyển đầy đủ.
  - Kiểm tra nhật ký chung xem có bút toán nào hạch toán sai tài khoản đối ứng sau khi khóa sổ.
- **Mức độ tin cậy**: **MEDIUM**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: VIMC.CS
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 18.181.724.133
- **Phân tích**: Phát hiện chênh lệch 18.181.724.133 tại đơn vị VIMC.CS.
- **Bằng chứng**:
  - Dòng 30:  VIMC.CS | A: 3.756.180.212.464 | B: 3.737.998.488.331 | Lệch: 18.181.724.133
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC.CS trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **LOW**

---

### ISSUE-014

- **Phép kiểm tra**: 14. Vay và nợ thuê tài chính dài hạn  EA
- **Đơn vị nguồn có khả năng**: PHP.CS
- **Các đơn vị tổng hợp bị ảnh hưởng**: VIMC.CS
- **Giá trị chênh lệch**: -12.230.901.183
- **Phân tích**: Phát hiện chênh lệch -12.230.901.183 tại đơn vị PHP.CS. Chênh lệch đã lan truyền lên các cấp tổng hợp: VIMC.CS.
- **Bằng chứng**:
  - Dòng 128:  PHP.CS | A: 1.683.786.854.721 | B: 1.696.017.755.904 | Lệch: -12.230.901.183
  - Dòng 122:  VIMC.CS | A: 3.716.588.476.461 | B: 3.728.819.377.644 | Lệch: -12.230.901.183
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sai lệch trong phân loại nợ vay ngắn hạn và dài hạn giữa BS và Thuyết minh vay nợ.
  - Thiếu khế ước vay hoặc khoản vay mới chưa được đưa vào thuyết minh chi tiết.
- **Hành động đề xuất**:
  - Yêu cầu đơn vị PHP.CS kiểm tra danh sách các khoản vay ngắn hạn và dài hạn trên Thuyết minh vay nợ và đối chiếu với số dư TK 341 trên BS.
- **Mức độ tin cậy**: **LOW**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: VIMC.HO
- **Các đơn vị tổng hợp bị ảnh hưởng**: VIMC.HO.CS
- **Giá trị chênh lệch**: 9.370.975.040
- **Phân tích**: Phát hiện chênh lệch 9.370.975.040 tại đơn vị VIMC.HO. Chênh lệch đã lan truyền lên các cấp tổng hợp: VIMC.HO.CS.
- **Bằng chứng**:
  - Dòng 31:  VIMC.HO.CS | A: 434.933.747.431 | B: 425.562.772.391 | Lệch: 9.370.975.040
  - Dòng 38:  VIMC.HO | A: 215.604.334.809 | B: 206.233.359.769 | Lệch: 9.370.975.040
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC.HO trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: SGN_PORT.CS
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 5.189.742.135
- **Phân tích**: Phát hiện chênh lệch 5.189.742.135 tại đơn vị SGN_PORT.CS.
- **Bằng chứng**:
  - Dòng 62:  SGN_PORT.CS | A: 514.303.036.250 | B: 509.113.294.115 | Lệch: 5.189.742.135
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SGN_PORT.CS trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **LOW**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: SGN_PORT.HO
- **Các đơn vị tổng hợp bị ảnh hưởng**: SGN_PORT.HO.CS
- **Giá trị chênh lệch**: 4.537.475.416
- **Phân tích**: Phát hiện chênh lệch 4.537.475.416 tại đơn vị SGN_PORT.HO. Chênh lệch đã lan truyền lên các cấp tổng hợp: SGN_PORT.HO.CS.
- **Bằng chứng**:
  - Dòng 63:  SGN_PORT.HO.CS | A: 482.461.764.676 | B: 477.924.289.260 | Lệch: 4.537.475.416
  - Dòng 64:  SGN_PORT.HO | A: 482.461.764.676 | B: 477.924.289.260 | Lệch: 4.537.475.416
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SGN_PORT.HO trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-001

- **Phép kiểm tra**: 1. BS Equation Check - TT99
- **Đơn vị nguồn có khả năng**: VNB
- **Các đơn vị tổng hợp bị ảnh hưởng**: VIMC.CS, VNB.CS
- **Giá trị chênh lệch**: 1.854.316.935
- **Phân tích**: Phát hiện chênh lệch 1.854.316.935 tại đơn vị VNB. Chênh lệch đã lan truyền lên các cấp tổng hợp: VIMC.CS, VNB.CS.
- **Bằng chứng**:
  - Dòng 15:  VNB.CS | A: 43.234.393.143 | B: 41.380.076.208 | Lệch: 1.854.316.935
  - Dòng 17:  VNB | A: 43.234.393.146 | B: 41.380.076.211 | Lệch: 1.854.316.935
  - Dòng 4:  VIMC.CS | A: 38.061.230.878.864 | B: 38.059.376.561.929 | Lệch: 1.854.316.935
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Bảng cân đối số phát sinh (Trial Balance) của đơn vị chưa cân.
  - Thiếu tài khoản trong ánh xạ (mapping) chỉ tiêu tài sản hoặc nguồn vốn.
  - Bút toán điều chỉnh hợp nhất chỉ được hạch toán ở một vế (Tài sản hoặc Nguồn vốn).
- **Hành động đề xuất**:
  - Yêu cầu đơn vị VNB kiểm tra Bảng cân đối số phát sinh (Trial Balance) xem đã cân hay chưa.
  - Rà soát lại danh mục tài khoản (Chart of Accounts) xem có tài khoản nào mới phát sinh chưa được ánh xạ lên Báo cáo tài chính.
  - Kiểm tra các bút toán điều chỉnh hoặc loại trừ hợp nhất tại đơn vị này.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: VINASHIP
- **Các đơn vị tổng hợp bị ảnh hưởng**: VINASHIP.CS
- **Giá trị chênh lệch**: 1.565.654.794
- **Phân tích**: Phát hiện chênh lệch 1.565.654.794 tại đơn vị VINASHIP. Chênh lệch đã lan truyền lên các cấp tổng hợp: VINASHIP.CS.
- **Bằng chứng**:
  - Dòng 51:  VINASHIP.CS | A: 166.140.339.116 | B: 164.574.684.322 | Lệch: 1.565.654.794
  - Dòng 53:  VINASHIP | A: 162.316.269.862 | B: 160.750.615.068 | Lệch: 1.565.654.794
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VINASHIP trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: PHP.CS
- **Các đơn vị tổng hợp bị ảnh hưởng**: ADJ@PHP.CS
- **Giá trị chênh lệch**: 1.191.575.253
- **Phân tích**: Phát hiện chênh lệch 1.191.575.253 tại đơn vị PHP.CS. Chênh lệch đã lan truyền lên các cấp tổng hợp: ADJ@PHP.CS.
- **Bằng chứng**:
  - Dòng 54:  PHP.CS | A: 589.407.561.517 | B: 588.215.986.264 | Lệch: 1.191.575.253
  - Dòng 60:  ADJ@PHP.CS | A: 1.191.575.253 | B: - | Lệch: 1.191.575.253
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị PHP.CS trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **LOW**

---

### ISSUE-015

- **Phép kiểm tra**: 15. Phải trả ngắn hạn khác (Không bao gồm KPCĐ, BHXH, BHYT, BHTN)   EA
- **Đơn vị nguồn có khả năng**: PHP + VNB
- **Các đơn vị tổng hợp bị ảnh hưởng**: PHP.CS, VIMC.CS, VNB.CS
- **Giá trị chênh lệch**: -1.066.438.709
- **Phân tích**: Phát hiện chênh lệch -1.066.438.709 tại đơn vị PHP + VNB. Chênh lệch này tại cấp tổng hợp được cấu thành từ các đơn vị thành viên: PHP (-982.438.709 - chiếm 92.12%), VNB (-84.000.000 - chiếm 7.88%).
- **Bằng chứng**:
  - Dòng 136:  VIMC.CS | A: 1.964.372.030.457 | B: 1.965.438.469.166 | Lệch: -1.066.438.709
  - Dòng 144:  PHP.CS | A: 267.969.132.992 | B: 268.951.571.701 | Lệch: -982.438.709
  - Dòng 150:  PHP | A: 87.638.868.867 | B: 88.621.307.576 | Lệch: -982.438.709
  - Dòng 153:  VNB.CS | A: 1.307.856.207 | B: 1.391.856.207 | Lệch: -84.000.000
  - Dòng 154:  VNB | A: 1.307.856.207 | B: 1.391.856.207 | Lệch: -84.000.000
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Thiếu tài khoản chi tiết công nợ phải trả trong bảng thuyết minh.
  - Sai lệch phân loại ngắn hạn/dài hạn giữa BS và Thuyết minh AP.
  - Giao dịch nội bộ chưa được đối chiếu và loại trừ đồng bộ.
- **Hành động đề xuất**:
  - Yêu cầu đơn vị PHP + VNB đối chiếu chi tiết danh sách tài khoản phải trả giữa Bảng cân đối và Thuyết minh AP.
  - Rà soát các khoản phải trả ngắn hạn khác để đảm bảo khớp số liệu thuyết minh.
- **Mức độ tin cậy**: **MEDIUM**

---

### ISSUE-021

- **Phép kiểm tra**: Phải thu khách hàng ngắn hạn  EA
- **Đơn vị nguồn có khả năng**: VNB
- **Các đơn vị tổng hợp bị ảnh hưởng**: VIMC.CS, VNB.CS
- **Giá trị chênh lệch**: -622.666.304
- **Phân tích**: Phát hiện chênh lệch -622.666.304 tại đơn vị VNB. Chênh lệch đã lan truyền lên các cấp tổng hợp: VIMC.CS, VNB.CS.
- **Bằng chứng**:
  - Dòng 104:  VNB.CS | A: 8.923.304.872 | B: 9.545.971.176 | Lệch: -622.666.304
  - Dòng 105:  VNB | A: 8.923.304.872 | B: 9.545.971.176 | Lệch: -622.666.304
  - Dòng 93:  VIMC.CS | A: 3.521.231.762.816 | B: 3.521.854.429.120 | Lệch: -622.666.304
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Thiếu tài khoản chi tiết công nợ phải thu trong bảng thuyết minh.
  - Sai lệch phân loại giữa Ngắn hạn và Dài hạn trên Thuyết minh so với BS.
  - Bút toán loại trừ công nợ nội bộ mới hạch toán ở một phía.
- **Hành động đề xuất**:
  - Yêu cầu đơn vị VNB đối chiếu chi tiết danh sách tài khoản phải thu giữa Bảng cân đối và Thuyết minh AR.
  - Kiểm tra việc phân loại ngắn hạn/dài hạn của các khoản phải thu.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: SAMSET
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 538.694.231
- **Phân tích**: Phát hiện chênh lệch 538.694.231 tại đơn vị SAMSET.
- **Bằng chứng**:
  - Dòng 66:  SAMSET | A: 4.305.868.068 | B: 3.767.173.837 | Lệch: 538.694.231
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SAMSET trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: VIMC.DV
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 528.942.892
- **Phân tích**: Phát hiện chênh lệch 528.942.892 tại đơn vị VIMC.DV.
- **Bằng chứng**:
  - Dòng 47:  VIMC.DV | A: 5.692.692.109 | B: 5.163.749.217 | Lệch: 528.942.892
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC.DV trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: VIMC_LINES.CS
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 527.184.973
- **Phân tích**: Phát hiện chênh lệch 527.184.973 tại đơn vị VIMC_LINES.CS.
- **Bằng chứng**:
  - Dòng 40:  VIMC_LINES.CS | A: 220.710.638.193 | B: 220.183.453.220 | Lệch: 527.184.973
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC_LINES.CS trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **LOW**

---

### ISSUE-017

- **Phép kiểm tra**: 17. Phải thu ngắn hạn khác  EA
- **Đơn vị nguồn có khả năng**: TTYT
- **Các đơn vị tổng hợp bị ảnh hưởng**: PHP.CS, VIMC.CS
- **Giá trị chênh lệch**: 379.601.930
- **Phân tích**: Phát hiện chênh lệch 379.601.930 tại đơn vị TTYT. Chênh lệch đã lan truyền lên các cấp tổng hợp: PHP.CS, VIMC.CS.
- **Bằng chứng**:
  - Dòng 177:  TTYT | A: 456.901.930 | B: 77.300.000 | Lệch: 379.601.930
  - Dòng 174:  PHP.CS | A: 307.369.780.300 | B: 306.990.178.370 | Lệch: 379.601.930
  - Dòng 166:  VIMC.CS | A: 1.455.161.921.874 | B: 1.454.782.319.944 | Lệch: 379.601.930
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Thiếu tài khoản chi tiết công nợ phải thu trong bảng thuyết minh.
  - Sai lệch phân loại giữa Ngắn hạn và Dài hạn trên Thuyết minh so với BS.
  - Bút toán loại trừ công nợ nội bộ mới hạch toán ở một phía.
- **Hành động đề xuất**:
  - Yêu cầu đơn vị TTYT đối chiếu chi tiết danh sách tài khoản phải thu giữa Bảng cân đối và Thuyết minh AR.
  - Kiểm tra việc phân loại ngắn hạn/dài hạn của các khoản phải thu.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: ADJ@VIMC.CS
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 183.032.189
- **Phân tích**: Phát hiện chênh lệch 183.032.189 tại đơn vị ADJ@VIMC.CS.
- **Bằng chứng**:
  - Dòng 78:  ADJ@VIMC.CS | A: 183.032.189 | B: - | Lệch: 183.032.189
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị ADJ@VIMC.CS trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **LOW**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: CCT
- **Các đơn vị tổng hợp bị ảnh hưởng**: CCT.CS
- **Giá trị chênh lệch**: 153.559.749
- **Phân tích**: Phát hiện chênh lệch 153.559.749 tại đơn vị CCT. Chênh lệch đã lan truyền lên các cấp tổng hợp: CCT.CS.
- **Bằng chứng**:
  - Dòng 73:  CCT.CS | A: 57.498.669.747 | B: 57.345.109.998 | Lệch: 153.559.749
  - Dòng 75:  CCT | A: 57.150.105.766 | B: 56.996.546.017 | Lệch: 153.559.749
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị CCT trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: SPL
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 95.532.877
- **Phân tích**: Phát hiện chênh lệch 95.532.877 tại đơn vị SPL.
- **Bằng chứng**:
  - Dòng 68:  SPL | A: 382.481.109 | B: 286.948.232 | Lệch: 95.532.877
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SPL trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: SP.TECSERCO
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 12.888.926
- **Phân tích**: Phát hiện chênh lệch 12.888.926 tại đơn vị SP.TECSERCO.
- **Bằng chứng**:
  - Dòng 67:  SP.TECSERCO | A: 6.618.637.202 | B: 6.605.748.276 | Lệch: 12.888.926
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SP.TECSERCO trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

### ISSUE-003

- **Phép kiểm tra**: 3. Cash/CF vs. Cash/BS
- **Đơn vị nguồn có khả năng**: SASTECO
- **Các đơn vị tổng hợp bị ảnh hưởng**: -
- **Giá trị chênh lệch**: 5.150.685
- **Phân tích**: Phát hiện chênh lệch 5.150.685 tại đơn vị SASTECO.
- **Bằng chứng**:
  - Dòng 69:  SASTECO | A: 12.548.788.149 | B: 12.543.637.464 | Lệch: 5.150.685
- **Nguyên nhân tiềm năng cần kiểm tra**:
  - Sơ đồ ánh xạ (mapping) tài khoản tiền không đồng nhất giữa Bảng cân đối kế toán và Lưu chuyển tiền tệ.
  - Phân loại sai tiền gửi có kỳ hạn (trên 3 tháng) vào chỉ tiêu tiền và tương đương tiền.
  - Chưa chạy cập nhật số dư cuối kỳ trên Báo cáo lưu chuyển tiền tệ.
- **Hành động đề xuất**:
  - Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SASTECO trên BS và CF.
  - Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.
  - Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ.
- **Mức độ tin cậy**: **HIGH**

---

## 6. Danh sách hành động theo đơn vị

| Đơn vị | Số vấn đề | Khoản mục cần kiểm tra | Giá trị chênh lệch | Ưu tiên | Hành động đề xuất |
|---|---:|---|---:|---|---|
| ADJ@VIMC.CS | 1 | 3. Cash/CF vs. Cash/BS | 183.032.189 | P2 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị ADJ@VIMC.CS trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| CCT | 1 | 3. Cash/CF vs. Cash/BS | 153.559.749 | P2 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị CCT trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| PHP | 1 | 15. Phải trả ngắn hạn khác (Không bao gồm KPCĐ, BHXH, BHYT, BHTN)   EA | -1.066.438.709 | P1 | Yêu cầu đơn vị PHP + VNB đối chiếu chi tiết danh sách tài khoản phải trả giữa Bảng cân đối và Thuyết minh AP.; Rà soát các khoản phải trả ngắn hạn khác để đảm bảo khớp số liệu thuyết minh. |
| PHP.CS | 2 | 14. Vay và nợ thuê tài chính dài hạn  EA | -12.230.901.183 | P1 | Yêu cầu đơn vị PHP.CS kiểm tra danh sách các khoản vay ngắn hạn và dài hạn trên Thuyết minh vay nợ và đối chiếu với số dư TK 341 trên BS. |
|  |  | 3. Cash/CF vs. Cash/BS | 1.191.575.253 | P1 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị PHP.CS trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| SAMSET | 1 | 3. Cash/CF vs. Cash/BS | 538.694.231 | P2 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SAMSET trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| SASTECO | 1 | 3. Cash/CF vs. Cash/BS | 5.150.685 | P3 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SASTECO trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| SGN_PORT.CS | 1 | 3. Cash/CF vs. Cash/BS | 5.189.742.135 | P1 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SGN_PORT.CS trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| SGN_PORT.HO | 1 | 3. Cash/CF vs. Cash/BS | 4.537.475.416 | P1 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SGN_PORT.HO trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| SP.TECSERCO | 1 | 3. Cash/CF vs. Cash/BS | 12.888.926 | P3 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SP.TECSERCO trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| SPL | 1 | 3. Cash/CF vs. Cash/BS | 95.532.877 | P2 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị SPL trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| TTYT | 1 | 17. Phải thu ngắn hạn khác  EA | 379.601.930 | P2 | Yêu cầu đơn vị TTYT đối chiếu chi tiết danh sách tài khoản phải thu giữa Bảng cân đối và Thuyết minh AR.; Kiểm tra việc phân loại ngắn hạn/dài hạn của các khoản phải thu. |
| VIMC.CS | 1 | 3. Cash/CF vs. Cash/BS | 18.181.724.133 | P1 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC.CS trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| VIMC.DV | 1 | 3. Cash/CF vs. Cash/BS | 528.942.892 | P2 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC.DV trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| VIMC.HO | 2 | 3. Cash/CF vs. Cash/BS | 9.370.975.040 | P1 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC.HO trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
|  |  | 5. Số dư TK Chi phí trung gian phải = 0 | 157.123.359.457 | P1 | Yêu cầu đơn vị VIMC.HO + VLC rà soát số dư các tài khoản đầu 62x (621, 622, 623, 627) và thực hiện kết chuyển đầy đủ.; Kiểm tra nhật ký chung xem có bút toán nào hạch toán sai tài khoản đối ứng sau khi khóa sổ. |
| VIMC_LINES.CS | 1 | 3. Cash/CF vs. Cash/BS | 527.184.973 | P2 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VIMC_LINES.CS trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| VINASHIP | 1 | 3. Cash/CF vs. Cash/BS | 1.565.654.794 | P1 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VINASHIP trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| VLC | 1 | 5. Số dư TK Chi phí trung gian phải = 0 | 157.123.359.457 | P1 | Yêu cầu đơn vị VIMC.HO + VLC rà soát số dư các tài khoản đầu 62x (621, 622, 623, 627) và thực hiện kết chuyển đầy đủ.; Kiểm tra nhật ký chung xem có bút toán nào hạch toán sai tài khoản đối ứng sau khi khóa sổ. |
| VMD | 1 | 3. Cash/CF vs. Cash/BS | -1.757.919 | P3 | Rà soát bảng mapping chỉ tiêu Tiền & tương đương tiền của đơn vị VMD trên BS và CF.; Kiểm tra lại việc phân loại các khoản đầu tư ngắn hạn/tiền gửi kỳ hạn của đơn vị.; Cập nhật công thức và chạy lại báo cáo lưu chuyển tiền tệ. |
| VNB | 3 | 1. BS Equation Check - TT99 | 1.854.316.935 | P1 | Yêu cầu đơn vị VNB kiểm tra Bảng cân đối số phát sinh (Trial Balance) xem đã cân hay chưa.; Rà soát lại danh mục tài khoản (Chart of Accounts) xem có tài khoản nào mới phát sinh chưa được ánh xạ lên Báo cáo tài chính.; Kiểm tra các bút toán điều chỉnh hoặc loại trừ hợp nhất tại đơn vị này. |
|  |  | 15. Phải trả ngắn hạn khác (Không bao gồm KPCĐ, BHXH, BHYT, BHTN)   EA | -1.066.438.709 | P1 | Yêu cầu đơn vị PHP + VNB đối chiếu chi tiết danh sách tài khoản phải trả giữa Bảng cân đối và Thuyết minh AP.; Rà soát các khoản phải trả ngắn hạn khác để đảm bảo khớp số liệu thuyết minh. |
|  |  | Phải thu khách hàng ngắn hạn  EA | -622.666.304 | P2 | Yêu cầu đơn vị VNB đối chiếu chi tiết danh sách tài khoản phải thu giữa Bảng cân đối và Thuyết minh AR.; Kiểm tra việc phân loại ngắn hạn/dài hạn của các khoản phải thu. |

## 7. Cảnh báo chất lượng dữ liệu

- **[NO_DATA_FOR_CONTROL]** (2. PBT/CF vs. PBT/PnL): Phép kiểm tra '2. PBT/CF vs. PBT/PnL' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (4. BS Open Equation Check): Phép kiểm tra '4. BS Open Equation Check' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (8. Phải trả người bán ngắn hạn  EA): Phép kiểm tra '8. Phải trả người bán ngắn hạn  EA' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (9. Người mua trả tiền trước ngắn hạn  EA): Phép kiểm tra '9. Người mua trả tiền trước ngắn hạn  EA' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (10. Trả trước cho nhà cung cấp ngắn hạn  EA): Phép kiểm tra '10. Trả trước cho nhà cung cấp ngắn hạn  EA' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (11. Phải thu về cho vay ngắn hạn  EA): Phép kiểm tra '11. Phải thu về cho vay ngắn hạn  EA' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (12. Phải thu về cho vay dài hạn  EA): Phép kiểm tra '12. Phải thu về cho vay dài hạn  EA' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (13. Vay và nợ thuê tài chính ngắn hạn  EA): Phép kiểm tra '13. Vay và nợ thuê tài chính ngắn hạn  EA' được phát hiện trong file nhưng không có dữ liệu.
- **[NO_DATA_FOR_CONTROL]** (16. Phải trả dài hạn khác  EA): Phép kiểm tra '16. Phải trả dài hạn khác  EA' được phát hiện trong file nhưng không có dữ liệu.

## 8. Giới hạn phân tích

> [!NOTE]
> Báo cáo này được lập hoàn toàn dựa trên thuật toán phân tích số liệu tĩnh từ file Excel kiểm tra chéo và các heuristics về cấu trúc đơn vị trong tập đoàn.
> - Các kết luận về "Đơn vị nguồn phát sinh" mang tính đề xuất hỗ trợ điều phối rà soát, không thay thế cho việc đối chiếu chứng từ trực tiếp.
> - Xếp hạng ưu tiên (P1, P2, P3) nhằm mục đích định hướng tập trung nguồn lực xử lý, không phản ánh tính trọng yếu kiểm toán hoặc trọng yếu lập Báo cáo tài chính.
> - Giả thuyết nguyên nhân là các tình huống kỹ thuật kế toán phổ biến cần kiểm tra, không phải là kết luận chắc chắn.
