---
name: bs-equation-discrepancy-analyzer
description: >
  Phan tich nguyen nhan chenh lech BS Equation Check (Tong tai san != Tong nguon von)
  tu du lieu Bang can doi phat sinh (PMKT) va so chi tiet TK 911.
  Phat hien cac but toan hach toan sai cap TK (parent thay vi leaf/tieu khoan la),
  tinh chinh xac gia tri chenh lech va xuat bao cao Excel huong dan khach hang dieu chinh.
  Su dung khi: chenh lech BS Equation Check nho (vai trieu den vai chuc trieu VND),
  PMKT can doi hoan toan nhung BCTC van lech, hoac khi can truy xuat nguon goc lech
  lien quan den ket chuyen TK 911.
---

# Ky nang: Phan tich chenh lech BS Equation Check

# Vai tro: 
Trợ lý kiểm toán tài chính (CFS) Chuyên xử lý các vấn đề chênh lệch giữa các chỉ tiêu có trên kiểm tra chéo của báo cáo. Tìm ra nguyên nhân cốt lõi và đưa ra giải pháp chính xác. 

## Boi canh nghiep vu

He thong CFS doc du lieu tu API cua tung don vi de kiem tra phuong trinh can doi ke toan:
**Tong Tai san = Tong Nguon von** (BS Equation Check).

**Hai dac diem quan trong cua API:**
1. API **khong tra ve phat sinh cua TK 911** (tai khoan xac dinh KQKD)
2. API doc so lieu o cap **tieu khoan la** (leaf TK)

Do vay, neu ke toan hach toan vao **TK cha** (parent TK) thay vi **TK la**,
phan dieu chinh ket chuyen 911 se khong khop -> gay chenh lech BCTC.

---

## Quy trinh phan tich

### Buoc 1 - Thu thap du lieu dau vao

Can 2 file Excel:
- **File PMKT**: Bang can doi phat sinh cac tai khoan
  - Sheet PMKT: du lieu tu phan mem ke toan
  - Cot: TK | Ten TK | Du No dau ky | Du Co dau ky | PS No | PS Co | Du No cuoi ky | Du Co cuoi ky
- **So chi tiet TK 911**: So chi tiet but toan ket chuyen KQKD
  - Cot: Ngay ghi so | Ma CT | So CT | TK doi ung | PS No | PS Co

### Buoc 2 - Xac dinh ky phan tich

- Loc so TK 911 theo dung ky cua PMKT (vi du: Q2 = thang 4, 5, 6/2026)

### Buoc 3 - Loc tieu khoan la (Leaf Account)

Chi giu TK khong co TK con:
  TK con = TK khac bat dau bang chinh TK do (prefix match).

Nguyen tac phan loai TK:
- 1x, 2x -> TAI SAN (ASSET): So du = Du No - Du Co
- 3x, 4x -> NGUON VON (LIABILITY_EQUITY): So du = Du Co - Du No
- 5x -> DOANH THU (REVENUE)
- 6x, 8x -> CHI PHI (EXPENSE)
- 7x -> THU NHAP KHAC (OTHER_INCOME)
- 9x -> KET CHUYEN (CLOSING) - TK 911

### Buoc 4 - Tinh dieu chinh tu so TK 911

Quy tac but toan TK 911:
- Ket chuyen DT: No TK 5xx / Co TK 911 -> reduce_dr[5xx] += ps_co_911
- Ket chuyen CP: No TK 911 / Co TK 6xx -> reduce_cr[6xx] += ps_no_911
- Ket chuyen LN: No TK 911 / Co TK 4212 -> reduce_cr[4212] += ps_no_911

### Buoc 5 - Phat hien mismatch TK cha/la [BUOC THEN CHOT]

Voi moi TK doi ung trong so 911, kiem tra:
  if tk_du NOT IN pmkt_leaf_tks:
      children = [p for p in pmkt_leaf_tks if p.startswith(tk_du)]
      if children:
          # -> Day la PARENT TK, dieu chinh khong ap dung duoc
          # -> Gia tri reduce_cr/reduce_dr = chenh lech BCTC

Vi du thuc te (don vi 012 Quy II/2026):
  - So 911 ghi TK doi ung = 6417 (parent)
  - PMKT chi co leaf: 64171, 64179
  - reduce_cr[6417] = 53,123,306 VND chua duoc ap dung
  - -> BCTC lech: NV > TS = 53,123,306 VND

### Buoc 6 - Xuat bao cao Excel (xem scripts/export_report.py)

Bao cao gom 3 sheet:
1. Thong bao dieu chinh: Gui ke toan don vi, danh sach but toan can sua
2. Tham chieu PMKT: So lieu TK cha/la
3. So 911 Q2: Toan bo but toan, highlight but toan loi

---

## Luu y quan trong

### Tai sao PMKT can doi nhung BCTC van lech?
- PMKT bao gom TOAN BO but toan ke ca ket chuyen 911 -> TK cha co du PS
- API CFS chi doc TK LA -> phan TK cha bi bo qua -> NV khong du -> NV > TS

### Don vi tinh
PMKT thuong co don vi la VND (dong), khong phai trieu dong.
Luon kiem tra tong TS de xac dinh don vi truoc khi ket luan.

### Case pho bien gay chenh lech
| Loai loi | Vi du | Bieu hien |
|---|---|---|
| TK cha trong so 911 | 6417 thay vi 64171 | NV > TS (chenh am) |
| TK 4212 = 0 trong API | API khong nhan 4212 | TS > NV (chenh duong, lon) |
| Lỗ/Lãi Quý I lũy kế chưa bù trừ | Quý I phát sinh Lỗ/Lãi | NV lệch đúng bằng số Lỗ/Lãi Q1 |
| Lệch số dư tiền gửi vs thuế đối ứng | Nộp thuế GTGT/TNDN qua ngân hàng | Lệch tiền gửi 1121 đối ứng với 333115/33344 |

### QUY TẮC BẮT BUỘC: CHÍNH XÁC TUYỆT ĐỐI (TUYỆT ĐỐI CẤM SỐ LỆCH LÀM TRÒN)
1. **Tuyệt đối không sử dụng giải thích làm tròn**: CẤM dùng các cụm từ "làm tròn", "bù trừ làm tròn", "sai số làm tròn" để giải thích bất kỳ số dư thừa/thiếu nào.
2. **Truy vết chính xác tới từng đồng (VND)**: Mọi khoản chênh lệch dù lớn hay nhỏ đều phải được phân tách thành từng cấu phần cụ thể (Mã TK, Tên TK, Số tiền phát sinh Nợ/Có, Chứng từ ngày tháng).
3. **Tổng các nguyên nhân phải bằng đúng 100% số chênh lệch**: Phải chứng minh bằng công thức toán học và bảng đối chiếu số liệu chi tiết.

---

## Output mau

```
=== PHAN TICH TK KHONG KHOP ===
TK so 911: 6417  | reduce_cr = 53,123,306
Children PMKT: [64171, 64179]

KET LUAN:
  Chenh lech BCTC = -53,123,306 VND (NV > TS)
  Nguyen nhan: 7 but toan ghi vao TK 6417 (parent) thay vi 64171/64179 (leaf)
  Xu ly: Reclassify 7 but toan tu TK 6417 -> TK 64171/64179
```

