---
name: reconcile-bs-ar-ap-detail
description: Đối chiếu số dư công nợ trên Bảng cân đối kế toán (BS) với dữ liệu chi tiết AR/AP theo tài khoản và từng đối tượng, xác định chênh lệch đầu kỳ/cuối kỳ, giải thích các cấu phần tạo nên chênh lệch tổng và xuất báo cáo Excel có thể kiểm tra lại. Sử dụng khi người dùng cung cấp file Excel và yêu cầu tìm chênh lệch BS với AR, AP, Note/thuyết minh công nợ, sổ chi tiết phải thu/phải trả hoặc cần phân rã chênh lệch theo tài khoản, mã số thuế và đối tượng công nợ.
---

# Đối chiếu BS với chi tiết AR/AP

## Mục tiêu

Đọc một file Excel chứa dữ liệu BS và dữ liệu chi tiết AR/AP, lập cầu nối:

`Chênh lệch tổng → Chênh lệch theo tài khoản → Cấu phần theo đối tượng`

Xuất duy nhất một file Excel mới, không sửa hoặc ghi đè file nguồn.

## Nguyên tắc bắt buộc

1. Kiểm tra file Excel đầu vào tồn tại thực tế trước khi phân tích. Nếu thiếu file, dừng và yêu cầu người dùng cung cấp lại; không dùng JSON, CSV hay kết quả cũ để thay thế.
2. Đọc và tuân thủ skill `spreadsheets` trước khi thao tác với workbook. Sử dụng `@oai/artifact-tool` để đọc, tạo, định dạng, kiểm tra và xuất `.xlsx`.
3. Giữ nguyên file nguồn. Lưu kết quả vào thư mục `Output` phù hợp với quy trình hoặc dự án; nếu chưa có ngữ cảnh dự án, dùng `Output/AR_AP_BS_Reconciliation/`.
4. Dùng quy ước chênh lệch thống nhất:

   `Chênh lệch = Giá trị BS - Giá trị chi tiết AR/AP`

5. Tách riêng đầu kỳ và cuối kỳ. Không cộng số đầu kỳ với số cuối kỳ.
6. Không tự đặt ngưỡng trọng yếu. Mặc định báo cáo mọi chênh lệch khác 0; chỉ dùng `tolerance` hoặc `materiality` khi người dùng cung cấp.
7. Không khẳng định nguyên nhân kế toán chắc chắn khi chỉ có số dư. Ghi là “nguyên nhân tiềm năng cần kiểm tra”.

## Đầu vào

### Bắt buộc

- Một file `.xlsx`.
- Ít nhất một vùng dữ liệu BS và một vùng dữ liệu chi tiết AR/AP trong cùng workbook.

### Tùy chọn

- Tên sheet hoặc ánh xạ cột do người dùng cung cấp.
- `tolerance`: ngưỡng sai số kỹ thuật, mặc định `0`.
- `materiality`: ngưỡng trọng yếu trình bày, không tự suy đoán.
- Thư mục hoặc tên file đầu ra.

## Khảo sát cấu trúc động

Không hardcode tên sheet, vị trí cột hoặc số dòng từ file mẫu.

### Chuẩn hóa để dò cột

- Chuẩn hóa Unicode, loại khoảng trắng đầu/cuối và khoảng trắng không ngắt.
- So khớp tiêu đề không phân biệt hoa thường và dấu tiếng Việt, nhưng giữ nguyên văn bản gốc khi xuất báo cáo.
- Giữ mã công ty, tài khoản, MST và mã đối tượng dưới dạng text để không mất số 0 đầu.

### Nhận diện bảng chi tiết AR/AP

Ưu tiên sheet có nhiều nhóm tiêu đề sau:

- Tài khoản: `Tài khoản Tập đoàn`; nếu thiếu, dùng `Tài khoản`.
- Đối tượng: `MST Đ.Tượng Đại diện`, `MST Đối tượng`, `Tên Đ.Tượng Đại diện`, `Tên Đối tượng`.
- Phân vùng: `Mã Công ty`, `Kỳ báo cáo`, `Loại dữ liệu`, `Nguồn dữ liệu`, `Nhóm Đ.Tượng`.
- Giá trị ưu tiên theo thứ tự:
  1. Số dư quy đổi VND.
  2. Số dư theo tiền tệ báo cáo nếu toàn bộ phân vùng cùng một loại tiền.
  3. Số dư nguyên tệ chỉ khi không có lựa chọn tốt hơn và phải ghi rõ đơn vị.

Nhận diện riêng cột đầu kỳ và cuối kỳ. Với file có tiêu đề sai chính tả như `Số Cuối đầu (quy đổi VND)`, xác định ý nghĩa bằng vị trí trong nhóm cột, dữ liệu lân cận và phép đối chiếu; ghi lại ánh xạ đã dùng trong sheet `Summary`.

### Nhận diện bảng BS

Ưu tiên sheet có:

- Cột tên chỉ tiêu hoặc tên tài khoản.
- Cột mã chỉ tiêu/tài khoản.
- Một hoặc nhiều cột số dư.

Phân biệt dòng tổng chỉ tiêu BS với dòng tài khoản cấu thành bằng kết hợp:

- Mức thụt đầu dòng hoặc khoảng trắng không ngắt trong tên.
- Một dòng không thụt theo sau bởi các dòng thụt.
- Giá trị dòng tổng bằng tổng các dòng cấu thành trong cùng khối, trong giới hạn `tolerance`.

Không đưa đồng thời dòng tổng và các dòng cấu thành vào phép cộng vì sẽ gây cộng trùng.

Nếu cột BS không có tiêu đề đầu kỳ/cuối kỳ, thử ánh xạ từng cột với các cột đầu kỳ/cuối kỳ của chi tiết và chọn ánh xạ có tổng trị tuyệt đối chênh lệch nhỏ nhất trên các tài khoản khớp. Chỉ chấp nhận ánh xạ khi bằng chứng rõ ràng; nếu không, ghi `AMBIGUOUS_PERIOD_MAPPING` và yêu cầu người dùng xác nhận.

## Phân vùng dữ liệu

Tách độc lập theo:

`Mã công ty × Kỳ báo cáo × Loại dữ liệu AR/AP × Loại tiền`

Không gộp các công ty, kỳ, AR/AP hoặc loại tiền khác nhau. Nếu workbook có nhiều phân vùng, lập báo cáo cho từng phân vùng và một tổng hợp chung chỉ khi các phân vùng dùng cùng đơn vị tiền.

## Chuẩn hóa dấu

1. Dùng dấu số đã có trong dữ liệu làm mặc định.
2. Với BS trình bày AP dưới dạng số dương nhưng chi tiết AP lưu dấu ngược, chỉ áp dụng hệ số dấu `-1` cho toàn bộ phân vùng AP khi:
   - metadata hoặc quy ước file xác nhận; hoặc
   - việc đảo dấu cải thiện rõ rệt đối chiếu trên nhiều tài khoản khớp.
3. Không đảo dấu từng dòng để ép khớp.
4. Ghi `Sign factor` và căn cứ chọn dấu trong `Summary`.

## Tính đối chiếu

### Cấp đối tượng

Gộp chi tiết theo:

`Công ty + Kỳ + AR/AP + Tài khoản chuẩn + MST/Mã đối tượng + Tên đối tượng`

Tính riêng:

- `Chi tiết đầu kỳ`
- `Chi tiết cuối kỳ`

Không tự loại dòng trùng. Gắn cờ `POSSIBLE_DUPLICATE_DETAIL` khi các trường khóa và toàn bộ số tiền giống nhau.

### Cấp tài khoản

Với mỗi tài khoản:

```text
Chi tiết tài khoản = Tổng số dư của các đối tượng thuộc tài khoản
Chênh lệch tài khoản = BS tài khoản - Chi tiết tài khoản
```

Ưu tiên khớp tài khoản chính xác sau chuẩn hóa. Không tự cộng tài khoản cha/con để ép khớp. Nếu chỉ thấy quan hệ tiền tố, gắn cờ `POSSIBLE_PARENT_LEAF_MAPPING` và trình bày phép thử ở `Exceptions`.

Phân loại:

- `MATCHED`: trị tuyệt đối chênh lệch không vượt `tolerance`.
- `BS_ONLY`: có số dư BS nhưng không có chi tiết.
- `DETAIL_ONLY`: có chi tiết nhưng không có dòng BS tương ứng.
- `BOTH_DIFFER`: cả hai bên có số liệu nhưng không khớp.
- `SIGN_OR_CLASSIFICATION_REVIEW`: có dấu hiệu sai dấu hoặc nhầm AR/AP.

### Cấp tổng

```text
Tổng BS = Tổng các tài khoản cấu thành, không gồm dòng tổng lặp
Tổng chi tiết = Tổng các đối tượng
Chênh lệch tổng = Tổng BS - Tổng chi tiết
```

Đối chiếu thêm dòng tổng chỉ tiêu BS với tổng các tài khoản cấu thành. Nếu không khớp, ghi `BS_COMPONENTS_DO_NOT_TIE`.

## Cầu nối cấu phần

Tạo cầu nối đầy đủ để tổng các cấu phần đúng bằng chênh lệch:

- Mỗi số dư BS của tài khoản là một cấu phần dương.
- Mỗi số dư chi tiết của đối tượng là một cấu phần âm sau khi áp dụng `Sign factor`.
- Tổng cấu phần của tài khoản bằng `BS - Chi tiết`.
- Tổng mọi cấu phần bằng chênh lệch tổng.

Trình bày riêng đầu kỳ và cuối kỳ. Sắp xếp tài khoản theo `|Chênh lệch|` giảm dần; trong mỗi tài khoản, sắp xếp đối tượng theo `|Số dư chi tiết|` giảm dần.

Đối với tài khoản có cả BS và chi tiết nhưng chênh lệch, mô tả chính xác rằng BS là số kiểm soát cấp tài khoản còn danh sách đối tượng là cấu phần phía chi tiết; không gán chênh lệch cho một đối tượng cụ thể nếu không có dữ liệu BS theo đối tượng.

## File Excel đầu ra

Đặt tên:

`AR_AP_vs_BS_Reconciliation_<company>_<period>_<YYYYMMDD-HHMMSS>.xlsx`

Tạo tối thiểu các sheet:

1. `Summary`
   - File nguồn, thời điểm chạy, công ty, kỳ, AR/AP, loại tiền.
   - Ánh xạ sheet/cột, `Sign factor`, `tolerance`, `materiality`.
   - Tổng BS, tổng chi tiết, chênh lệch đầu kỳ/cuối kỳ.
   - Trạng thái `PASS/FAIL`.
   - Top tài khoản tạo chênh lệch.
2. `Account_Recon`
   - Công ty, kỳ, AR/AP, tài khoản, tên tài khoản.
   - BS đầu kỳ, chi tiết đầu kỳ, chênh lệch đầu kỳ.
   - BS cuối kỳ, chi tiết cuối kỳ, chênh lệch cuối kỳ.
   - Trị tuyệt đối chênh lệch, trạng thái và ghi chú.
3. `Object_Components`
   - Tài khoản, MST/mã đối tượng, tên đối tượng, nhóm đối tượng.
   - Số dư đầu kỳ/cuối kỳ và cấu phần mang dấu âm của phía chi tiết.
4. `Variance_Bridge`
   - Các dòng `BS balance` và `AR/AP object detail`.
   - Giá trị cấu phần, lũy kế và tài khoản liên quan.
   - Công thức phải chứng minh tổng cầu nối bằng chênh lệch.
5. `Exceptions`
   - Tài khoản chỉ có BS, chỉ có chi tiết, nghi cha/con, nghi trùng, thiếu mã đối tượng, ánh xạ kỳ hoặc dấu chưa chắc chắn.
6. `BS_Normalized`
   - Ảnh chụp dữ liệu BS đã chuẩn hóa và cờ dòng tổng/dòng cấu thành.
7. `AR_AP_Normalized`
   - Các trường khóa và số tiền đã chuẩn hóa từ dữ liệu chi tiết.
8. `Checks`
   - `MODEL STATUS: PASS/FAIL`.
   - Kiểm tra dòng tổng BS, tổng chi tiết, tổng chênh lệch và tổng cầu nối.

Giữ các phép tính dẫn xuất bằng công thức Excel để người dùng kiểm tra lại. Định dạng số tài chính rõ ràng, đóng băng tiêu đề, bật filter, tô nổi chênh lệch và không dùng merged cells trong vùng tính.

## Kiểm soát chất lượng

Chỉ hoàn thành khi:

1. Tổng chi tiết cấp đối tượng khớp tổng chi tiết cấp tài khoản.
2. Tổng chênh lệch cấp tài khoản khớp chênh lệch tổng.
3. Tổng `Variance_Bridge` khớp chênh lệch tổng cho cả đầu kỳ và cuối kỳ.
4. Dòng tổng BS khớp tổng các tài khoản cấu thành hoặc đã có ngoại lệ rõ ràng.
5. Không có lỗi công thức `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`.
6. Đã render và kiểm tra trực quan tất cả các sheet đầu ra.
7. File `.xlsx` được lưu trong `Output`, không ghi đè file nguồn.

## Mốc kiểm thử từ file mẫu

Không hardcode các giá trị này; chỉ dùng để kiểm tra skill với file `Tìm chênh lệch AR AP vs Note.xlsx`:

- Đầu kỳ: BS `656,505,751`; chi tiết `368,509,469`; chênh lệch `287,996,282`.
- Cuối kỳ: BS `2,284,417,382`; chi tiết `2,276,241,100`; chênh lệch `8,176,282`.
- Cầu nối cuối kỳ:
  - TK `1388116`: `+287,996,282` do có BS nhưng không có chi tiết.
  - TK `138814`: `-279,820,000` do BS `1,697,122,000` và chi tiết đối tượng `KHÔNG XÁC ĐỊNH` là `1,976,942,000`.
  - Tổng: `287,996,282 - 279,820,000 = 8,176,282`.

Nếu kết quả kiểm thử không khớp các mốc trên, kiểm tra lại việc loại dòng tổng BS, ánh xạ đầu kỳ/cuối kỳ và cột số dư quy đổi VND.
