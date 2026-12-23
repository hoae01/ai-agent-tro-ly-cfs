o

# Quy tắc chung cho AI Agent - Trợ lý CFS (Workspace Rules)

Tệp này ghi nhận các quy tắc hành vi và hướng dẫn nghiệp vụ dành riêng cho AI Agent khi vận hành các công việc phân tích, đối soát báo cáo tài chính tại dự án CFS này.

## 1. Quy tắc nhắc nhở và kiểm tra Dữ liệu đầu vào (Quan trọng nhất)

- **Chủ động nhắc nhở người dùng**: Khi nhận được yêu cầu chạy phân tích hoặc tạo báo cáo (đối soát nội bộ hàng ngày hay kiểm tra chéo báo cáo tài chính), Agent **phải luôn luôn chủ động nhắc nhở người dùng** cung cấp/kiểm tra đầy đủ các tệp Excel dữ liệu đầu vào trong thư mục `Input` tương ứng của từng dự án trước khi thực hiện.
- **Ràng buộc kiểm tra sự tồn tại**:
  - Không được tự ý chạy phân tích hoặc tạo báo cáo HTML/Excel dựa trên các tệp dữ liệu phân tích JSON cũ nếu thiếu file Excel đầu vào mới.
  - Phải kiểm tra sự tồn tại thực tế của các file Excel đầu vào (ví dụ: `Project/[Project]/Input/cross-check.xlsx`, `Project/[Project]/Input/inter-ar-ap.xlsx`...) trước khi chạy các đoạn script sinh báo cáo. Nếu thiếu, in ra thông báo bỏ qua (SKIP) dự án đó và phản hồi cho người dùng.

## 2. Tiêu chuẩn báo cáo HTML gộp duy nhất

- **Báo cáo Cross-check (Kiểm tra chéo)**:
  - Sinh ra tệp HTML duy nhất chứa 3 phần độc lập, ngang cấp:
    - **Phần 1: Tin nhắn gửi Tập đoàn**: Tin nhắn cực kỳ ngắn gọn dùng để copy nhanh, có thưa gửi, chỉ ra 5 đơn vị trọng điểm có nhiều chênh lệch nhất (dạng text không chứa thẻ HTML dư thừa) để tập trung xử lý, có link tài liệu hướng dẫn cụ thể và có phần điền thời hạn trống. Không chứa các box khuyến nghị hành động chung của các nhóm kiểm tra.
    - **Phần 2: Báo cáo chi tiết các đơn vị**: Bảng tóm tắt chỉ số chung và các bảng đối chiếu chi tiết theo 6 nhóm kiểm tra chéo, dòng dữ liệu chênh lệch sắp xếp giảm dần và highlight top 5 đơn vị lệch lớn nhất. Box khuyến nghị chung hiển thị dưới chân mỗi bảng. Bắt buộc tích hợp nút **Xuất Excel Chi Tiết (Phần 2)** (tải xuống tệp CSV mã hóa UTF-8 BOM `\uFEFF`) để xuất toàn bộ các dòng giao dịch chênh lệch chi tiết của cả 6 nhóm.
    - **Phần 3: Thống kê đơn vị lệch tại nhiều phép kiểm tra nhất**: Liệt kê toàn bộ các đơn vị có lệch, sắp xếp giảm dần theo số nhóm chênh lệch bị lệch (mẫu số của tỉ số nhóm lệch là mẫu số động dựa trên tổng số nhóm thực tế xuất hiện trong dự án), highlight các đơn vị lệch từ 2 nhóm trở lên. Bỏ qua các phép kiểm tra thuộc nhóm Khác. Phải tích hợp nút **Xuất Excel** (hộp thoại tải xuống tệp CSV mã hóa UTF-8 có BOM `\uFEFF`) để người dùng dễ dàng lưu và thao tác trên file.
- **Báo cáo Đối soát nội bộ**:
  - Sinh ra tệp HTML duy nhất gồm các phần Zalo/Viber và chi tiết đối chiếu tương tự, có highlight top 5 đơn vị phát sinh nhiều giao dịch lệch nhất.

## 3. Quy chuẩn Thiết kế Giao diện Báo cáo HTML (Chống lỗi hiển thị)

- **Độ rộng responsive và chống đè chữ**:
  - Đối với các bảng hiển thị nằm ngang (như Unmatched, Unbooked, Invalid), luôn sử dụng các tiêu đề cột cực kỳ ngắn gọn như: `Đơn vị`, `Số GD`, `Giá trị` (thay vì `Mã đơn vị`, `Số lượng GD`, `Giá trị GD`).
  - Thiết lập độ rộng cột con cụ thể bằng tỷ lệ phần trăm (ví dụ: `width: 38%`, `width: 24%`, `width: 38%`) và khoảng đệm `padding` rõ ràng giữa các cột cha (tối thiểu `12px`) để tránh tràn và đè chữ lên nhau.
- **Ngăn chặn lỗi ngắt dòng và rơi chữ icon**:
  - Đối với các tên đơn vị có gắn icon đằng trước (như ⭐), bắt buộc phải sử dụng thuộc tính `white-space: nowrap` for ô dữ liệu `<td>` và liên kết icon với chữ bằng khoảng trắng không ngắt `&nbsp;` (ví dụ: `⭐&nbsp;Hanoia_HO`). Tuyệt đối không dùng khoảng trắng thường vì sẽ làm rơi icon xuống dòng dưới so với tên đơn vị trên màn hình hẹp.
- **Đồng nhất Font chữ**:
  - Toàn bộ nội dung báo cáo HTML phải dùng font chữ đồng bộ, chuyên nghiệp (ví dụ: `Arial, sans-serif`).
  - Tuyệt đối không dùng thẻ `<code>` mặc định để hiển thị các chỉ tiêu/tên nhóm chênh lệch vì nó gây đổi font sang monospace lệch tông. Hãy sử dụng thẻ `<span>` được định dạng `font-family: Arial, sans-serif` dạng badge tag để hiển thị đẹp mắt và đồng bộ.
- **Định dạng số tài chính và Chống lỗi ngày tháng trong Excel Export (Bắt buộc)**:
  - **Phân cách số**: Toàn bộ số liệu tài chính trong báo cáo và tệp Excel phải sử dụng dấu phẩy `,` làm dấu phân cách phần nghìn và dấu chấm `.` làm dấu phân cách thập phân (ví dụ: `1,234,567.89`). Tuyệt đối không chuyển dấu phẩy sang dấu chấm.
  - **Chống lỗi tự đổi thành ngày tháng (Date Auto-conversion)**: Tất cả các ô hiển thị tỷ số (như `2/41`, `39/41`, `0/41`), mã đơn vị, STT và mã số trong báo cáo HTML cũng như khi xuất tệp Excel bắt buộc phải có thuộc tính CSS `mso-number-format:'\@';` để ngăn Microsoft Excel tự động biến đổi thành ngày tháng (như `Feb-41`, `Mar-41` hoặc `1/2/1941`).
- **Chống lỗi nhảy dòng liên tục khi sao chép tin nhắn (Clipboard Copy Sanitization)**: Khung tin nhắn gửi Tập đoàn ở Phần 1 bắt buộc phải lưu text thuần chuẩn vào thuộc tính `data-raw-msg` (mã hóa ký tự xuống dòng bằng `&#10;`) và hàm JS `copyMessage()` phải chuẩn hóa các dòng, chuyển `\r\n` thành `\n` và giới hạn tối đa 1 dòng trống giữa các đoạn văn bản. Tuyệt đối không để xảy ra hiện tượng nhảy nhiều dòng trống liên tiếp (`\n\n\n+`) khi người dùng sao chép và dán vào Zalo/Teams/Viber.

## 4. Quy chuẩn Nghiệp vụ và Phân loại Báo cáo

- **Phần loại 6 nhóm kiểm tra chéo (Bắt buộc)**:

  - Báo cáo kiểm tra chéo phải được phân chia chính xác thành 6 nhóm sau (không sử dụng nhóm "Khác"):
    - **I. Nhóm [Sale vs AR nội bộ]**: Các kiểm tra doanh thu lãi tiền gửi/cho vay nội bộ và phải thu lãi vay nội bộ (ví dụ: `Lãi tiền gửi/cho vay nội bộ vs PS TK 138/128`).
    - **II. Nhóm [Purchase vs AP nội bộ]**: Các kiểm tra chi phí lãi vay nội bộ và phải trả lãi vay nội bộ (ví dụ: `Chi phí lãi vay nội bộ vs Phải trả lãi vay nội bộ`).
    - **III. Nhóm [BS, PL, CF]**: Các kiểm tra cân đối số phát sinh và phương trình cân đối bảng cân đối kế toán (ví dụ: `BS Equation Check`, `BS Open Equation Check`).
    - **IV. Nhóm [CF Check]**: Các kiểm tra dòng tiền, khấu hao, lãi vay, lãi tiền gửi, chi phí thuế TNDN, hoãn lại... (ví dụ: `Lưu chuyển tiền tệ`, `Dòng tiền 02`, `Chi phí lãi vay`, `Lãi tiền gửi`, `Chi phí thuế TNDN`).
    - **V. Biến động vốn chủ sở hữu**: Các kiểm tra vốn điều lệ và biến động vốn chủ sở hữu.
    - **VI. Nhóm [Phải thu phải trả]**: Các kiểm tra công nợ ngắn hạn/dài hạn, vay nợ, phải thu, phải trả, trả trước khách hàng/người bán, bảo hiểm... (ví dụ: `Phải thu khách hàng`, `Phải trả người bán`, `Người mua trả tiền trước`, `Trả trước cho nhà cung cấp`, `Vay và nợ`).
- **Phân loại chỉ tiêu kiểm tra chéo**:

  - Chỉ tiêu `"Người mua trả tiền trước"` (hoặc các chỉ tiêu chứa từ khóa `người mua`, `trả tiền trước`, `người bán`) bắt buộc phải thuộc **`VI. Nhóm [Phải thu phải trả]`**, tuyệt đối không xếp nhầm vào nhóm `IV. Nhóm [CF Check]` do có chứa chữ `tiền`.
- **Tích hợp tài liệu hướng dẫn (Guideline)**:

  - Khi chỉ tiêu chênh lệch có văn bản hướng dẫn xử lý đi kèm, tích hợp biểu tượng badge **`HD`** HTML/CSS chuyên nghiệp (sử dụng font `Arial, sans-serif`, vertical-align middle) và đặt thẻ `<a>` liên kết trực tiếp sang Google Drive thay vì dùng emoji `📖`.
  - **Đường dẫn Tài liệu hướng dẫn Kiểm tra chéo (Cross-check)**:
    - **SGC**: `https://docs.google.com/spreadsheets/d/1V87wJxT0uqkQixCUp9KNcvdq3zR4yisNENnPwysDa0s/edit?usp=drive_link`
    - **Mặc định** (BCons, OAG, VIMC...): `https://docs.google.com/spreadsheets/d/1GWuKwjLA61xXwfQgfpjHWRJSjO4uJwdH/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true`
  - **Đường dẫn Tài liệu hướng dẫn Đối soát nội bộ (Intercompany Reconciliation)**:
    - **SGC**: `https://docs.google.com/spreadsheets/d/1ak12949d7I13qmYXUkPUpDb455TPN5wdGfLc9LE5s4E/edit?usp=drive_link`
    - **Mặc định** (BCons, OAG, VIMC...): `https://docs.google.com/spreadsheets/d/1DKL59xJ1i8ULhXiKKnqzQshf2V4X2PSC/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true`
- **Mẫu số nhóm chênh lệch động**:

  - Tại bảng Thống kê (Phần 3), số nhóm chênh lệch bị lệch của đơn vị phải có mẫu số động dựa trên tổng số nhóm chênh lệch thực tế xuất hiện trong dự án (`total_groups_count`), đảm bảo tỉ lệ hiển thị logic và chính xác (ví dụ: `6/6`, `5/6` thay vì hardcode cố định `/3`).
- **Quy tắc Highlight và Chọn Đơn vị Trọng điểm**:

  - **Trong báo cáo đối soát giao dịch nội bộ**:
    - Tin nhắn gửi Tập đoàn (Phần 1): Bắt buộc ưu tiên các đơn vị có **Giao dịch Mua/Bán chưa ghi sổ (Unbooked)** nhiều nhất xếp trước để đưa vào tin nhắn nhắc nhở Top 5 đơn vị trọng điểm.
    - Bảng chi tiết (Phần 2): Việc highlight (`⭐` và in đậm hàng) áp dụng cho **top 5 đơn vị có số lượng chênh lệch lớn nhất ở phần đầu của riêng từng bảng** (sau khi bảng đã được sắp xếp giảm dần theo số lượng giao dịch lệch `count`).
  - **Trong báo cáo kiểm tra chéo (Cross-check)**:
    - Bắt buộc ưu tiên các đơn vị có **số lượng khoản/chỉ tiêu chênh lệch (ItemCount)** nhiều nhất xếp trước 5 đơn vị tại tin nhắn gửi Tập đoàn (Phần 1) và ở các vị trí đầu tiên của Bảng thống kê (Phần 3). Bảng Phần 3 hiển thị rõ số lượng chỉ tiêu chênh lệch của từng đơn vị.
- **Rút gọn tin nhắn gửi Tập đoàn (Báo cáo Cross-check)**:

  - Sử dụng mẫu tin nhắn ngắn gọn sau để gửi cho kế toán Tập đoàn:
    ```
    Kính gửi anh/chị kế toán Tập đoàn {proj_name},
    Em xin gửi cập nhật tiến độ kiểm tra chéo ngày {report_date_str}:
    ⚠️ Đơn vị trọng điểm cần tập trung xử lý: {top_units_clean_str}
    Nhờ anh/chị tiếp tục rà soát, điều chỉnh số liệu sổ sách.
    Thời hạn: 
    Trân trọng cảm ơn anh/chị.
    Tài liệu hướng dẫn: https://docs.google.com/spreadsheets/d/1GWuKwjLA61xXwfQgfpjHWRJSjO4uJwdH/edit?usp=drive_link&ouid=110734163313779068217&rtpof=true&sd=true
    ```

    (Không tự ý điền thời hạn, không đưa các box khuyến nghị hành động của các nhóm vào phần tin nhắn này, sử dụng ngắt dòng đơn `\n` để khi gửi trên Zalo/Viber các câu hiển thị liền mạch, không bị dãn dòng quá rộng).
- **Quy định Thời hạn (Deadline) và Ngày lập Báo cáo (Bắt buộc)**:

  - **Ngày lập Báo cáo**: Luôn lấy ngày hiện tại của hệ thống (`YYYY-MM-DD` cho tên tệp và `DD/MM/YYYY` cho hiển thị trong báo cáo). Tuyệt đối không hardcode các ngày cũ trong quá khứ (như `2026-08-06`).
  - **Thời hạn Phê duyệt Báo cáo & Thuyết minh**:
    - **BCons**: Thiết lập là `30/8/2026`.
    - **VIMC**: Thiết lập là `16/10/2026 (Đã quá hạn)`. Hướng dẫn phê duyệt: `https://docs.google.com/spreadsheets/d/1xkxm3_mbTiPYUaEuwAE0uX_FBRniNTynkNfEvogCskc/edit?usp=drive_link`.
    - **OAG** (và các dự án khác): Mặc định thiết lập là `14/8/2026`.
  - **Thời hạn Xử lý Đối soát nội bộ & Kiểm tra chéo (Cross-check)**:
    - **Mặc định (SGC, VIMC và các dự án khác)**: Luôn thiết lập mặc định là `30/10/2026 (Đã quá hạn)` cho cả Báo cáo Đối soát nội bộ và Báo cáo Kiểm tra chéo (Cross-check).
    - **BCons**: Thiết lập là `22/8/2026 (Đã quá hạn)`.
    - **OAG**: Thiết lập là `15/7/2026 (Đã quá hạn)` đối với Đối soát nội bộ, và `17/7/2026 (Đã quá hạn)` đối với Cross-check.
- **Quy tắc xuất Báo cáo và Lưu trữ vào thư mục Output (Chỉ xuất tệp HTML duy nhất)**:

  - Tất cả các báo cáo phân tích, đối soát hoặc giải trình nguyên nhân chênh lệch (BS Equation Check, Cross-check, TB Source...) **phải luôn luôn được xuất và lưu vào thư mục `Output` tương ứng của từng dự án/quy trình** (ví dụ: `Check TB Source/output`, `Check TB Detail/Output`, `Project/[Project]/Output`...).
  - **Quy định Định dạng Báo cáo Đầu ra (Chỉ xuất HTML, Không xuất file Excel .xlsx độc lập)**: Tất cả các báo cáo tiến độ (Đối soát giao dịch hàng ngày, Kiểm tra chéo Cross-check, Tiến độ phê duyệt BCTC & Thuyết minh, Tiến độ Upload dữ liệu) chỉ xuất tệp báo cáo duy nhất dưới định dạng **HTML** (giao diện hiện đại, responsive, tích hợp sẵn các nút sao chép và tải ảnh/dữ liệu). Tuyệt đối **không tự động kết xuất các tệp báo cáo Excel (.xlsx) độc lập** ra thư mục Output của các dự án để tránh phân mảnh và rác dữ liệu, trừ khi người dùng có yêu cầu rõ ràng.
  - **Quy tắc Dọn dẹp Báo cáo cũ tại các Dự án**: Chỉ lưu giữ các tệp báo cáo HTML mới nhất của từng loại báo cáo tại thư mục Output của dự án. Định kỳ dọn dẹp các tệp báo cáo HTML/Excel của các ngày cũ trước đó để giữ thư mục Output gọn gàng, sạch sẽ, tránh nhầm lẫn giữa các phiên bản.
- **Quy tắc Tính toán Chính xác Tuyệt đối (Tuyệt đối CẤM giải thích Số lệch làm tròn)**:

  - Tất cả các số liệu chênh lệch tài chính, đối soát BCTC, BS Equation Check, TB Source, Cross-check **bắt buộc phải chính xác tuyệt đối tới từng đồng (VND)**.
  - **Tuyệt đối không được sử dụng từ ngữ hay khái niệm "làm tròn" / "bù trừ làm tròn" / "sai số làm tròn"** để bao biện hoặc giải thích cho bất kỳ khoản chênh lệch nào chưa xác định được nguyên nhân.
  - Mọi khoản chênh lệch dù lớn hay nhỏ đều phải được phân tách, truy vết đến từng tài khoản chi tiết (Mã TK, Tên TK, Số dư, Phát sinh Nợ/Có, Bút toán đối ứng 911) và giải thích bằng công thức toán học/kế toán chuẩn xác 100%. Tổng các cấu phần nguyên nhân phân rã cộng lại phải bằng đúng chính xác 100% giá trị chênh lệch tổng.
- **Quy tắc Kế thừa Phê duyệt từ Bộ sổ .CS (Báo cáo Tiến độ Phê duyệt)**:

  - Khi đánh giá tiến độ phê duyệt Báo cáo tài chính & Thuyết minh từ tệp `Result.xlsx`, **nếu một báo cáo/thuyết minh đã được phê duyệt ở cấp bộ sổ hợp nhất `.CS` (ví dụ: `Hanoia.CS` đã duyệt, `TS.CS` đã duyệt), các đơn vị trực thuộc cấp dưới (như `Hanoia_HO`, `TSHN`, `TSHCM`...) tự động kế thừa trạng thái đã phê duyệt cho các báo cáo đó và không cần phải phê duyệt lại**.
  - Các bộ sổ `.CS` và `ADJ@` không hiển thị lẫn vào danh sách đơn vị đơn lẻ độc lập (Phần 2), nhưng trạng thái phê duyệt của chúng được dùng để kế thừa cho các đơn vị con. Báo cáo HTML cung cấp một phần riêng biệt (Phần 3) thống kê tiến độ phê duyệt của toàn bộ các bộ sổ hợp nhất `.CS`, tích hợp nút **Xuất Excel Bộ Sổ Hợp Nhất .CS** và ảnh bảng trực quan để gửi đối tác.
- **Quy chuẩn Bộ lọc Báo cáo Tiến độ (Lọc cả Đang thực hiện & Chưa thực hiện - Bắt buộc)**:

  - Đối với tất cả các Báo cáo Tiến độ (Tiến độ Upload dữ liệu tài chính, Tiến độ Phê duyệt Báo cáo tài chính & Thuyết minh...), thanh công cụ bộ lọc bắt buộc phải tích hợp tùy chọn lọc **'Chưa hoàn thành'** (lọc đồng thời cả 2 trạng thái: **Đang thực hiện** và **Chưa thực hiện**) bên cạnh các tùy chọn lọc đơn lẻ.
  - Cung cấp cả dropdown `<select>` (tùy chọn `NOT_COMPLETED`) và thanh nút bấm nhanh (Quick filter pills) để người dùng có thể nhấp 1 chạm để xem ngay toàn bộ các đơn vị chưa hoàn tất (< 100%) cần đôn đốc.
  - Khi người dùng xuất Excel trên giao diện web, bảng xuất phải tôn trọng bộ lọc hiện tại, giúp người dùng xuất đúng danh sách các đơn vị cần đôn đốc.

## 5. Quy trình Cải tiến Skill và Ghi nhận PDCA Log (Bắt buộc)

- **Tra cứu trước khi thực hiện (Before Action Check)**: Mỗi khi nhận được yêu cầu thêm mới, chỉnh sửa hoặc cải tiến bất kỳ skill nào, Agent **phải luôn luôn tra cứu nhật ký PDCA quá khứ** trong [pdca_log.json](file:///.agents/pdca_log.json) và [pdca_log.md](file:///.agents/pdca_log.md) để kế thừa bài học kinh nghiệm (Act) và đảm bảo không tái phát các lỗi cũ.
- **Tuân thủ Chu trình 4 bước PDCA**:
  - **Plan**: Phân tích rõ mục tiêu, phạm vi tác động và lập phương án giải quyết trước khi sửa code.
  - **Do**: Cập nhật các tệp `SKILL.md`, các script Python và tệp quy tắc `AGENTS.md` tương ứng.
  - **Check**: Bắt buộc phải chạy script kiểm thử verification với dữ liệu mẫu/thực tế để xác minh không phát sinh lỗi.
  - **Act**: Rút ra bài học kinh nghiệm, chuẩn hóa quy tắc và ghi nhận log entry mới vào tệp nhật ký.
- **Tự động Ghi log và Đồng bộ**: Sử dụng script `python ".agents/skills/pdca-log-tracker/scripts/log_pdca.py" --add ...` để ghi vết tự động và đồng bộ giao diện hiển thị tại `[pdca_log.md](file:///.agents/pdca_log.md)`.
