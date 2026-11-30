# Buổi 4 – Tạo tool tải hóa đơn điện tử (HĐĐT) bằng Gemini

Giảng viên: **Ngô Hoàng Thuỳ Hương** · Zalo 0328 878 297

Mọi thứ của buổi 4 nằm trong thư mục này. [Quay về mục lục khóa học](../README.md)

> ⚠️ Tắt dịch tự động của trình duyệt (bấm biểu tượng 文A trên thanh địa chỉ › Hiển thị bản gốc). Trang này viết sẵn tiếng Việt.

## 1. Mục tiêu bài học

Hết bài, mỗi học viên có một tiện ích Chrome tên **Tải HĐĐT** do chính mình nhờ Gemini viết, dùng ngay trên trang hoadondientu.gdt.gov.vn.

Tool làm được:

- Chọn khoảng ngày (ví dụ 01/01/2026 – 30/11/2026), chọn **Mua vào** hoặc **Bán ra**, chọn loại **Có mã** hoặc **Máy tính tiền**.
- Bấm một nút: tool tự chia theo từng tháng, lấy hết danh sách hóa đơn, xuất ra **file Excel** (MST, tên người bán/mua, ký hiệu, số, ngày, tiền trước thuế, tiền thuế, tổng tiền, trạng thái).
- Tùy chọn tải luôn **file XML** từng hóa đơn, gộp vào **một file ZIP**.

Thời lượng: khoảng 90 phút (20 phút hiểu cách làm, 40 phút làm theo, 30 phút sửa lỗi và bài tập).

Vì sao làm **tiện ích Chrome** chứ không làm file HTML như bài trước? Trang hóa đơn không cho một file HTML bên ngoài lấy dữ liệu của nó. Tiện ích Chrome thì được phép, vì nó chạy ngay trong trình duyệt đang đăng nhập trang đó.

## 2. Chuẩn bị trước buổi học

- [ ] Máy tính có **Google Chrome** (hoặc Cốc Cốc, Edge đều chạy được tiện ích).
- [ ] Một **tài khoản đăng nhập được** hoadondientu.gdt.gov.vn để chạy thử.
- [ ] Mở sẵn **gemini.google.com**, đăng nhập Gmail.
- [ ] Tạo thư mục trống trên Desktop tên **Tool_Tai_HDDT**, bên trong tạo thêm thư mục con **lib**.
- [ ] Có **Notepad** (sẵn trong Windows) hoặc Notepad++ để lưu code.
- [ ] Tải 2 thư viện về thư mục **lib**: mở từng link, bấm chuột phải → **Lưu thành…** (Ctrl+S), giữ nguyên tên file:
  - [xlsx.full.min.js](https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js) — để xuất Excel
  - [jszip.min.js](https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js) — để gộp XML thành ZIP

Mẹo khi lưu file bằng Notepad: ở ô **Save as type** chọn **All files**, ô **Encoding** chọn **UTF-8**. Nếu không, file sẽ thành `manifest.json.txt` và tiện ích không chạy.

## 3. Tool hoạt động thế nào

Tool không bấm chuột thay mình mà hỏi thẳng máy chủ của trang hóa đơn, nên nhanh hơn làm tay rất nhiều. Giảng cho học viên theo 5 bước:

1. **Mình đăng nhập** trang hoadondientu.gdt.gov.vn như bình thường (tự gõ captcha).
2. Sau khi đăng nhập, trang cấp cho trình duyệt một **"vé vào cửa"** (gọi là token, lưu trong cookie tên `jwt`). Tool lấy vé này để hỏi dữ liệu.
3. Tool **chia khoảng ngày thành từng tháng** (trang chỉ cho tìm tối đa 1 tháng một lần), mỗi tháng lấy từng trang 50 hóa đơn cho đến hết.
4. **Gom danh sách** vào một bảng, xuất Excel.
5. Nếu tick "Tải XML": tool lấy file XML từng hóa đơn, nghỉ nửa giây giữa hai lần cho máy chủ không chặn, rồi gộp thành một file ZIP.

Các địa chỉ tool sẽ gọi (học viên không cần nhớ, đã có sẵn trong prompt):

| Việc | Địa chỉ (sau `https://hoadondientu.gdt.gov.vn:30000`) |
| --- | --- |
| HĐ bán ra có mã | `/query/invoices/sold` |
| HĐ mua vào có mã | `/query/invoices/purchase` |
| HĐ máy tính tiền bán ra / mua vào | `/sco-query/invoices/sold` · `/sco-query/invoices/purchase` |
| Tải XML một hóa đơn | `/query/invoices/export-xml` |

Máy chủ có thể đổi địa chỉ bất kỳ lúc nào. Nếu tool đang chạy tự nhiên hỏng, xem mục 6 để nhờ Gemini dò lại.

## 4. Prompt mẫu dán vào Gemini

Học viên copy nguyên khối dưới đây, dán vào Gemini (chọn model mạnh nhất có sẵn, ví dụ bản Pro). Prompt chia 5 phần: **vai trò – mục tiêu – dữ liệu đầu vào – yêu cầu chi tiết – cách trả kết quả**.

```text
BẠN LÀ: lập trình viên Chrome Extension giàu kinh nghiệm, giải thích cho người KHÔNG biết lập trình.

MỤC TIÊU: Viết cho tôi một Chrome Extension (Manifest V3) tên "Tải HĐĐT" để tải danh sách hóa đơn điện tử và file XML từ trang hoadondientu.gdt.gov.vn. Tôi tự đăng nhập trang đó trước, extension chỉ dùng phiên đăng nhập sẵn có.

THÔNG TIN KỸ THUẬT:
- Token đăng nhập nằm trong cookie tên "jwt" của https://hoadondientu.gdt.gov.vn (lấy bằng chrome.cookies). Nếu không thấy thì tìm trong localStorage/sessionStorage của tab trang hóa đơn bằng chrome.scripting.
- Gọi API với header: Authorization: Bearer <token>
- Gốc API: https://hoadondientu.gdt.gov.vn:30000
- Danh sách: /query/invoices/sold (bán ra), /query/invoices/purchase (mua vào); hóa đơn máy tính tiền thay /query bằng /sco-query.
- Tham số: ?sort=tdlap:desc&size=50&search=tdlap=ge=01/11/2026T00:00:00;tdlap=le=30/11/2026T23:59:59
- Mua vào có mã thêm vào search: ;ttxly==5
- Mỗi lần tìm tối đa 1 tháng -> tự chia khoảng ngày theo tháng.
- Kết quả trả về có "datas" (mảng hóa đơn), "total", "state". Trang tiếp theo: gọi lại với thêm &state=<state> cho đến khi hết.
- Các trường: nbmst, nbten (người bán), nmmst, nmten (người mua), khmshdon, khhdon, shdon, tdlap, tgtcthue, tgtthue, tgtttbso, tthai.
- XML: /query/invoices/export-xml?nbmst=..&khhdon=..&shdon=..&khmshdon=.. (trả về file zip chứa XML).

YÊU CẦU GIAO DIỆN (dùng Side Panel để không bị đóng khi bấm ra ngoài):
1. Ô Từ ngày, Đến ngày (mặc định tháng trước).
2. Chọn: Bán ra / Mua vào; Có mã / Máy tính tiền.
3. Ô tick "Tải kèm XML".
4. Nút "Kiểm tra đăng nhập" (báo xanh/đỏ) và nút "BẮT ĐẦU TẢI", nút "DỪNG".
5. Thanh tiến trình + dòng nhật ký: đang lấy tháng nào, được bao nhiêu hóa đơn.
6. Xong: tự tải file Excel "HDDT_<MST>_<loai>_<tungay>_<denngay>.xlsx" (ngày dạng dd/mm/yyyy, tiền dạng số, có dòng tổng) và file ZIP XML nếu có tick.
7. Giao diện tiếng Việt, gọn, dễ nhìn. Ghi tác giả: <TÊN HỌC VIÊN>.

YÊU CẦU KỸ THUẬT:
- Thư viện đặt sẵn trong thư mục lib: lib/xlsx.full.min.js và lib/jszip.min.js. KHÔNG dùng link CDN.
- Nghỉ 500ms giữa 2 lần tải XML. Lỗi 1 hóa đơn thì ghi lại và chạy tiếp, cuối cùng báo danh sách lỗi.
- Lỗi 401 thì báo "Phiên đăng nhập hết hạn, vui lòng đăng nhập lại".

CÁCH TRẢ KẾT QUẢ:
- Trả ĐẦY ĐỦ từng file, mỗi file một khối code riêng, ghi rõ tên file phía trên (manifest.json, background.js, sidepanel.html, sidepanel.js...).
- Không viết tắt kiểu "// phần còn lại giữ nguyên".
- Cuối cùng hướng dẫn từng bước cài vào Chrome cho người mới.
```

Nhắc học viên: sửa `<TÊN HỌC VIÊN>` thành tên mình trước khi gửi. Phần **THÔNG TIN KỸ THUẬT** là phần quan trọng nhất: Gemini không tự biết trang hóa đơn hoạt động ra sao, mình phải nói cho nó.

## 5. Các bước tạo và cài tiện ích

1. **Gửi prompt** ở mục 4 cho Gemini, chờ Gemini trả lời xong hết.
2. **Lưu từng file**: với mỗi khối code, bấm nút copy góc phải khối, mở Notepad, dán, lưu vào thư mục **Tool_Tai_HDDT** đúng tên Gemini ghi (ví dụ `manifest.json`, `sidepanel.html`, `sidepanel.js`, `background.js`). Nhớ chọn **All files** + **UTF-8**.
3. **Kiểm tra thư mục** đã đủ file và có thư mục **lib** chứa 2 thư viện:

   ```text
   Tool_Tai_HDDT
   ├── manifest.json
   ├── background.js
   ├── sidepanel.html
   ├── sidepanel.js
   └── lib
       ├── xlsx.full.min.js
       └── jszip.min.js
   ```
4. **Cài vào Chrome**: gõ `chrome://extensions` lên thanh địa chỉ → bật **Developer mode** (Chế độ dành cho nhà phát triển) góc trên phải → bấm **Load unpacked** (Tải tiện ích đã giải nén) → chọn thư mục **Tool_Tai_HDDT**.
5. **Ghim tiện ích**: bấm biểu tượng mảnh ghép trên thanh Chrome → bấm ghim cạnh **Tải HĐĐT**.
6. **Đăng nhập** hoadondientu.gdt.gov.vn bằng tài khoản chạy thử.
7. **Chạy thử nhỏ trước**: bấm biểu tượng tiện ích → **Kiểm tra đăng nhập** phải báo xanh → chọn 1 tháng, Mua vào, Có mã, **chưa tick XML** → **BẮT ĐẦU TẢI**. Mở file Excel, so số lượng với số hóa đơn trên trang web.
8. Đúng rồi mới tick **Tải kèm XML** và chạy khoảng ngày dài hơn.

Mỗi lần sửa code xong: vào lại `chrome://extensions`, bấm nút **tải lại** (mũi tên vòng tròn) trên thẻ tiện ích, rồi tải lại trang hóa đơn.

## 6. Chạy thử và sửa lỗi với Gemini

Lần đầu chạy hiếm khi đúng ngay, đây là chuyện bình thường. Kỹ năng cần học là **chụp đúng lỗi, đưa đúng lỗi cho Gemini**.

**Xem lỗi ở đâu:**

- Lỗi khi cài: trong `chrome://extensions`, nút **Errors** (Lỗi) đỏ trên thẻ tiện ích.
- Lỗi khi chạy: bấm chuột phải vào khung Side Panel → **Inspect** (Kiểm tra) → thẻ **Console**, chữ đỏ là lỗi.

**Câu mẫu gửi Gemini:**

```text
Tool bị lỗi. Tôi đã làm: <bấm nút gì, chọn gì>.
Kết quả mong muốn: <...>. Kết quả thực tế: <...>.
Lỗi trong Console: <dán nguyên văn chữ đỏ>.
Hãy sửa và trả lại ĐẦY ĐỦ các file bị thay đổi.
```

**Lỗi hay gặp:**

| Hiện tượng | Nguyên nhân thường gặp | Cách xử lý |
| --- | --- | --- |
| Không cài được, báo lỗi manifest | File lưu thành `.txt` hoặc sai dấu phẩy | Lưu lại đúng All files + UTF-8; dán lỗi cho Gemini |
| Báo "chưa đăng nhập" dù đã đăng nhập | Token không nằm ở cookie `jwt` | Nhờ Gemini: "viết đoạn code in ra tất cả cookie và localStorage của trang để tìm token" |
| Lỗi 401 | Phiên đăng nhập hết hạn | Đăng nhập lại trang hóa đơn, chạy lại |
| Ra 0 hóa đơn | Sai định dạng ngày hoặc sai loại (có mã / máy tính tiền) | So với trang web cùng tháng; gửi Gemini đường link tool đã gọi (in trong Console) |
| Excel thiếu hóa đơn so với web | Chỉ lấy trang đầu, chưa lật `state` | Nhắc Gemini: "lặp theo state cho đến khi hết" |
| Tải XML giữa chừng bị lỗi hàng loạt | Gọi quá nhanh, máy chủ chặn | Tăng thời gian nghỉ lên 1.000ms |
| Tiếng Việt trong Excel bị lỗi font | Lưu file .js không phải UTF-8 | Lưu lại UTF-8 |

**Khi trang web đổi cách hoạt động** (tool đang chạy tự nhiên hỏng): mở trang hóa đơn, bấm F12 → thẻ **Network**, tự tra cứu một lần trên web. Bấm chuột phải vào dòng `invoices` → **Copy → Copy as fetch**, dán cho Gemini kèm câu: "Trang đã đổi, đây là cách trang đang gọi, hãy cập nhật tool cho khớp".

## 7. Bài tập và câu hỏi kiểm tra

**Bài tập nâng cấp** (mỗi bài là một prompt ngắn gửi tiếp cho Gemini trong cùng cuộc trò chuyện):

- [ ] Thêm lựa chọn **"Tất cả"**: tải cả có mã và máy tính tiền, thêm cột "Loại HĐ" trong Excel.
- [ ] Thêm sheet **Tổng hợp theo người bán**: mỗi MST một dòng, số hóa đơn, tổng tiền, tổng thuế.
- [ ] Thêm sheet **Tổng hợp theo tháng** để so với tờ khai.
- [ ] Tô đỏ các hóa đơn có trạng thái bị thay thế, điều chỉnh, hủy.
- [ ] Nhớ lựa chọn lần trước (ngày, loại) bằng `chrome.storage`.

**Câu hỏi kiểm tra cuối buổi:**

1. Vì sao bài này làm tiện ích Chrome chứ không làm file HTML? *(Trang hóa đơn không cho file HTML bên ngoài lấy dữ liệu; tiện ích chạy trong trình duyệt đã đăng nhập nên được phép.)*
2. Tool lấy "vé vào cửa" ở đâu? *(Cookie `jwt` sau khi mình tự đăng nhập.)*
3. Muốn tải cả năm, vì sao tool phải chia theo tháng? *(Trang chỉ cho tìm tối đa 1 tháng mỗi lần.)*
4. Excel ra ít hóa đơn hơn trên web, nghi lỗi gì đầu tiên? *(Chưa lật trang theo `state`.)*
5. Khi báo lỗi cho Gemini cần gửi kèm những gì? *(Đã làm gì, mong muốn gì, thực tế ra gì, nguyên văn lỗi trong Console.)*
