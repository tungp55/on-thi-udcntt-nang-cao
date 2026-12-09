## 1. Thiết lập môi trường làm việc & Mẫu (Template)
<!-- topic: w1 -->

**Ý chính:** mọi thiết lập "mặc định" của Word nằm trong **File → Options**. Mỗi thẻ (tab) trong Options phụ trách một việc – nhớ tên thẻ là trả lời được hầu hết câu hỏi.

| Muốn làm gì | Chuỗi thao tác |
|---|---|
| Đổi đơn vị đo sang cm | File → Options → **Advanced** → mục *Show measurements in units of* → **Centimeters** |
| Bật kiểm tra chính tả khi gõ | File → Options → **Proofing** |
| Tự động lưu (AutoRecover) | File → Options → **Save** → *Save AutoRecover information every **x phút*** |

- Đơn vị đo **mặc định** khi cài Word 2010 là **Inch**. Đơn vị thời gian của tự lưu là **Phút**.
- Lỗi chính tả tiếng Anh: **gạch chân màu đỏ** (lỗi ngữ pháp: gạch xanh).
- **AutoText**: lưu sẵn **cụm từ dài, lặp lại nhiều lần** để chèn nhanh (Insert → Quick Parts → AutoText). **AutoCorrect**: **tự động thay** một từ/cụm từ bằng từ/cụm từ khác khi gõ (VD gõ "hvktqs" → "Học viện Kỹ thuật Quân sự").

**Template (mẫu)**
- Template = **văn bản mẫu dùng lại nhiều lần**, dùng khi các văn bản có **đặc điểm giống nhau**. Phát biểu **sai** hay gặp: "Template chỉ áp dụng được 1 lần".
- Đuôi file: **.dotx** (không macro), **.dotm** (có macro). (Excel: .xltx; PowerPoint: .potx.)
- Tạo template: thiết kế xong → Save As → *Save as type* = **Word Template (*.dotx)**.
- Dùng template: **File → New → My Templates** → chọn mẫu.

## 2. Định dạng nâng cao
<!-- topic: w2 -->

**Hình ảnh & Wrap Text** – vị trí ảnh so với chữ: chọn ảnh → **Format → Wrap Text**.
- Các kiểu: *In Line with Text, **Square**, Tight, Through, Top and Bottom, Behind Text, In Front of Text*. **Không có kiểu "Between"** (câu bẫy).
- Ảnh nằm giữa, chữ bao quanh → **Square**.

**Sao chép định dạng – Format Painter (cây chổi)**
- Bấm 1 lần: dán định dạng **1 lần**. **Double-click**: dùng cho **nhiều vị trí** liên tiếp (Esc để thoát).

**Dán đặc biệt – Paste Special** (Home → Paste ▾ → Paste Special; Ctrl+Alt+V): dán **kèm/không kèm định dạng gốc**, dạng Unformatted Text, HTML, Picture… **"XML Format" không phải** là một kiểu của Paste Special.

**Hiệu ứng chữ và nền**
- **WordArt**: **Insert → WordArt**. Hiệu ứng uốn cong ("mái nhà"): Format → Text Effects → **Transform**.
- **Watermark** (chữ/ảnh mờ dưới nền, **đánh dấu bản quyền**): **Page Layout → Watermark** (Word 2013+: Design → Watermark).
- **Text Box**: Insert → Text Box → **Draw Text Box**; lưu để dùng lại: chọn Text Box → Insert → Text Box → **Save Selection to Text Box Gallery**. Viền/màu nền: **Format → Shape Styles**.
- Công thức toán: **Insert → Equation** (Alt+=).
- Ngắt trang: **Insert → Page Break** (Ctrl+Enter).

**Danh sách (List)** – có 3 kiểu: **Numbering, Bullet, Multilevel List**.
- Đánh số nhiều cấp **1.1, 1.1.2…** → **Multilevel List**; hạ/nâng cấp bằng **Increase/Decrease Indent** (Tab/Shift+Tab).
- Đổi ký hiệu bullet: **Home → Bullets → Define New Bullet** (Symbol/Picture).

**Style (kiểu dáng)** = **tập hợp các định dạng dùng đi dùng lại**.
- Style tạo cấp mục lục: **Heading 1, Heading 2, Heading 3…**
- Tạo style mới: **Home → Styles → Save Selection as a New Quick Style** (hoặc nút New Style trong khung Styles). Sửa: chuột phải style → **Modify**.

**Chia cột (Columns)**
- **Page Layout → Columns** (More Columns: *Number of columns*, *Width*, **Line between** = đường kẻ giữa cột).
- Bỏ chia cột: Columns → Number of columns = **1**. Ngắt cột: Page Layout → Breaks → **Column**.
- Khoảng cách dòng 1.5: **Paragraph → Line Spacing**; theo pt: Line spacing = **Multiple/Exactly**.

> <span class="lbl warn">Lưu ý</span> Ngân hàng có câu: "Khi định dạng cột, văn bản **không được phép** chứa hình ảnh, chữ nghệ thuật, chữ hoa đầu đoạn…" được tính là **đúng** – nhớ để chọn khi thi (thực tế Word vẫn cho phép).

## 3. Bảng biểu (Table)
<!-- topic: w3 -->

Khi chọn bảng, Ribbon hiện 2 thẻ: **Design** (kiểu dáng, màu nền, viền) và **Layout** (cấu trúc: thêm/xóa, gộp/tách, căn lề, sắp xếp, công thức).

| Muốn làm gì | Chuỗi thao tác |
|---|---|
| Kiểu dáng bảng có sẵn | **Design → Table Styles** |
| Màu nền ô/bảng | **Design → Shading** (hoặc chuột phải → Borders and Shading → Shading) |
| Gộp ô | **Layout → Merge Cells** |
| Tách ô | **Layout → Split Cells** |
| Tự co giãn theo nội dung | **Layout → AutoFit → AutoFit Contents** (AutoFit = **tự đặt độ rộng cột**) |
| Lặp dòng tiêu đề ở mỗi trang | Chọn dòng tiêu đề → **Layout → Repeat Header Rows** |
| Không cho dòng bị cắt sang trang | **Layout → Properties → Row** → bỏ tick **Allow row to break across pages** |
| Sắp xếp dữ liệu | **Layout → Sort** (kiểu dữ liệu: Text, Number, Date – **không có "String"**) |
| Tính tổng trong bảng | **Layout → Formula** (=SUM(ABOVE)) |
| Bảng → văn bản | **Layout → Convert to Text** |
| Văn bản → bảng | **Insert → Table → Convert Text to Table** |
| Nhúng bảng tính Excel | **Insert → Table → Excel Spreadsheet** |
| Xóa hàng/cột | Chuột phải → **Delete Rows / Delete Columns** |

- Đổi hướng chữ (**Text Direction**) chỉ làm được khi chữ nằm **trong bảng, Text Box, Shape**. Không có hướng "ngang từ phải sang trái".
- Di chuyển trong bảng: **Tab, Shift+Tab, phím mũi tên** – tất cả đều dùng được.

## 4. Tham chiếu & liên kết
<!-- topic: w4 -->

**Caption (tiêu đề hình/bảng)**: chuột phải ảnh → **Insert Caption** (References → Insert Caption). Dùng cho **Picture, Table** (và Equation). **Label** = nhãn chung mô tả loại (Figure, Table, Hình…). Mục lục hình = **Insert Table of Figures** (dựa trên **Caption**).

**Footnote / Endnote**
- **Footnote = chú thích cuối trang**: References → **Insert Footnote** – phím tắt **Ctrl+Alt+F**.
- **Endnote = chú thích cuối bài/tài liệu**: References → **Insert Endnote** – phím tắt **Ctrl+Alt+D**.
- Đổi tất cả footnote → endnote: References → Footnotes ↘ → **Convert → Convert all footnotes to endnotes**.

**Mục lục tự động (Table of Contents)** – chuỗi 3 bước luôn đúng:
1. Gán **Style Heading 1/2/3** cho các đề mục.
2. **References → Table of Contents → Insert Table of Contents** (Word 2003: *Insert → Reference → Index and Tables → Table of Contents*).
3. Sửa nội dung → chuột phải mục lục → **Update Field** (Update entire table).
- Xóa mục lục: References → Table of Contents → **Remove Table of Contents**.

**Bookmark (đánh dấu)** – **Insert → Bookmark** → đặt tên → Add; xóa: cùng hộp thoại → **Delete**. Phím tắt mở hộp thoại Bookmark: **Ctrl+Shift+F5**.

**Liên kết** – Word có 3 loại: **Hyperlink, Bookmark, Cross-reference**.
- **Insert → Hyperlink** (Ctrl+K): tới web, file, email, hoặc **Place in This Document** (bookmark/heading). Đối tượng mang link: **văn bản, hình ảnh**. Bỏ link: chuột phải → **Remove Hyperlink**.
- **Cross-reference**: References → Cross-reference → chọn loại (Numbered item, Heading, Bookmark, Figure…). Cập nhật: chọn hết → **F9**.
- Nhúng dữ liệu như **đối tượng (Object)**: **Insert → Object**.
- Tài liệu tham khảo kiểu trích dẫn: **References → Insert Citation** (tạo nguồn) → **Bibliography** (danh mục).

## 5. Trường (Field), Biểu mẫu (Form) & Trộn thư
<!-- topic: w5 -->

**Field** = **chỗ dành sẵn cho dữ liệu có thể thay đổi** (ngày, số trang, tác giả, mục lục…).
- Chèn: **Insert → Quick Parts → Field** (VD chọn **Author** để chèn tác giả).
- Cập nhật: chuột phải → **Update Field** (F9). Xóa: bôi đen → **Delete**. Xem mã trường: **Alt+F9**.
- "**Content**" **không phải** là một loại field.

**Form (biểu mẫu)** = văn bản chứa **các điều khiển (control)** để người dùng nhập dữ liệu.
- Hiện thẻ **Developer**: **File → Options → Customize Ribbon → tick Developer**.
- Sửa thuộc tính control: bật **Design Mode**. "Datagridview" **không phải** control của Word.
- Bảo vệ form: **Developer → Restrict Editing** (Filling in forms).

**Mail Merge (trộn thư / phối thư)** – cần **2 file**: **tài liệu chính** + **file danh sách dữ liệu** (Excel, Word, Access… – **không dùng được PowerPoint**).
1. **Mailings → Start Mail Merge** → Letters.
2. **Select Recipients → Use Existing List** → chọn file dữ liệu.
3. **Insert Merge Field** vào chỗ cần điền; điều kiện "Anh/Chị": **Rules → If…Then…Else**.
4. Lọc bản ghi: **Edit Recipient List → Filter** (ngân hàng đề ghi đáp án là **"Mailings → Rules"**).
5. **Finish & Merge → Edit Individual Documents** → Word tạo file **Letters1.docx**.
- File danh sách là Word: **phía trên bảng không có ký tự nào, không gộp ô**.

## 6. Biên tập cộng tác & bảo vệ tài liệu
<!-- topic: w6 -->

**Track Changes (lần vết)** – **lưu lại thay đổi thêm/xóa/sửa**: **Review → Track Changes** (phím tắt **Ctrl+Shift+E**). Chữ bị xóa hiện **gạch ngang màu đỏ**. Chấp nhận/từ chối: Review → **Accept / Reject**.

**Comment (nhận xét)**: **Review → New Comment** – dùng để **chú thích cho từng đoạn văn bản**.

**Master Document (tài liệu chủ)** = file chứa **liên kết đến các file con (Subdocument)**.
- View → **Outline** → *Show Document* → **Insert** (thêm subdocument) / **Unlink** (gỡ liên kết).

**Mật khẩu** – phân biệt 2 loại:
| Mục đích | Cách làm |
|---|---|
| **Không cho mở/đọc** | File → Info → Protect Document → **Encrypt with Password** – hoặc Save As → Tools → General Options → **Password to open** |
| **Không cho sửa** | Save As → Tools → General Options → **Password to modify** – hoặc Review → **Restrict Editing** |
- Chữ ký điện tử: **Insert → Signature Line**.

## 7. Phân đoạn (Section), trang & in ấn
<!-- topic: w7 -->

**Section** = các phần **định dạng khác nhau** (hướng trang, lề, header/footer, số cột…) trong cùng tài liệu.
- Tạo: **Page Layout → Breaks → Section Breaks**: *Next Page* (sang trang mới), **Continuous** (**cùng trang**), Even/Odd Page. "MasterPage" **không phải** kiểu ngắt.
- Xem/xóa section break: **View → Draft** (hoặc bật ¶ Show/Hide) → chọn dấu ngắt → Delete.
- Header/footer khác nhau giữa các section: trong Header → bỏ **Link to Previous**; trang đầu khác: **Different First Page**; chẵn lẻ khác: **Different Odd & Even Pages**.
- Số trang từng phần: Insert → Page Number → **Format Page Numbers** → *Start at* / *Continue from previous section*.

**Thiết lập trang**: Page Layout → **Margins** (lề), **Orientation** (hướng), **Size → A4** (khổ giấy).

**In ấn**
- In: **File → Print** (Ctrl+P); in 3 bản: ô **Copies = 3**; in trang hiện tại: *Print Current Page* hoặc gõ số trang vào ô **Pages**. "File → Print Preview" là **cách sai** (Word 2010 không có).
- Xem tài liệu đang chờ in: **Devices and Printers** → chuột phải máy in → **See what's printing**; hủy: chọn tài liệu → **Cancel**.
- File **.docx** đọc được bởi **Word 2007 và 2010** trở lên.
