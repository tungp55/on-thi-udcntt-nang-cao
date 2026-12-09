## 1. Môi trường, lưu file & bảo mật
<!-- topic: x1 -->

**Hiển thị** – thẻ **View → Show**: tick/bỏ **Formula Bar**, **Gridlines** (đường lưới), **Headings** (tiêu đề cột A,B,C và dòng 1,2,3). Ẩn lưới khi in: Page Layout → Sheet Options → Gridlines → bỏ **Print**.

**Phím tắt hay hỏi**: **Ctrl+B** chữ đậm · **Alt+Enter** xuống dòng trong ô · **Shift+F11** chèn sheet mới · **Ctrl+1** Format Cells · **Ctrl+`** hiện công thức.

**Header & Footer**: **Insert → Header & Footer** (nằm trong cửa sổ **Page Setup**). In nhiều trang → Header/Footer xuất hiện ở **tất cả các trang**. Tổng số trang: **Number of Pages** (&[Pages]).

**Lưu file (Save As → Save as type)**
| Định dạng | Chọn |
|---|---|
| CSV | **CSV (Comma delimited) (*.csv)** |
| PDF | **PDF (*.pdf)** |
| Template | **Excel Template (*.xltx)** |
| Trang web | **Web Page (*.htm, *.html)** |
| Bản cũ | Excel 97-2003 Workbook (*.xls) |

**Bảo mật**
- Khóa sheet: **Review → Protect Sheet** (đặt mật khẩu); mở: **Unprotect Sheet**.
- Cho phép sửa một vùng trong sheet bị khóa: **Review → Allow Users to Edit Ranges**.
- **Ẩn công thức**: chọn ô → **Format Cells → Protection → tick Hidden** → rồi **Protect Sheet** (công thức bị ẩn trên **Formula Bar**). Bỏ ẩn: bỏ tick Hidden.
- Ô mặc định đều **Locked**; muốn cho nhập ô nào thì bỏ Locked ô đó trước khi Protect.

## 2. Định dạng & thao tác bảng tính
<!-- topic: x2 -->

**Kiểu dáng**: định dạng nhanh vùng ô → **Cell Styles**; biến vùng thành bảng có style → **Format as Table**.

**Conditional Formatting (định dạng có điều kiện)** – định dạng **theo giá trị/nội dung ô**: Home → Conditional Formatting → *Highlight Cells Rules / Top-Bottom / Data Bars / New Rule (Use a formula…)*.
- Xóa: Conditional Formatting → **Clear Rules → Clear Rules from Selected Cells**.
- **Không** thể đặt điều kiện dựa vào **định dạng** của ô (VD "nếu chữ đậm thì…") – đây là phát biểu **sai** hay gặp.
- Tô cả dòng theo điều kiện: New Rule → Use a formula → `=$D3=1` (khóa cột).

**Custom Number Format** (Ctrl+1 → Number → Custom)
- Ngày 2016/09/30 → **yyyy/mm/dd**. Mã vùng luôn có số 0 đầu (3 chữ số) → **000**.
- 22:15 với **h:mm AM/PM** → **10:15 PM**. Thêm chữ: `#,##0 "đồng"`.

**Đặt tên vùng (Name)** – Name = tên đại diện cho một hoặc nhiều ô.
- Đặt: **Formulas → Define Name** (hoặc gõ vào Name Box). Xóa: **Name Manager → Delete**. Đi tới vùng: **Go To** (F5).
- Tên **không được chứa dấu cách** (phát biểu "cho phép chứa space" là **sai**).

**Paste Special** (Ctrl+Alt+V)
- **Values**: chỉ dán **giá trị** (bỏ công thức). **Formats**: chỉ dán **định dạng**. **Transpose**: **đổi hàng ↔ cột**.
- Phép toán: **Add, Subtract, Multiply, Divide** (không có SQRT). Lấy **ô đích (op) ô nguồn**: A1=3 copy sang A2=6 với Multiply → **18**; C1=9 → C2=11 với Add → **20**; D1=15 → D2=5 với Divide → ngân hàng chọn **3** (thực tế Excel ra 5/15 ≈ 0,33 – khi thi chọn theo ngân hàng).

**Cửa sổ, sheet**
- Chia màn hình: **View → Split** (bỏ: **double-click** thanh chia). Chia dọc: *Vertical split box*.
- Sao chép/di chuyển sheet: chuột phải tab → **Move or Copy**; kéo thả copy: giữ **Ctrl**.
- Ẩn/hiện dòng, cột: **Home → Format → Hide & Unhide**.

## 3. Hàm & công thức
<!-- topic: x3 -->

**Tham chiếu**
- Vùng A2 đến A10: **A2:A10**. **Tuyệt đối** `$A$1`, **tương đối** `A1`, **hỗn hợp** `$A1` / `A$1` (kết hợp tương đối + tuyệt đối, **bắt buộc có ký tự $**). Đổi nhanh: **F4**.
- **Tham chiếu 3 chiều** (cùng ô qua nhiều sheet): `=SUM(BT1:BT5!B2)`.

**Hàm dò tìm** – mẫu phải thuộc:
- `VLOOKUP(giá trị dò, bảng dò, **thứ tự cột** lấy dữ liệu, kiểu dò)` – bảng **dọc**.
- `HLOOKUP(giá trị dò, bảng dò, **thứ tự dòng**, kiểu dò)` – bảng **ngang**.
- Kiểu dò **0/FALSE = chính xác**; 1/TRUE = gần đúng (bảng phải sắp xếp tăng).
- Lỗi hay gặp: số thứ tự cột/dòng (thành phần 3) **lớn hơn** số cột/dòng của bảng → sai. VD `HLOOKUP(A4,A10:D12,5,TRUE)` sai ở **thành phần 3** (bảng chỉ 3 dòng).

**Hàm IF lồng nhau** (hàm trong hàm = **hàm lồng nhau**) – đọc từ trái sang, gặp điều kiện đúng là dừng:
- A1=17: `IF(A1<6,"THIẾU NHI",IF(A1<18,"THIẾU NIÊN",…))` → **THIẾU NIÊN**.
- A1=500: `IF(A1>=1000,…,IF(A1<100,"Nhỏ","Không lớn"))` → **Không lớn**. A2=45 với thang 89/79/69/59 → **F**.

**Hàm văn bản**: `CONCATENATE` **nối chuỗi** (`=CONCATENATE("XIN"," ","CHÀO")` → **XIN CHÀO**; với "" → **MSEXCEL**). `TRIM` **bỏ khoảng trắng thừa**, chỉ giữ 1 dấu cách giữa các từ. LEFT/RIGHT/MID, LEN, UPPER/LOWER/**PROPER**.

**Hàm tài chính**
- **FV**: giá trị tương lai – tổng tiền nhận được khi gửi định kỳ với lãi suất cố định.
- **PMT**: số tiền **trả định kỳ** cho khoản vay lãi suất cố định.
- **NPV**: **giá trị hiện tại ròng** của khoản đầu tư.
> <span class="lbl warn">Lưu ý</span> Trong **ngân hàng đề**, đáp án của PMT và NPV **bị tráo** (PMT ↔ "giá trị hiện tại ròng", NPV ↔ "số tiền trả định kỳ"). Khi thi trắc nghiệm, chọn **theo ngân hàng**; khi làm thực tế, nhớ đúng như trên.

**Hàm CSDL**: `DSUM` = **tổng có điều kiện**; cú pháp chung `=DCOUNT(vùng dữ liệu, tên trường cần tính, vùng tiêu chuẩn)` (DMAX, DMIN, DAVERAGE tương tự).

**Công thức mảng** – nhập xong bấm **Ctrl+Shift+Enter**.
- Tích A1:A5 × B1:B5 ra C1:C5: bôi đen **C1:C5** → `=A1:A5*B1:B5` → Ctrl+Shift+Enter.
- `=SUM(A1:E1*{1,2,3,4,5})` với A1:E1 = 1..5 → **55**. Mảng `{1,2,3,4;5,6,7,8;9,10,11,12}` cần **3 hàng, 4 cột** (dấu `;` = xuống hàng).

**Tìm & sửa lỗi công thức** (Formulas → Formula Auditing)
- **Trace Precedents**: tìm các ô **tạo nên** công thức hiện tại. **Trace Dependents**: tìm các ô **dùng** ô hiện tại.
- **Error Checking → Trace Error**: tìm ô gây lỗi (VD #REF!). Hiện tất cả công thức: **Formulas → Show Formulas** = **Ctrl+`**.

## 4. Biểu đồ nâng cao
<!-- topic: x4 -->

**Chọn loại biểu đồ** (hay hỏi):
| Mục đích | Loại |
|---|---|
| So sánh giữa các năm | **Column** (cột) |
| Biến động theo năm/quý (xu hướng) | **Line** (đường) |
| Thay đổi theo thời gian, nhấn mạnh **tổng** | **Area** (vùng) |
| Cột nằm ngang | **Bar** |
| Tỷ lệ phần trăm các thành phần | **Pie** |
| Biểu đồ nhỏ **trong 1 ô** | **Sparklines** |

- **Biểu đồ kết hợp** (cột + đường): để **làm rõ nhiều kiểu thông tin** trong 1 biểu đồ. Cách: chọn 1 series → **Change Series Chart Type** → Line.
- **Trục thứ 2**: chuột phải series → **Format Data Series → Series Options → Secondary Axis** (dùng khi các series chênh nhau nhiều về độ lớn).
- Đổi loại biểu đồ: **Change Chart Type**. Xóa series: chọn series → **Delete**.
- Đổi tỷ lệ trục: chọn trục → **Format Axis → Minimum/Maximum (Bounds)**; đảo chiều: **Values in reverse order**. Đổi đơn vị hiển thị (nghìn, triệu) mà không đổi dữ liệu nguồn: **Display units**.
- Ảnh làm nền/ảnh trong cột: **Format → Shape Fill → Picture**.
- Di chuyển tiêu đề, chú thích (legend), nhãn dữ liệu: **click chọn rồi kéo**.

## 5. Liên kết & dữ liệu ngoài
<!-- topic: x5 -->

- Chèn link: **Insert → Hyperlink** (Ctrl+K); sửa: chuột phải → **Edit Hyperlink**; xóa: **Remove Hyperlink**. Hàm: `=HYPERLINK("https://…","Tên hiển thị")`.
- Liên kết giữa 2 workbook: dữ liệu đích **thay đổi theo workbook nguồn**. Cú pháp: `=[Book2.xlsx]Sheet1!$A$1`.
- **Import file text**: dữ liệu phải **chia cột bằng dấu phân cách** (tab, phẩy, cách…): Data → **From Text** → Delimited.
- **XML**: cần bật thẻ **Developer** → **Import** (nhập) / **Export** (xuất XML Data).

## 6. Phân tích & thao tác dữ liệu
<!-- topic: x6 -->

**Pivot Table (bảng trụ xoay)** – tổng hợp, phân tích nhanh.
- Tạo: **Insert → PivotTable**. Có thể nối nguồn **ngoài** (Access, SQL Server) – **Có**.
- Đổi nguồn: **Analyze/Options → Change Data Source**. Làm mới: **Refresh**. Xóa: **Select → Entire PivotTable → Delete**. Lọc trực quan: **Insert Slicer**.

**Sắp xếp**: **Data → Sort**. **A→Z tăng dần**, Z→A giảm dần. Nhiều tiêu chí: trường **đầu tiên** trong danh sách được ưu tiên trước. Thứ tự riêng: Order → **Custom List**.

**Advanced Filter (lọc nâng cao)** – vùng điều kiện:
- **AND** → điều kiện đặt **trên cùng 1 hàng** (VD Lương >500000 và <700000: 2 cột "Lương" cùng hàng).
- **OR** → đặt **ở 2 hàng khác nhau**.

**Subtotal (tổng con)** – mỗi cột phải có **nhãn ở ô đầu**, dữ liệu **đã sắp xếp** theo cột nhóm. Xóa: Subtotal → **Remove All**. Hàm: `=SUBTOTAL(9, A1:A4)` (9 = SUM).
**Outline (Group)**: **giới hạn lượng dữ liệu hiển thị**; **+** mở rộng, **−** thu gọn.

**Data Validation (kiểm tra hợp lệ)** – **giới hạn kiểu/giá trị được nhập** vào ô; Data → Data Validation.
- Thẻ **Settings** (điều kiện) · **Input Message** (thông báo khi chọn ô) · **Error Alert** (cảnh báo lỗi + **icon** Stop/Warning/Information).

## 7. Ghi chú, lần vết & cộng tác
<!-- topic: x7 -->

- **Comment**: Review → **New Comment**; xóa: Review → **Delete**; hiện tất cả: **Show All Comments** (một cái: chuột phải → Show/Hide Comments).
- **Track Changes** (ghi lại thay đổi khi nhiều người cùng sửa): **Review → Track Changes → Highlight Changes**; điều kiện trước: **Share Workbook**. Xem lịch sử ở sheet mới: tick **List changes on a new sheet**. Duyệt: **Accept/Reject Changes**.
- Trộn các bản sao bảng tính: **Compare and Merge Workbooks**.
