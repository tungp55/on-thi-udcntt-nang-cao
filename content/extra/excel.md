## Kỹ năng chung cho 10 đề Excel
<!-- tags: x-filter, x-chart, x-sort -->

Các đề này là **trình độ A (cơ bản)** của CĐKT Cao Thắng – rất tốt để luyện VLOOKUP/HLOOKUP/IF/SUMIF trước khi làm đề nâng cao. Bài mẫu có sẵn công thức đáp án (tải ở dưới mỗi đề).

**Rút trích (Advanced Filter)** – dùng ở câu "Rút trích danh sách…":
1. Tạo **vùng điều kiện** ở chỗ trống: dòng 1 là **tên cột y hệt** tiêu đề bảng, dòng dưới là điều kiện.
   - Điều kiện **VÀ** (AND): viết trên **cùng một dòng**. VD `PHÁI = Nam` và `NĂM SINH <=1985` → 2 ô cạnh nhau cùng hàng.
   - Điều kiện **HOẶC** (OR): viết trên **hai dòng khác nhau**.
   - Điều kiện "chứa chữ": `*khô*`. Khoảng giá trị: lặp tên cột 2 lần (`>=200` và `<=300` cùng dòng).
2. Chọn bảng dữ liệu (kể cả tiêu đề) → *Data → Advanced* → **Copy to another location** → *Criteria range* = vùng điều kiện → *Copy to* = ô trống bên dưới → OK.

**Biểu đồ**: chọn vùng thống kê (cả nhãn) → *Insert → Column/Bar/Pie* → *Layout (Chart Tools)* thêm Chart Title, Data Labels.

**Sắp xếp nhiều cột**: chọn bảng → *Data → Sort* → *Add Level* cho cột thứ 2.

**Kẻ khung, tô nền**: *Home → Borders → All Borders*; *Fill Color*.

## Đề 01 – Kết quả thi chạy việt dã
<!-- tags: x-if, x-vlookup, x-time, x-sort, x-dfunc, x-filter, x-chart -->

**Yêu cầu:** (1) Ký tự đầu Mã số → Nội dung thi (M = Maraton, B = Đi bộ 20km, C = Chạy 10000m). (2) Ký tự đầu + **Phái** → giờ Xuất phát (tra bảng 2 chiều). (3) Thành tích = Về đích − Xuất phát. (4) Kẻ khung, tô nền bảng phụ. (5) Sắp xếp theo Nội dung thi rồi Thành tích. (6–7) Thành tích Maraton **cao nhất/thấp nhất** của Nam và Nữ. (8) Rút trích VĐV **Nam** có **năm sinh ≤ 1985**. (9) Biểu đồ **Bar** thống kê.

### Các bước
1. **Nội dung thi**: `=VLOOKUP(LEFT(A4,1),$A$16:$B$18,2,0)` (bảng phụ: Mã | Tên nội dung | Nữ | Nam) hoặc IF lồng `=IF(LEFT(A4,1)="M","Maraton",IF(LEFT(A4,1)="B","Đi bộ 20km","Chạy 10000m"))`.
2. **Xuất phát** (tra 2 chiều theo mã và phái): `=INDEX($A$15:$D$18,MATCH(LEFT(A4,1),$A$15:$A$18,0),MATCH(C4,$A$15:$D$15,0))` hoặc `=IF(C4="Nam",VLOOKUP(LEFT(A4,1),$A$16:$D$18,4,0),VLOOKUP(LEFT(A4,1),$A$16:$D$18,3,0))`. Định dạng `h:mm`.
3. **Thành tích**: `=Về_đích − Xuất_phát` (VD `=H4-F4`), định dạng `h:mm`.
4. **Cao nhất/thấp nhất có điều kiện**: tạo vùng điều kiện (VD `Nội dung thi = Maraton`, `Phái = Nam`) rồi `=DMAX(bảng,"Thành tích",vùng_ĐK)` / `=DMIN(...)`. (Excel 2019+: `=MAXIFS(G4:G12,E4:E12,"Maraton",C4:C12,"Nam")`.)
5. Sắp xếp: *Data → Sort* → Nội dung thi (A→Z) → *Add Level* → Thành tích (Smallest→Largest).
6. Rút trích: vùng ĐK `Phái | Năm sinh` / `Nam | <=1985` → *Data → Advanced*.
7. Biểu đồ: chọn bảng thống kê → *Insert → Bar*.

## Đề 02 – Học phí
<!-- tags: x-if, x-hlookup, x-sumif, x-format, x-filter, x-chart -->

**Yêu cầu:** (1) Học phí theo Bảng giá học phí (theo lớp THA/THB/KTV). (2) Giảm theo bảng Miễn giảm (theo đối tượng), **nữ giảm thêm 5%**. (3) Tiền đóng = Học phí − Giảm. (4) Tổng. (5) Kẻ khung, tô nền. (6) Định dạng Học phí `#,##0`, Tiền đóng `#,##0 "đồng"`. (7) Thống kê tổng tiền đóng theo lớp. (8) Rút trích HV lớp **THA** **có được giảm**. (9) Biểu đồ **Pie**.

### Các bước
1. **Học phí** (G2): `=VLOOKUP(F2,bảng_giá,2,0)` hoặc `=IF(F2="THA",300000,IF(F2="THB",500000,1200000))`.
2. **Giảm** (H2): `=IF(D2="Nam",HLOOKUP(E2,$G$14:$I$15,2,0),HLOOKUP(E2,$G$14:$I$15,2,0)+5%)*G2`.
3. **Tiền đóng**: `=G2-H2`; tổng `=SUM(...)`.
4. Định dạng: *Ctrl+1 → Custom* → `#,##0` và `#,##0 "đồng"`.
5. Thống kê: `=SUMIF($F$2:$F$10,"THA",$I$2:$I$10)` (tương tự THB, KTV).
6. Rút trích: vùng ĐK `Lớp | Giảm` / `THA | >0` (cùng dòng = VÀ).
7. *Insert → Pie* cho bảng thống kê.

## Đề 03 – Cước điện thoại
<!-- tags: x-hlookup, x-time, x-if, x-and, x-sumif, x-filter -->

**Yêu cầu:** (3–4) 2 ký tự cuối Mã cuộc gọi + Bảng giá (ngang) → Dịch vụ, Giá. (5) Thành tiền, **giây lẻ tính thành 1 phút**. (6) Phải trả: gọi **7h–23h không giảm**, ngoài giờ **giảm 10%**. (7) Thống kê thành tiền theo dịch vụ. (8) Rút trích cuộc gọi **thứ bảy, chủ nhật**.

### Các bước
1. **Dịch vụ** (C3): `=HLOOKUP(RIGHT(B3,2),$B$14:$D$16,2,0)`; **Giá** (D3): `=HLOOKUP(RIGHT(B3,2),$B$14:$D$16,3,0)`.
2. **Thành tiền** (G3) – thời lượng F3 dạng giờ: `=IF(SECOND(F3)>0,MINUTE(F3)+1,MINUTE(F3))*D3` (nếu gọi > 1 giờ: `=ROUNDUP(F3*24*60,0)*D3`).
3. **Phải trả** (H3): `=IF(AND(HOUR(E3)>=7,HOUR(E3)<23),G3,G3*90%)`.
4. Thống kê: `=SUMIF($C$3:$C$11,"Nội hạt",$H$3:$H$11)`…
5. Rút trích thứ 7, CN: thêm cột phụ `=WEEKDAY(ngày)` (7 = thứ bảy, 1 = CN) → ĐK 2 dòng (HOẶC): `7` / `1`.

## Đề 04 – Vé máy bay
<!-- tags: x-if, x-vlookup, x-text, x-round, x-countif, x-filter -->

**Yêu cầu:** (3) Ký tự cuối Mã vé: E → Phổ thông, B → Thương gia. (4) 2 ký tự đầu + Bảng giá → Tuyến bay. (5) Giá vé: ký tự thứ 4 = 1 → **một chiều**, = 2 → **khứ hồi**. (6) Phụ thu: hành lý **> 20kg** → mỗi kg vượt × 1% giá vé; làm tròn số nguyên. (7) Thống kê lượt khách một chiều/khứ hồi theo tuyến. (8) Rút trích khách đi **Bắc Kinh một chiều**.

### Các bước
1. **Hạng** (D3): `=IF(RIGHT(A3,1)="E","Phổ thông","Thương gia")`.
2. **Tuyến bay** (C3): `=VLOOKUP(LEFT(A3,2),$A$15:$D$17,2,0)`.
3. **Giá vé** (E3): `=VLOOKUP(LEFT(A3,2),$A$15:$D$17,IF(MID(A3,4,1)="1",3,4),0)`.
4. **Phụ thu** (G3): `=ROUND(IF(F3>20,(F3-20)*E3*1%,0),0)` (*số kg vượt* = F3 − 20).
5. **Thống kê**: một chiều tuyến BK: `=COUNTIFS($C$3:$C$11,"Bangkok",$A$3:$A$11,"???1*")` (ký tự thứ 4 = 1); khứ hồi dùng `"???2*"`. (Ký tự `?` = 1 ký tự bất kỳ.)
6. Rút trích: ĐK `Mã số vé` = `BJ?1*` (hoặc cột Tuyến bay = Bắc Kinh và cột phụ chiều = 1).

## Đề 05 – Bán nước giải khát
<!-- tags: x-vlookup, x-if, x-sum, x-sumif, x-format, x-filter -->

**Yêu cầu:** (3) Ký tự cuối Số HĐ + Bảng giá → Mặt hàng. (4) Đơn giá: Loại C → giá **Chai**, L → giá **Lon**. (5) Thành tiền, Tổng cộng. (6) Ngày bán `dd/mm/yy`, Thành tiền `#,##0 VND`. (7) Thống kê SL & tiền theo mặt hàng. (8) Rút trích mặt hàng có **SL từ 200 đến 300**.

### Các bước
1. **Mặt hàng** (B4): `=VLOOKUP(RIGHT(E4,1),$A$16:$D$18,2,0)`.
2. **Đơn giá** (G4): `=VLOOKUP(RIGHT(E4,1),$A$16:$D$18,IF(C4="C",3,4),0)`.
3. **Thành tiền**: `=F4*G4`; Tổng cộng `=SUM(H4:H12)`.
4. Định dạng: ngày `dd/mm/yy`; tiền `#,##0 "VND"`.
5. Thống kê: `=SUMIF($B$4:$B$12,"Pepsi",$F$4:$F$12)` và tương tự cho tiền.
6. Rút trích: ĐK cùng dòng `Số lượng >=200` và `Số lượng <=300` (2 cột cùng tên "SỐ LƯỢNG").

## Đề 06 – Bán rau
<!-- tags: x-vlookup, x-text, x-if, x-sumif, x-filter -->

**Yêu cầu:** (3) Ký tự 2–3 Chứng từ + Bảng giá → Loại rau. (4) Giá bán: **> 20 kg giá sỉ**, ngược lại giá lẻ. (5) Vận chuyển theo ký tự cuối: 0 → 0; 1 → 5%; 2 → 10% Thành tiền. (6) Thành tiền, Tổng cộng. (7) Thống kê tổng kg theo loại rau. (8) Rút trích rau **> 50 kg hoặc không phí vận chuyển**.

### Các bước
1. **Loại rau**: `=VLOOKUP(MID(B5,2,2),$A$17:$D$19,2,0)`.
2. **Giá bán**: `=VLOOKUP(MID(B5,2,2),$A$17:$D$19,IF(D5>20,3,4),0)`.
3. **Thành tiền**: `=D5*E5`. **Vận chuyển**: `=F5*CHOOSE(RIGHT(B5,1)+1,0,5%,10%)`. **Tổng cộng**: `=F5+G5`.
4. Thống kê: `=SUMIF($C$5:$C$13,"Cà rốt",$D$5:$D$13)`.
5. Rút trích (HOẶC → 2 dòng): `Số kg >50` / `Vận chuyển =0`.

## Đề 07 – Bánh mứt Tết
<!-- tags: x-hlookup, x-if, x-sumif, x-filter -->

**Yêu cầu:** (3–4) 2 ký tự đầu Số HĐ + Bảng giá (ngang) → Mặt hàng, Giá bán 1 kg. (5) Vận chuyển: SL < 20 → 0; 20 – < 50 → 5%; ≥ 50 → 10% Thành tiền. (6) Thành tiền: SL ≥ 20 kg được **giảm** theo tỷ lệ ở bảng giá. (7) Thống kê theo mặt hàng. (8) Rút trích **bánh chưng > 20 kg hoặc mứt bí ≤ 10 kg**.

### Các bước
1. **Mặt hàng**: `=HLOOKUP(LEFT(B4,2),$C$15:$E$18,2,0)`; **Giá bán**: `=HLOOKUP(LEFT(B4,2),$C$15:$E$18,3,0)`.
2. **Thành tiền**: `=IF(E4>=20,(1-HLOOKUP(LEFT(B4,2),$C$15:$E$18,4,0))*E4*F4,E4*F4)`.
3. **Vận chuyển**: `=IF(E4<20,0,IF(E4<50,H4*5%,H4*10%))`.
4. Rút trích: 2 dòng ĐK: `Bánh chưng | >20` và `Mứt bí | <=10`.

## Đề 08 – Tiết kiệm ngân hàng
<!-- tags: x-text, x-if, x-vlookup, x-sum, x-sumif, x-filter -->

**Yêu cầu:** (3) Ký tự thứ 4 Tài khoản → Kỳ hạn "3/6/9 tháng". (4) Ký tự cuối T → lãi lãnh **trước**, S → lãnh **sau** (tra bảng lãi suất). (5) Tiền lãi. (6) Cộng; tổng các cột. (7) Thống kê tiền gửi theo kỳ hạn. (8) Rút trích TK gửi **≥ 100 triệu và lãnh lãi sau**.

### Các bước
1. **Kỳ hạn**: `=MID(A4,4,1)&" tháng"`.
2. **Lãi suất**: `=VLOOKUP(VALUE(MID(A4,4,1)),$A$17:$C$19,IF(RIGHT(A4,1)="T",2,3),0)` → định dạng `0.00%`.
3. **Tiền lãi**: `=C4*E4`; **Cộng**: `=C4+F4`; tổng `=SUM(...)`.
4. Thống kê: `=SUMIF($D$4:$D$12,"3 tháng",$C$4:$C$12)`.
5. Rút trích (cùng dòng): `Tiền gửi >=100000000` và `Tài khoản *S`.

## Đề 09 – Tivi khuyến mãi
<!-- tags: x-vlookup, x-hlookup, x-text, x-if, x-filter -->

**Yêu cầu:** (3) Ký tự đầu Mã số → Hiệu. (4) 2 ký tự cuối → Kích cỡ. (5) Giá bán theo hiệu và kích cỡ. (6) Hỗ trợ giảm theo hiệu. (7) Tặng theo kích cỡ. (8) Còn lại = Giá bán − Hỗ trợ − Tặng. (9) Rút trích TV **32 inch hoặc giá > 20 triệu**.

### Các bước
1. **Hiệu**: `=VLOOKUP(LEFT(B4,1),$A$16:$F$18,2,0)`; **Kích cỡ**: `=RIGHT(B4,2)`.
2. **Giá bán** (cột giá 21"/32"/40" ở cột 4/5/6 bảng giá): `=VLOOKUP(LEFT(B4,1),$A$16:$F$18,MATCH(VALUE(E4),$D$15:$F$15,0)+3,0)` (hoặc IF lồng theo E4).
3. **Hỗ trợ giảm**: `=VLOOKUP(LEFT(B4,1),$A$16:$F$18,3,0)*F4`.
4. **Tặng**: `=HLOOKUP(VALUE(E4),$D$15:$F$19,5,0)`.
5. **Còn lại**: `=F4-G4-H4`.
6. Rút trích 2 dòng: `Kích cỡ = 32` / `Giá bán >20000000`.

## Đề 10 – Hàng khô
<!-- tags: x-vlookup, x-text, x-if, x-sumif, x-filter -->

**Yêu cầu:** (3) Ký tự 2–3 → Mặt hàng. (4) Giá bán: **≥ 10 kg giá sỉ**, ngược lại giá lẻ. (5) Thành tiền. (6) Vận chuyển theo ký tự cuối 0/1/2 → 0/5%/10%. (7) Tổng cộng. (8) Thống kê kg theo mặt hàng. (9) Rút trích mặt hàng **tên có chữ "khô" hoặc < 10 kg**.

### Các bước
1. **Mặt hàng**: `=VLOOKUP(MID(B3,2,2),$A$15:$D$17,2,0)`.
2. **Giá bán**: `=VLOOKUP(MID(B3,2,2),$A$15:$D$17,IF(E3>=10,3,4),0)`.
3. **Thành tiền** `=E3*F3`; **Vận chuyển** `=G3*CHOOSE(RIGHT(B3,1)+1,0,5%,10%)`; **Tổng** `=G3+H3`.
4. Rút trích 2 dòng: `Mặt hàng = *khô*` / `Số kg <10`.
