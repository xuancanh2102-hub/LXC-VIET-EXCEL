# Ma trận khoảng cách chức năng LXC VIET EXCEL so với Microsoft Excel

> Đây là tài liệu kiểm toán phạm vi, không phải tuyên bố sản phẩm đã đạt tương đương Excel. Trạng thái phải được cập nhật bằng kết quả CI và kiểm thử workbook thực tế.

## 1. Dung lượng không phải thước đo tương đương

Không đặt mục tiêu làm bộ cài đạt 4 GB bằng cách thêm dữ liệu hoặc thư viện không dùng. Kích thước phụ thuộc runtime, thư viện, tài nguyên, kiến trúc đóng gói và thành phần dùng chung; nó không chứng minh số hàm công thức, khả năng giữ định dạng hay độ ổn định.

Khi phát hành, cần ghi riêng:
- Kích thước file EXE.
- Kích thước Setup EXE.
- Dung lượng sau cài đặt trên đĩa.
- Danh sách thư viện/runtime được đóng gói.
- Thành phần tùy chọn và thành phần nào được dùng thật.

Không được tăng kích thước bằng file đệm, dữ liệu giả hoặc dependency không được sử dụng.

## 2. Quy ước trạng thái

- **Đã có mã và test:** Có triển khai và test tự động cụ thể; vẫn cần kiểm thử workbook thực tế trước khi cam kết rộng.
- **Một phần:** Có chức năng cơ bản, chưa đủ hành vi hoặc chưa bao phủ các trường hợp biên của Excel.
- **Chưa xác minh:** Có đường mã hoặc mô tả, nhưng chưa có fixture/test đáng tin để chứng minh.
- **Chưa triển khai:** Không có chức năng tương ứng đủ dùng.

## 3. Ma trận hiện trạng

| Nhóm | Hiện trạng | Giới hạn cần xử lý |
|---|---|---|
| Giao diện lưới, tiêu đề hàng/cột, cuộn và vùng chọn | Một phần; đang kiểm thử tích hợp Tk trên Windows | Cần xác nhận chọn bằng chuột, phím, cuộn, vùng ngoài màn hình, độ phân giải khác nhau |
| Sửa ô, Formula Bar, Name Box | Một phần | Commit/cancel, focus, chuyển sheet khi đang sửa, paste nhiều ô và undo phải nhất quán |
| Định dạng ô/vùng | Một phần | Font, cỡ chữ, màu chữ/nền, căn lề, format số, border, merge và clipboard cần test end-to-end |
| Sheet, Undo/Redo | Một phần | Lịch sử có giới hạn; cần kiểm tra mọi lệnh và khôi phục sau lỗi/đóng ứng dụng |
| Engine công thức | Một phần | Đã có nhóm hàm cơ bản; nhánh thử nghiệm mở rộng text, rounding, statistics, date/time và SUMPRODUCT; chưa phải engine Excel |
| Tính toán phụ thuộc | Một phần | Cần dependency graph, cập nhật theo thứ tự, phát hiện vòng lặp, tính lại khi sửa/dán/xóa/đổi sheet |
| XLSX | Một phần | Chỉ xác minh tập tính năng phổ biến; chưa bảo đảm lossless với extension, embedded object, external connection, pivot cache và phần mở rộng riêng |
| XLSM | Chưa xác minh đầy đủ | keep_vba chỉ giữ VBA dạng dữ liệu nhị phân; cần fixture có vbaProject.bin để thử round-trip. LXC không thực thi VBA |
| XLS 97–2003 | Hạn chế | Luồng đọc/ghi dữ liệu giá trị không tương đương bảo toàn công thức, style, chart và object của Excel cũ |
| CSV | Một phần | Tệp phẳng, một sheet tại một thời điểm; không lưu công thức, format, nhiều sheet hay chart |
| ODS | Chưa xác minh trong pipeline hiện tại | Cần suite interoperability thực sự gọi LibreOffice/ứng dụng độc lập; không tính là đạt chỉ vì cài LibreOffice |
| Chart | Một phần | Có đường tạo chart trong workbook; hiển thị, chọn, sửa và tương tác chart trực tiếp trong lưới chưa tương đương Excel |
| AutoFilter/sort/remove duplicates | Một phần | Cần dropdown filter theo từng cột, điều kiện text/number/date, nhiều tiêu chí và trạng thái filter |
| Freeze Panes | Một phần/chưa xác minh UI | Cần xác minh hàng/cột bị cố định thật khi cuộn và lưu/mở lại |
| PivotTable/PivotChart | Chưa triển khai tương đương | Cần pivot cache, field layout, aggregation, refresh, grouping, slicer và round-trip |
| Power Query / Get & Transform | Chưa triển khai | Cần connector, query editor, transform steps, refresh và xử lý credentials |
| Data Model / Power Pivot / DAX | Chưa triển khai | Cần mô hình quan hệ, engine dữ liệu và DAX; không thể thay bằng vài hàm bảng tính |
| VBA runtime / Macro | Chưa triển khai | Không chạy hoặc chỉnh sửa macro VBA; bảo toàn file macro không đồng nghĩa hỗ trợ macro |
| Add-ins, external links, data refresh | Chưa xác minh/thiếu | Cần cơ chế liên kết ngoài, cập nhật nguồn dữ liệu và hệ sinh thái extension |
| Đồng tác giả thời gian thực | Chưa triển khai | Cần máy chủ, đồng bộ, xung đột chỉnh sửa, quyền và lịch sử |
| In, Page Layout, PDF | Một phần | Cần kiểm tra print area, page break, repeat rows, scaling, headers/footers, margin và PDF nhiều trang |
| Workbook lớn | Chưa đủ bằng chứng | 10.000 assertion/round-trip stress không thay thế benchmark workbook hàng trăm nghìn hoặc hàng triệu dòng |
| Recovery/autosave/bảo vệ tệp | Chưa xác minh đầy đủ | Cần crash recovery, autosave, file lock, password protection, corrupt-file handling và cảnh báo mất dữ liệu |
| Accessibility và bàn phím | Chưa xác minh | Cần kiểm thử focus order, screen reader, keyboard-only và zoom/contrast |

## 4. Công thức: phạm vi cần mở rộng

Nhánh engine hiện thử nghiệm bổ sung các nhóm:
- Văn bản/thông tin: COUNTBLANK, ISBLANK, ISNUMBER, ISTEXT, ISLOGICAL, EXACT, PROPER, VALUE, MID, FIND, SEARCH, SUBSTITUTE, REPLACE, REPT.
- Làm tròn/số học: ROUNDUP, ROUNDDOWN, CEILING, FLOOR, QUOTIENT, MROUND, LARGE, SMALL; sửa quy tắc ROUND tại điểm giữa.
- Thống kê: VAR, STDEV, VARP, STDEVP, SUMPRODUCT.
- Ngày/giờ: DATE, TIME, YEAR, MONTH, DAY, HOUR, MINUTE, SECOND, TODAY, NOW, WEEKDAY.

Đây chỉ là tập con bổ sung. Các nhóm còn thiếu hoặc chưa xác minh gồm:
- Lookup/reference: VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, XMATCH, OFFSET, INDIRECT.
- Logic hiện đại: IFS, SWITCH, XOR, LET, LAMBDA.
- Mảng động: FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, TAKE, DROP, CHOOSECOLS, CHOOSEROWS.
- Tài chính, ngày/giờ nâng cao, thống kê, kỹ thuật và tương thích lỗi Excel.
- Named ranges/tables structured references, external workbook references, iterative calculation, volatile functions và dependency recalculation.
- Đối chiếu hành vi coercion, wildcard, locale, dấu thập phân, dấu phân cách đối số và error propagation với Excel.

Mỗi hàm mới phải có test: số dương/âm, số 0, ô trống, text, lỗi, tham chiếu vùng, locale và công thức lồng nhau. Không chỉ thêm tên hàm để tăng số lượng.

## 5. Thứ tự nâng cấp

### P0 — Ổn định thao tác cốt lõi
1. Chọn một ô/vùng bằng chuột và bàn phím.
2. Sửa ô, Formula Bar, commit/cancel, double-click, F2 và focus.
3. Định dạng một ô và vùng; xác nhận bằng việc lưu file rồi mở lại.
4. Sheet tabs, add/delete/rename/switch, undo/redo.
5. Copy/cut/paste vùng, fill, clear, find/replace.
6. Mở/lưu workbook không mất dữ liệu; backup/recovery.

### P1 — Nâng engine tính toán
1. Parser công thức riêng, không thực thi Python.
2. Dependency graph và recalculation theo thứ tự.
3. Error model tương thích Excel; vòng lặp và circular reference có kiểm soát.
4. Bổ sung lookup, date/time, financial, statistical, text, logical và array functions.
5. Differential tests so sánh kết quả với Excel/LibreOffice trên cùng fixtures.

### P2 — Tương thích tệp
1. Bộ fixture XLSX đa sheet với styles, tables, chart, images, comments, validation, conditional formatting, merged cells, freeze panes, filters, hyperlinks và named ranges.
2. XLSM fixture có VBA project thật; kiểm tra byte/hash phần macro trước-sau.
3. XLS/ODS fixture và bảng giới hạn mất mát rõ ràng.
4. Kiểm tra round-trip: mở → sửa → lưu → mở lại → đối chiếu nội dung và cấu trúc ZIP/XML.
5. Không làm mất âm thầm thành phần chưa hỗ trợ; cảnh báo trước khi lưu nếu cần.

### P3 — Công cụ dữ liệu và trực quan hóa
1. AutoFilter dropdown và tiêu chí nhiều cột.
2. Chart hiển thị và chỉnh sửa trong lưới.
3. PivotTable/PivotChart với refresh.
4. Import/export và kết nối dữ liệu.
5. Power Query/Data Model chỉ triển khai khi có kiến trúc phù hợp, không giả lập nút lệnh.

### P4 — Hoàn thiện sản phẩm
1. Benchmark workbook lớn và sử dụng bộ nhớ.
2. In/PDF và page layout.
3. Autosave, recovery, file locking và kiểm thử crash.
4. Accessibility, đa ngôn ngữ, scale màn hình và keyboard-only.
5. Cài đặt/gỡ cài đặt, cập nhật, kiểm tra chữ ký và thành phần đóng gói.

## 6. Cổng chất lượng trước phát hành

Không phát hành chỉ dựa vào số lượng test hay kích thước bộ cài. Tối thiểu phải đạt:
1. Tất cả suite bắt buộc có kết quả **pass**; không tính skipped/cancelled là đạt.
2. Kiểm thử Tk end-to-end trên Windows cho các thao tác chính.
3. Build EXE và Setup thành công; mở được cửa sổ thật và tạo screenshot.
4. Mở-sửa-lưu-mở lại fixture XLSX/XLSM/CSV và kiểm tra không mất dữ liệu ngoài giới hạn đã công bố.
5. Có kết quả đối chiếu công thức với engine độc lập.
6. Có báo cáo kích thước EXE, Setup, dung lượng cài đặt và danh sách dependency thực tế.
7. README/ma trận hỗ trợ khớp với code và test; không tuyên bố ngang hàng Excel cho tính năng chưa hoàn thành.

## 7. Dữ liệu cần cho kiểm thử thực tế

Sau khi các test tự động ổn định, cần thêm một bộ workbook mẫu đã loại bỏ dữ liệu nhạy cảm, gồm:
- Workbook kế toán/bán hàng có công thức lồng nhau, nhiều sheet và định dạng số.
- Workbook có chart, table, filter, conditional formatting, validation và merged cells.
- Workbook XLSM có macro thật nếu cần kiểm tra bảo toàn VBA.
- Workbook lớn đại diện cho dữ liệu thực tế, có số dòng/cột và công thức biết trước.

Kết quả từng fixture phải ghi: mở thành công, thành phần nhận diện, thành phần giữ được, thành phần mất/biến đổi, thời gian mở/tính/lưu và lỗi. Chỉ những phần đã đo được mới được đánh dấu hỗ trợ.
