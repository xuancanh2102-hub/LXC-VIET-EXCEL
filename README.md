# LXC VIET EXCEL 0.5.8

Ứng dụng bảng tính Windows 10/11 x64, ưu tiên tiếng Việt, có giao diện English và 中文.

## Giao diện và thao tác
- Thanh thương hiệu xanh lam–xanh ngọc có hiệu ứng chuyển sắc, logo LXC, khẩu hiệu và nút đổi ngôn ngữ.
- Thanh địa chỉ ô có thể nhập trực tiếp; thanh công thức, phím tắt và điều hướng ô được tích hợp.
- Thanh điều hướng bên trái, ribbon theo nhóm chức năng, hộp địa chỉ ô, thanh công thức, lưới dữ liệu, tab trang tính và thanh trạng thái.
- Nhập địa chỉ ô như A1 hoặc Z25 để chuyển nhanh; hỗ trợ Ctrl+N, Ctrl+O, Ctrl+S, Ctrl+Shift+S và Ctrl+F.
- Chọn ô, sửa bằng nhấp đúp/F2, nhập công thức, sao chép/dán vùng dữ liệu dạng bảng và di chuyển bằng phím mũi tên.

## Chức năng
- Tạo, mở, lưu, lưu thành, sao lưu/khôi phục, xuất PDF và quản lý trang tính.
- Xử lý XLSX, CSV và định dạng riêng của LXC theo khả năng của bộ máy hiện tại.
- Vùng lưới bảng tính được xử lý trực tiếp trong LXC; bộ cài không tải hoặc cài LibreOffice. Nếu muốn dùng lệnh mở bằng Calc, người dùng có thể cài LibreOffice riêng; chức năng bảng tính nội bộ không phụ thuộc ứng dụng này.
- AutoCAD 2007 được gọi từ máy người dùng nếu đã cài; LXC không phân phối AutoCAD.
- CAD AI được đưa vào thanh bên và Ribbon riêng: hỗ trợ hỏi đáp kỹ thuật, tạo/giải thích AutoLISP tương thích AutoCAD 2007 và mở DWG/DXF qua AutoCAD đã cài. Chưa đọc trực tiếp hình học DWG.
- Trợ lý AI cần Internet và Gemini API key do người dùng tự nhập; ứng dụng hỏi xác nhận trước khi gửi dữ liệu trang tính.
- AI có chế độ đề xuất sửa workbook: chỉ thao tác trên sheet hiện tại, tối đa 50 thao tác/2.000 ô/lần; hỗ trợ ghi giá trị, đặt công thức, xóa nội dung và điền vùng với công thức tự dịch tham chiếu tương đối. Bản xem trước có thể cuộn, hiển thị giá trị cũ/mới; chỉ áp dụng sau xác nhận lần hai và được gom thành một giao dịch Undo.
- Chèn, chọn, di chuyển, đổi kích thước (giữ hoặc bỏ giữ tỷ lệ) và xóa ảnh trong worksheet XLSX; cần kiểm tra lại thao tác kéo thả trên Windows thật.
- Name Manager: tạo, sửa, xóa vùng tên ở phạm vi workbook hoặc worksheet; lưu trong XLSX.
- AutoFit và chỉnh kích thước hàng/cột: tự căn theo nội dung, kéo biên tiêu đề để đổi kích thước; kích thước được ghi vào thuộc tính hàng/cột của XLSX và khôi phục theo từng worksheet khi mở lại.
- Data Validation: tạo quy tắc danh sách, số nguyên, số thập phân, ngày, độ dài văn bản và công thức tùy chỉnh; lưu quy tắc trong XLSX. Giao diện quản lý quy tắc hiện ở mức cơ bản, chưa có dropdown cell renderer tương đương Excel.

## Nâng cấp công thức 0.7.7 — hàm văn bản và kiểm tra lỗi
- Bổ sung LEN, CHAR/UNICHAR, CODE/UNICODE, CLEAN, ISERROR, ISERR, ISNA, NA, TEXTBEFORE và TEXTAFTER cho nhóm công thức phổ biến.
- Nhánh phát triển chỉ chạy kiểm thử Windows chuyên biệt cho phần mới, tái sử dụng mã nguồn hiệu lực đã xác thực; kiểm thử toàn bộ và đóng gói được để dành cho giai đoạn phát hành cuối.

## Nâng cấp công thức 0.7.8 — ngày tháng và ngày làm việc
- Bổ sung DAYS, EDATE, EOMONTH, ISOWEEKNUM, WEEKNUM, NETWORKDAYS và WORKDAY; hỗ trợ loại trừ ngày nghỉ được truyền dưới dạng vùng hoặc giá trị ngày.
- Có bộ kiểm thử Windows chuyên biệt cho tính ngày nhuận, chuyển tháng, tuần ISO, cuối tuần, ngày lễ và tính ngày làm việc lùi.

## Nâng cấp công thức 0.7.9 — tổng hợp nhiều điều kiện
- Bổ sung AVERAGEIFS, MAXIFS và MINIFS với một hoặc nhiều cặp vùng điều kiện/tiêu chí.
- Kiểm tra hình dạng và kích thước các vùng trước khi tính; AVERAGEIFS trả lỗi chia cho 0 khi không có giá trị số phù hợp, MAXIFS/MINIFS trả 0 khi không có kết quả.


## Nâng cấp công thức 0.8.0 — xử lý văn bản nâng cao
- Bổ sung EXACT, TEXTJOIN, SUBSTITUTE, REPLACE, PROPER, REPT, FIND và SEARCH.
- TEXTJOIN hỗ trợ ghép nhiều giá trị/vùng và tùy chọn bỏ qua ô trống; SUBSTITUTE hỗ trợ thay tất cả hoặc lần xuất hiện được chỉ định.
- Kiểm thử Windows chuyên biệt: 6/6 PASS, bao gồm phân biệt hoa/thường, ghép vùng, thay thế theo vị trí, kiểm tra vị trí tìm kiếm và giới hạn đầu vào.
- Đây là một phần mở rộng của thư viện hàm; không đồng nghĩa với hỗ trợ toàn bộ hàm văn bản Excel.

## CSV Import Wizard 0.8.1 — xem trước trước khi nhập
- Bổ sung mục **Nhập CSV** trong nhóm Dữ liệu của Ribbon.
- Xem trước tối đa 100 dòng; tự nhận diện hoặc chọn UTF-8/UTF-16/Windows-1258/Windows-1252.
- Tự nhận diện hoặc chọn dấu phẩy, chấm phẩy, tab, pipe; bật/tắt hàng tiêu đề.
- Chọn kiểu dữ liệu cho từng cột: General, Text, Integer, Decimal, Date, Boolean; hỗ trợ dấu thập phân và giữ nguyên mã định danh có số 0 ở đầu.
- Nhập vào sheet mới, tự tạo tên sheet không trùng, đóng băng hàng tiêu đề và bật AutoFilter.
- Chuỗi CSV có dạng công thức được giữ là văn bản, không tự kích hoạt công thức khi nhập.
- Kiểm thử Windows chuyên biệt: **15/15 PASS** (Python 3.11, Windows CI), gồm UTF-8 BOM, UTF-16, tab/chấm phẩy, tiêu đề trùng, dòng trống, trường nhiều dòng, CRLF, chuyển kiểu, chống công thức CSV và liên kết Ribbon.
- Chưa xác nhận bằng thao tác GUI trực tiếp trên máy người dùng; kiểm thử hiện tại xác nhận logic nhập và kết nối lệnh Ribbon, không phải kiểm thử hiển thị trực quan.

## Worksheet Chart Rendering 0.8.3 — biểu đồ xuất hiện ngay trong lưới

- Lớp vẽ worksheet đọc các đối tượng biểu đồ đã lưu trong workbook XLSX và hiển thị chúng trực tiếp trên canvas, theo vị trí neo của biểu đồ.
- Bản xem trước nội bộ hiện hỗ trợ biểu đồ cột/thanh, đường, vùng và tròn/vành khuyên ở mức hiển thị cơ bản; đọc dữ liệu chuỗi và nhãn danh mục từ vùng ô nguồn.
- Khi cuộn hoặc vẽ lại worksheet, lớp biểu đồ được dựng lại cùng lưới; các biểu đồ không bị cộng dồn bản vẽ cũ.
- Biểu đồ XLSX gốc vẫn là đối tượng openpyxl, không chuyển thành ảnh. Excel tiếp tục có thể chỉnh sửa biểu đồ theo cấu trúc workbook.
- Giới hạn hiện tại: chưa hỗ trợ đầy đủ kéo-thả/đổi kích thước biểu đồ bằng chuột, chọn biểu đồ, chỉnh sửa từng chuỗi/trục/nhãn, chủ đề màu Excel, biểu đồ kết hợp và kiểm tra độ trung thực với mọi workbook thực tế.
- Có bộ kiểm thử Windows chuyên biệt mới cho đọc dữ liệu/anchor, dựng hình canvas, biểu đồ đường và tích hợp lớp vẽ. Chưa có kết quả CI xác nhận ở thời điểm ghi mục này; không xem đây là PASS trước khi workflow chạy thành công.

## AutoFilter Search 0.8.2 — tìm nhanh giá trị trong bộ lọc
- Bổ sung ô tìm kiếm trực tiếp trong hộp thoại Bộ lọc dữ liệu.
- Tìm theo chuỗi con, không phân biệt chữ hoa/chữ thường; hỗ trợ giá trị số và mục trống.
- Danh sách chọn được lọc tức thì; nút Chọn tất cả/Bỏ chọn áp dụng cho danh sách đang hiển thị.
- Giữ nguyên cơ chế áp dụng nhiều điều kiện lọc đã có ở 0.6.1.
- Kiểm thử Windows chuyên biệt: **5/5 PASS**, gồm tìm không phân biệt hoa/thường, tìm số, tìm mục trống, chuỗi tìm rỗng và liên kết callback Ribbon.
- Chưa có mũi tên lọc riêng ở từng tiêu đề cột như Excel; tìm kiếm hiện nằm trong hộp thoại Bộ lọc.

## Giới hạn được công bố
- Lưới ô nội bộ hiển thị nhiều cột hơn trong cùng vùng nhìn, có tiêu đề hàng/cột, đường kẻ ô, cuộn ngang/dọc, chọn ô, sửa trực tiếp, Name Box, Formula Bar và thao tác clipboard cơ bản. Bộ máy công thức và tương thích tệp vẫn đang được phát triển, chưa tương đương toàn bộ Microsoft Excel.
- Chưa có trình xem/chỉnh sửa DWG tích hợp trong cửa sổ LXC; AutoCAD mở riêng.
- AI không hoạt động offline. Khi dùng AI, dữ liệu được gửi tới dịch vụ Gemini theo nội dung xác nhận.
- Name Manager và Data Validation đã có thao tác quản lý cơ bản; Data Validation chưa hiển thị danh sách xổ xuống ngay trong ô như Excel.
- AI Edit hiện chỉ hỗ trợ set_cell, set_formula, clear_cell và fill_range trên sheet đang mở; chưa tự định dạng vùng, tạo biểu đồ, thêm sheet hoặc thao tác hàng loạt không giới hạn. Mỗi kế hoạch tối đa 50 thao tác/2.000 ô. Công thức nội bộ LXC vẫn chỉ hỗ trợ một phần hàm Excel.
- Kiểm thử tự động và kiểm tra cửa sổ Windows giúp phát hiện lỗi khởi động, nhưng không thay thế việc kiểm thử mọi định dạng và thao tác trên máy thực tế.

## Nâng cấp bộ máy công thức — kiểm tra tính toàn vẹn vùng điều kiện
- Các hàm COUNTIF/SUMIF/AVERAGEIF và COUNTIFS/SUMIFS từ chối vùng điều kiện/vùng tính tổng có số ô không khớp, thay vì âm thầm cắt ngắn và trả kết quả sai.
- Bổ sung kiểm thử cho vùng lệch kích thước và các trường hợp tính hợp lệ; lỗi công thức trả về #VALUE! theo cách xử lý lỗi của engine hiện tại.

## Bộ cài Windows
GitHub Actions chỉ phát hành artifact sau khi 8 shard hồi quy, biên dịch ứng dụng, biên dịch bộ cài offline, cài thử/gỡ cài đặt, kiểm tra tiến trình khởi động và kiểm thử tương tác XLSX↔ODS với LibreOffice cài riêng trên máy CI đều đạt. LibreOffice không nằm trong bộ cài LXC. Máy chạy CI là môi trường không tương tác, vì vậy kiểm tra trực quan toàn bộ giao diện vẫn phải thực hiện trên Windows 10/11 thật. Tên artifact: **LXC-VIET-EXCEL-Offline-Setup-<commit-sha>**.


## Bản 0.5.4 — phạm vi tương thích đã kiểm tra
- Lưới nội bộ dùng giới hạn tọa độ Excel XFD / 1.048.576 hàng; chỉ vẽ vùng đang nhìn để tránh tạo hàng triệu widget.
- Mở/lưu XLSX, mở/lưu XLSM bằng chế độ giữ VBA của openpyxl (giữ mã VBA dạng nhị phân, không chỉnh sửa hoặc chạy macro); XLS vẫn là luồng dữ liệu giá trị, không cam kết giữ định dạng/công thức.
- CSV đọc UTF-8, UTF-16 và Windows-1258/1252; tự nhận diện dấu phân cách dấu phẩy, chấm phẩy, tab hoặc pipe. CSV chỉ lưu trang hiện hành.
- Bộ tính công thức nội bộ hỗ trợ số học và một nhóm hàm thông dụng: SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, IFERROR, AND, OR, NOT, ROUND, ABS, SQRT, POWER, MOD, LEFT, RIGHT, UPPER, LOWER, TRIM, CONCAT/CONCATENATE. Đây không phải toàn bộ hàm Excel; chưa hỗ trợ VBA, PivotTable, Power Query, slicer, mô hình dữ liệu hay công thức mảng động.
- Undo/Redo hỗ trợ các thay đổi được ghi nhận trong bộ lịch sử workbook; giới hạn 30 trạng thái gần nhất.
- Kiểm thử tương thích tạo workbook thật và mở/lưu qua phương thức của LXC, kiểm tra nhiều trang tính, công thức, kiểu chữ/màu, ô gộp, Freeze Panes, AutoFilter, Data Validation, Conditional Formatting, Table, Chart, hyperlink, comment, CSV, XLS, XLSM container và LXCVE.


## Bản 0.5.4 — giao diện và trải nghiệm nâng cấp
- Bộ chọn ngôn ngữ có cờ Việt Nam, Vương quốc Anh và Trung Quốc được vẽ bằng vector, màu sắc và trạng thái đang chọn rõ ràng; bố cục tự canh theo chiều rộng banner.
- Bổ sung thanh lệnh nhanh cho tạo/mở/lưu, Undo/Redo, định dạng chữ, căn lề, tiền tệ, phần trăm, màu ô, tự tính tổng và xuất PDF.
- Lưới vẽ theo vùng đang nhìn, hỗ trợ zoom, chọn vùng kéo chuột, sao chép/cắt/dán vùng TSV, phím Tab và Enter, hiển thị kiểu chữ/màu nền/căn lề/định dạng số/ô gộp cơ bản, và menu chuột phải cho trang tính.
- Thêm xác nhận lưu khi có thay đổi trước khi tạo workbook, mở workbook khác hoặc thoát; đặt chế độ tính lại công thức khi mở tệp bằng Excel.
- Đây vẫn là engine bảng tính nội bộ đang phát triển, không phải bản thay thế đầy đủ Excel: chưa cam kết tính tất cả công thức, macro VBA, PivotTable, Power Query, slicer, mô hình dữ liệu, đồng tác giả hoặc giữ mọi extension độc quyền của Excel.


## Bản 0.5.4 — Ribbon theo thẻ và công cụ dữ liệu
- Ribbon chỉ hiển thị nhóm lệnh của thẻ đang chọn, không còn hai hàng nút bị lặp; nhóm lệnh được dịch theo ngôn ngữ đang chọn.
- Bổ sung chèn biểu đồ cột từ vùng dữ liệu, sắp xếp tăng/giảm trong vùng chọn, loại bỏ dòng trùng trong vùng chọn, bật/tắt AutoFilter và cố định hàng/cột tại ô hiện hành.
- Find chuyển tới kết quả đầu tiên; Replace mới ghi thay đổi và tạo trạng thái Undo.
- Khi hiển thị công thức COUNT/COUNTA, ô trống được giữ là rỗng thay vì biến thành số 0.
- Giới hạn vẫn còn: chưa có PivotTable/Power Query/macro VBA thực thi, chưa hỗ trợ tất cả hàm Excel, chưa có lọc dữ liệu tương tác ngay trong lưới và chưa bảo đảm giữ các extension độc quyền hoặc tính năng cộng tác của Excel.


## Bản 0.5.0 — kiểm thử hồi quy và tương thích liên phần mềm
- Bổ sung 465 ca công thức độc lập, 20 ca mở/lưu XLSX với nhiều trang tính, định dạng, ô gộp, Data Validation, Freeze Panes và AutoFilter, cùng 16 ca CSV theo bốn dấu phân cách và bốn bảng mã.
- CI cài LibreOffice riêng trong máy kiểm thử để chạy các bài chuyển đổi XLSX/ODS. Đây chỉ là công cụ kiểm thử tương thích; bộ cài và ứng dụng LXC không yêu cầu LibreOffice.
- Ribbon được tinh chỉnh màu nền, màu chữ, khoảng đệm, cỡ chữ và trạng thái hover để đồng bộ giao diện hiện đại hơn.
- Tổng số ca stress mới: 501; toàn bộ suite sẽ lớn hơn 500 ca sau khi gộp các bài kiểm thử nền hiện có. Kết quả cuối cùng phải căn cứ vào log Windows build; nếu bài tích hợp không chạy hoặc bị skip thì không xem là đạt.

## Ma trận tương thích — giới hạn phải công khai
- XLSX: kiểm thử mở/lưu và giữ một tập hợp tính năng phổ biến; không bảo đảm giữ mọi định dạng, đối tượng nhúng, add-in, external connection, Power Pivot, Data Model hay extension riêng của Microsoft.
- XLSM: đường dẫn mã hỗ trợ keep_vba, nhưng vẫn cần tệp thật có vbaProject.bin để xác minh bảo toàn macro; LXC không chạy macro VBA.
- XLS: chỉ là nhập/xuất dữ liệu giá trị qua thư viện hỗ trợ định dạng cũ; không tương đương bảo toàn đầy đủ công thức, style, biểu đồ và đối tượng trong Excel 97–2003.
- ODS: kiểm tra vòng chuyển đổi qua LibreOffice trong CI; đây không phải bảo đảm mọi tính năng Excel chuyển nguyên vẹn qua ODS.
- CSV: dữ liệu văn bản dạng phẳng; không thể chứa công thức, nhiều sheet, định dạng, biểu đồ hay macro.
- Microsoft Excel, LibreOffice, OnlyOffice và Google Sheets có cách diễn giải và hỗ trợ tính năng khác nhau. Một bộ test hữu hạn không thể chứng minh tương thích 100% với mọi phiên bản và mọi phần mở rộng; cần kiểm tra thêm bằng các workbook thực tế, đã ẩn dữ liệu nhạy cảm.
- Các tính năng chưa đạt tương đương Excel đầy đủ gồm: toàn bộ thư viện hàm và tính toán tự động đầy đủ, PivotTable/PivotChart tương tác, Power Query, slicer, Data Model/Power Pivot, VBA execution, đồng tác giả thời gian thực, add-in Excel, biểu đồ xem trực tiếp trong lưới và các bộ lọc tương tác hoàn chỉnh.


## Bản 0.5.1 — kiểm thử tải quy mô lớn
- Thêm 2.550 ca kiểm thử stress mới: 1.500 phép tính độc lập; 500 vòng đọc/ghi CSV; 250 vòng mở/lưu XLSX; 250 ca chuyển thẻ Ribbon qua ba ngôn ngữ (6.750 lần gọi callback); 50 ca lặp Undo/Redo.
- Cộng với 501 ca stress của 0.5.0 và 30 ca nền, toàn bộ suite có mục tiêu 3.081 test độc lập. Số đạt thực tế phải lấy từ log CI; test lỗi hoặc bị bỏ qua không tính là đạt.
- Sửa môi trường CI để Python 3.11 của LXC đứng trước Python đi kèm LibreOffice trong PATH; LibreOffice chỉ cung cấp soffice.exe cho kiểm tra trao đổi tệp.
- Bổ sung kiểm tra chuyển đổi Ribbon nhiều vòng ở tiếng Việt, English và 中文. Đây là kiểm tra callback dựng lại nhóm lệnh, không thay thế kiểm thử tương tác thủ công trên mọi độ phân giải màn hình.
- Bộ stress tạo dữ liệu có kiểm soát; trước khi phát hành chính thức vẫn cần kiểm thử thêm workbook Excel thực tế với macro, liên kết ngoài, biểu đồ phức tạp, pivot, định dạng có điều kiện và dữ liệu lớn.

## Quy tắc phát hành chất lượng
- Không xuất bản bản Setup mới nếu py_compile, unit/stress tests, kiểm thử LibreOffice, khởi chạy ứng dụng Windows, chụp ảnh cửa sổ và biên dịch Inno Setup có bất kỳ bước bắt buộc nào thất bại.
- Không được tính bài test lỗi, không chạy được hoặc bị skip là bài test đạt.


## Bản 0.5.7 — cập nhật trực tiếp trong ứng dụng
- Tự kiểm tra GitHub Releases sau khi mở ứng dụng (chạy nền, im lặng nếu không có bản mới hoặc mất mạng); vẫn có lệnh **Trợ giúp → Kiểm tra cập nhật…** để kiểm tra thủ công.
- Chỉ nhận bản stable mới hơn; hiển thị ghi chú phát hành trước khi tải.
- Tải bộ cài vào thư mục Updates trong hồ sơ người dùng, hiển thị tiến độ và xác minh SHA-256 từ GitHub Release.
- Trước khi cài, sao lưu thư mục chương trình hiện tại vào `LXC VIET EXCEL/Updates/Backups`; giữ tối đa hai bản sao lưu gần nhất. Nếu có sự cố, có thể khôi phục thủ công từ bản sao lưu.
- Cài đè bằng bộ cài Inno Setup cùng AppId; workbook ở các thư mục riêng không bị di chuyển hoặc ghi đè. Người dùng vẫn xác nhận trước khi chạy trình cài đặt.
- GitHub Release stable được tạo từ tag `v*` sau khi Windows build, kiểm thử và cài thử thành công. Khi chưa có Release, updater không tự cài hoặc tải file không xác minh.
