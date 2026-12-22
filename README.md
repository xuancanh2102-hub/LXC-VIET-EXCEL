# LXC VIET EXCEL 0.4.9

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
- Vùng lưới bảng tính được xử lý trực tiếp trong LXC; bộ cài không tải hoặc cài LibreOffice. Không cần cài ứng dụng bảng tính bên ngoài.
- AutoCAD 2007 được gọi từ máy người dùng nếu đã cài; LXC không phân phối AutoCAD.
- CAD AI được đưa vào thanh bên và Ribbon riêng: hỗ trợ hỏi đáp kỹ thuật, tạo/giải thích AutoLISP tương thích AutoCAD 2007 và mở DWG/DXF qua AutoCAD đã cài. Chưa đọc trực tiếp hình học DWG.
- Trợ lý AI cần Internet và Gemini API key do người dùng tự nhập; ứng dụng hỏi xác nhận trước khi gửi dữ liệu trang tính.

## Giới hạn được công bố
- Lưới ô nội bộ hiển thị nhiều cột hơn trong cùng vùng nhìn, có tiêu đề hàng/cột, đường kẻ ô, cuộn ngang/dọc, chọn ô, sửa trực tiếp, Name Box, Formula Bar và thao tác clipboard cơ bản. Bộ máy công thức và tương thích tệp vẫn đang được phát triển, chưa tương đương toàn bộ Microsoft Excel.
- Chưa có trình xem/chỉnh sửa DWG tích hợp trong cửa sổ LXC; AutoCAD mở riêng.
- AI không hoạt động offline. Khi dùng AI, dữ liệu được gửi tới dịch vụ Gemini theo nội dung xác nhận.
- Kiểm thử tự động và kiểm tra cửa sổ Windows giúp phát hiện lỗi khởi động, nhưng không thay thế việc kiểm thử mọi định dạng và thao tác trên máy thực tế.

## Bộ cài Windows
GitHub Actions chỉ phát hành artifact sau khi kiểm thử, đóng gói, khởi chạy được cửa sổ LXC, chụp ảnh và biên dịch Setup EXE offline thành công. Tên artifact: **LXC-VIET-EXCEL-Standalone-Windows-x64-0.4.9**.


## Bản 0.4.9 — phạm vi tương thích đã kiểm tra
- Lưới nội bộ dùng giới hạn tọa độ Excel XFD / 1.048.576 hàng; chỉ vẽ vùng đang nhìn để tránh tạo hàng triệu widget.
- Mở/lưu XLSX, mở/lưu XLSM bằng chế độ giữ VBA của openpyxl (giữ mã VBA dạng nhị phân, không chỉnh sửa hoặc chạy macro); XLS vẫn là luồng dữ liệu giá trị, không cam kết giữ định dạng/công thức.
- CSV đọc UTF-8, UTF-16 và Windows-1258/1252; tự nhận diện dấu phân cách dấu phẩy, chấm phẩy, tab hoặc pipe. CSV chỉ lưu trang hiện hành.
- Bộ tính công thức nội bộ hỗ trợ số học và một nhóm hàm thông dụng: SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, IFERROR, AND, OR, NOT, ROUND, ABS, SQRT, POWER, MOD, LEFT, RIGHT, UPPER, LOWER, TRIM, CONCAT/CONCATENATE. Đây không phải toàn bộ hàm Excel; chưa hỗ trợ VBA, PivotTable, Power Query, slicer, mô hình dữ liệu hay công thức mảng động.
- Undo/Redo hỗ trợ các thay đổi được ghi nhận trong bộ lịch sử workbook; giới hạn 30 trạng thái gần nhất.
- Kiểm thử tương thích tạo workbook thật và mở/lưu qua phương thức của LXC, kiểm tra nhiều trang tính, công thức, kiểu chữ/màu, ô gộp, Freeze Panes, AutoFilter, Data Validation, Conditional Formatting, Table, Chart, hyperlink, comment, CSV, XLS, XLSM container và LXCVE.


## Bản 0.4.9 — giao diện và trải nghiệm nâng cấp
- Bộ chọn ngôn ngữ có cờ Việt Nam, Vương quốc Anh và Trung Quốc được vẽ bằng vector, màu sắc và trạng thái đang chọn rõ ràng; bố cục tự canh theo chiều rộng banner.
- Bổ sung thanh lệnh nhanh cho tạo/mở/lưu, Undo/Redo, định dạng chữ, căn lề, tiền tệ, phần trăm, màu ô, tự tính tổng và xuất PDF.
- Lưới vẽ theo vùng đang nhìn, hỗ trợ zoom, chọn vùng kéo chuột, sao chép/cắt/dán vùng TSV, phím Tab và Enter, hiển thị kiểu chữ/màu nền/căn lề/định dạng số/ô gộp cơ bản, và menu chuột phải cho trang tính.
- Thêm xác nhận lưu khi có thay đổi trước khi tạo workbook, mở workbook khác hoặc thoát; đặt chế độ tính lại công thức khi mở tệp bằng Excel.
- Đây vẫn là engine bảng tính nội bộ đang phát triển, không phải bản thay thế đầy đủ Excel: chưa cam kết tính tất cả công thức, macro VBA, PivotTable, Power Query, slicer, mô hình dữ liệu, đồng tác giả hoặc giữ mọi extension độc quyền của Excel.


## Bản 0.4.9 — Ribbon theo thẻ và công cụ dữ liệu
- Ribbon chỉ hiển thị nhóm lệnh của thẻ đang chọn, không còn hai hàng nút bị lặp; nhóm lệnh được dịch theo ngôn ngữ đang chọn.
- Bổ sung chèn biểu đồ cột từ vùng dữ liệu, sắp xếp tăng/giảm trong vùng chọn, loại bỏ dòng trùng trong vùng chọn, bật/tắt AutoFilter và cố định hàng/cột tại ô hiện hành.
- Find chuyển tới kết quả đầu tiên; Replace mới ghi thay đổi và tạo trạng thái Undo.
- Khi hiển thị công thức COUNT/COUNTA, ô trống được giữ là rỗng thay vì biến thành số 0.
- Giới hạn vẫn còn: chưa có PivotTable/Power Query/macro VBA thực thi, chưa hỗ trợ tất cả hàm Excel, chưa có lọc dữ liệu tương tác ngay trong lưới và chưa bảo đảm giữ các extension độc quyền hoặc tính năng cộng tác của Excel.
