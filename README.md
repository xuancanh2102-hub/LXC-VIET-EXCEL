# LXC VIET EXCEL 0.4.6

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
GitHub Actions chỉ phát hành artifact sau khi kiểm thử, đóng gói, khởi chạy được cửa sổ LXC, chụp ảnh và biên dịch Setup EXE offline thành công. Tên artifact: **LXC-VIET-EXCEL-Standalone-Windows-x64-0.4.6**.
