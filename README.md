# LXC VIET EXCEL 0.3.7

Ứng dụng bảng tính Windows 10/11 x64, giao diện tiếng Việt, English và 中文.

## Tình trạng chức năng trong bản 0.3.7

- Giao diện bảng tính riêng của LXC: thanh menu, thanh công cụ, ô địa chỉ, thanh công thức, lưới ô và các tab trang tính.
- Tạo, mở, lưu, lưu thành, sao lưu/khôi phục, xuất PDF và quản lý trang tính.
- Sửa ô, nhập công thức cơ bản, điều hướng bằng bàn phím và sao chép/dán dữ liệu dạng bảng.
- LibreOffice Calc được cài kèm trong bộ cài offline; nút Calc mở bảng tính hiện tại trong một cửa sổ ứng dụng riêng để xử lý các tính năng bảng tính nâng cao.
- Nút AutoCAD 2007 mở bản AutoCAD đã có trên máy; LXC không cài lại hoặc phân phối AutoCAD.
- AI trợ lý nằm trong cửa sổ LXC; cần Internet và Gemini API key do người dùng tự nhập. LXC hỏi xác nhận trước khi gửi dữ liệu trang tính lên dịch vụ AI.

## Giới hạn cần biết

- Lưới LXC hiện chưa tương đương toàn bộ Microsoft Excel; các công thức/phần tử phức tạp nên xử lý bằng LibreOffice Calc.
- DWG viewer tích hợp để xem bản vẽ trực tiếp bên trong LXC chưa được triển khai; AutoCAD vẫn mở riêng.
- Build có bước kiểm tra cửa sổ ứng dụng khởi động được và chụp riêng cửa sổ LXC. Việc này không thay thế kiểm tra toàn bộ thao tác thực tế trên máy Windows của người dùng.

## Bộ cài Windows

GitHub Actions tạo một Setup EXE x64 duy nhất, kèm LibreOffice Calc MSI chính thức đã kiểm tra chữ ký. Khi build thành công, tải artifact **LXC-VIET-EXCEL-Complete-Windows-x64-0.3.7** tại Actions. Artifact cũng chứa ảnh chụp giao diện thực tế từ máy Windows build.

## Build

GitHub Actions tự động chạy khi cập nhật nhánh `main`. Bộ cài chỉ được xem là sẵn sàng sau khi toàn bộ bước kiểm thử, build, chụp ảnh và biên dịch Setup hoàn tất thành công.
