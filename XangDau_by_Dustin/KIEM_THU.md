# Kết quả kiểm tra bản 1.0

Đã kiểm tra ngày 22/10/2026 trên Linux x86_64, glibc 2.39. Bản đóng gói dùng Python 3.12.3, Tcl/Tk 8.6.14 và PyInstaller 6.22.3.

- 15 kiểm thử tự động phần xử lý đều đạt: dữ liệu gốc, dòng trống, khoảng dòng theo số Excel, cột trùng/thiếu, công thức chưa có kết quả, số 0, số lẻ, ngày/giờ sai, tên file, bí danh `@litf`, trường bị chia qua nhiều run, đầu/chân trang, ký tự tiếng Việt/XML, xuống dòng/tab, xuất lại không ghi đè, dừng xuất và báo cáo.
- Qua giao diện: nạp dữ liệu thật, chọn phạm vi, xem chi tiết, xem thử, mở hướng dẫn/lịch sử, xuất bằng tác vụ nền, ghi Word/báo cáo/lịch sử và kiểm tra file nguồn thay đổi.
- Qua **bản đóng gói**: một workbook thử có dữ liệu ở dòng 2, 3, 5. Xuất tất cả tạo 3 Word. Khoảng 3–5 tạo 2 Word, đúng dòng 3 và 5. Các file thử này được tạo trong thư mục tạm.
- Bản Word xuất từ `Book1.xlsx` mở được bằng LibreOffice. Mẫu gốc và kết quả đều có một trang Letter nằm ngang; đã xem bản kết quả để kiểm tra dữ liệu, chữ ký và bố cục hai cột.
- Bản Linux đã khởi động bằng file thực thi độc lập, không cần kích hoạt môi trường Python. Phông chữ đã chuyển sang Tk có Xft.

Bản Windows 64-bit đã được tạo bằng Python Windows 3.12.10 và PyInstaller 6.22.3 trong Wine 9.0. Đã kiểm tra:

- 15 kiểm thử xử lý đều đạt bằng Python Windows.
- Chính file `.exe` xuất tất cả 3 dòng có dữ liệu (2, 3, 5) thành 3 Word.
- Chính file `.exe` xuất khoảng 3–5 thành 2 Word, đúng dòng 3 và 5.
- Giao diện của `.exe` hiển thị và đóng bình thường.
- File có định dạng PE32+ GUI, kiến trúc x86-64; các thư viện được nhúng trong `.exe`.

Các kiểm tra Windows trên thực hiện **qua Wine trên Linux; chưa kiểm thử trên máy Windows thật**. Bố cục Word có thể thay đổi khi nội dung dài hoặc máy mở thiếu phông chữ của mẫu; dùng chức năng mở bản Word thử trước khi in.

Chạy lại kiểm thử xử lý:

```bash
python -m unittest discover -s tests -v
```
