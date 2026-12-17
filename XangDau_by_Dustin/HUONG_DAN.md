# xăng dầu by dustin

Ứng dụng máy tính xuất hàng loạt lệnh điều xe Word từ Excel. Mỗi dòng có dữ liệu tạo một file `.docx`, giữ mẫu và định dạng gốc. Xử lý trên máy, không tải dữ liệu lên mạng và không cần cài Microsoft Word để tạo file.

## Mở ứng dụng

### Linux — bản đã đóng gói

Mở `Chay_ung_dung.sh` hoặc chạy:

```bash
bash Chay_ung_dung.sh
```

Bản chạy độc lập nằm trong `release/Linux/XangDau_by_Dustin/`. Có thể chạy trực tiếp file `XangDau_by_Dustin` trong đó. Copy **cả thư mục**, bao gồm `_internal`, khi chuyển máy. Bản Linux được đóng gói và kiểm tra trên môi trường hiện tại; máy khác cần Linux tương thích và có giao diện đồ họa.

### Windows — bản .exe có sẵn

1. Giải nén `XangDau_by_Dustin_Windows.zip`.
2. Mở thư mục `XangDau_by_Dustin`, nhấp đúp **XangDau_by_Dustin.exe**.
3. Điền dữ liệu vào `templates/Book1.xlsx`, lưu rồi nạp lại trong ứng dụng.
4. Chọn phạm vi dòng, thư mục lưu và xuất Word.

Bản Windows 64-bit này không cần cài Python hay tải thư viện. `.exe` chứa các thư viện chạy; thư mục `templates` bên cạnh là bản mẫu để bạn chỉnh sửa. Có thể chọn Excel/Word ở vị trí khác trong ứng dụng. Nếu chỉ copy riêng `.exe`, ứng dụng vẫn có các mẫu tích hợp để khởi động.

File có sẵn tại `release\Windows\XangDau_by_Dustin\XangDau_by_Dustin.exe`. Đã kiểm tra khởi động giao diện và xuất hàng loạt bằng Wine 9.0 trên Linux, chưa kiểm thử trên máy Windows thật.

### Windows — tự chạy mã nguồn hoặc đóng gói lại

1. Cài Python 3.11 trở lên từ python.org, kèm Tcl/Tk (mặc định có), bật Python Launcher.
2. Nhấp đúp `Chay_ung_dung.bat`. Lần đầu cần mạng để tải thư viện.
3. Muốn tạo bản `.exe`: nhấp đúp `Dong_goi_Windows.bat` trên **máy Windows**.
4. Bản Windows nằm tại `release\Windows\XangDau_by_Dustin\XangDau_by_Dustin.exe`.
5. Chuyển cả thư mục `XangDau_by_Dustin` trong `release\Windows` sang máy khác. Máy nhận không cần Python.

Script đóng gói mặc định tạo Windows `.exe` dạng một file. Có thể chạy script trên máy Windows; bản có sẵn được tạo bằng Python Windows trong môi trường Wine tạm.

## Quy trình sử dụng

1. **Điền Excel:** mở `templates/Book1.xlsx`. Trong `Sheet1`, giữ nguyên dòng tiêu đề, nhập dữ liệu từ dòng 2. Mỗi dòng là một lệnh điều xe; có thể thêm bao nhiêu dòng tùy nhu cầu. Sheet `Huong dan` giải thích từng cột.
2. **Lưu file Excel.** Nếu dùng công thức, tính lại và lưu bằng Excel/LibreOffice để có kết quả đã lưu.
3. **Chọn nguồn:** chọn Excel, mẫu Word `.docx`, sheet dữ liệu và dòng tiêu đề. Nhấn **Nạp lại dữ liệu** sau khi sửa file.
4. **Kiểm tra bảng:** bấm đúp vào một dòng hoặc bấm **Chi tiết dòng** để xem đủ thông tin và lỗi.
5. **Xem thử:** chọn dòng, bấm **Xem thử Word**. Bản xem nội dung giúp rà dữ liệu. Bấm **Mở bản Word thử** để xem bố cục thật bằng ứng dụng đọc Word đã cài.
6. **Chọn phạm vi:** chọn **Tất cả dữ liệu** hoặc **Theo khoảng dòng**. Ví dụ từ 2 đến 10 sẽ lấy các dòng có dữ liệu từ 2 đến 10, tính cả hai đầu. Số dòng là số dòng thật trong Excel; dòng trống tự bỏ qua. Dòng kết thúc không vượt quá dòng có dữ liệu cuối cùng.
7. **Chọn thư mục xuất**, tùy chỉnh tiền tố tên file, rồi bấm **Xuất Word**.
8. Bấm **Mở thư mục** để lấy kết quả. Trong **Lịch sử xuất**, có thể mở thư mục của 30 lần xuất gần nhất.

**Tìm kiếm chỉ lọc bảng xem**, không đổi phạm vi xuất đã chọn.

## File đầu ra

Mỗi lần xuất tạo thư mục riêng, ví dụ:

```text
Thư mục bạn chọn/
└── XangDau_20261022_183000/
    ├── Lenh_dieu_xe_dong_0002_22_4_Man 1.7_Phan Vũ Bắc.docx
    ├── Lenh_dieu_xe_dong_0003_....docx
    ├── Bao_cao.csv
    └── Bao_cao.json
```

Tên file có số dòng, ngày/tháng lập, loại xe, tên lái xe. Các ký tự không hợp lệ trong tên file được thay thế. Nếu xuất nhiều lần cùng giây, ứng dụng thêm hậu tố cho thư mục; không ghi đè kết quả cũ.

`Bao_cao.csv` có dấu tiếng Việt, mở bằng Excel; ghi số dòng nguồn, trạng thái, tên file và lý do bỏ qua/lỗi. `Bao_cao.json` lưu thông tin đầy đủ để đối chiếu hoặc xử lý tự động.

## Các trường dữ liệu

| Cột Excel / trường Word | Nội dung |
|---|---|
| `@ngay`, `@thang` | Ngày, tháng lập lệnh |
| `@lydo` | Lý do sử dụng xe |
| `@loaixe` | Loại phương tiện |
| `@bienso` | Biển kiểm soát/số hiệu |
| `@tugio`, `@tuphut`, `@tungay`, `@tuthang` | Thời điểm bắt đầu |
| `@dengio`, `@denphut`, `@denngay`, `@denthang` | Thời điểm kết thúc |
| `@diemden` | Điểm đến / lịch trình, phần sau “Từ đơn vị (…) đến” |
| `@sochuyen` | Số chuyến, số không âm; định dạng ô `00` để hiện `01` |
| `@km` | Tổng quãng đường, số không âm |
| `@laixe` | Họ tên lái xe |
| `@trucban` | Người đề nghị |
| `@chihuy` | Người điều xe |
| `@phophong` | Lãnh đạo duyệt (cấp bậc, họ tên); một giá trị dùng cho cả 3 vị trí: Kính gửi, Lãnh đạo, ký tên |
| `@typesep` | **Không cần cột Excel.** Chức vụ lãnh đạo sau tên ở Kính gửi và Lãnh đạo. Mặc định `PTP` (Phó trưởng phòng); tích ô **Trưởng phòng duyệt (TP)** ở mục 01 để điền `TP` cho cả lần xuất |

Giữ chữ thường, không dấu trong tên cột. Giá trị điền bên dưới có thể có dấu tiếng Việt, dấu `&`, ký tự `< >`, xuống dòng… Thời gian nhập từng thành phần bằng số; số lẻ km/lít có thể dùng dấu phẩy hoặc chấm thập phân. Không dùng dấu phân tách hàng nghìn. Để giữ số 0 đầu, dùng ô văn bản hoặc định dạng Excel `00`.

Ứng dụng kiểm tra các trường được mẫu yêu cầu: không trống, giờ 0–23, phút 0–59, tháng 1–12, ngày hợp lệ theo năm trong mẫu, km/lít không âm. Lỗi công thức Excel cũng được báo. Ứng dụng không tự tính định mức, không tự sửa nội dung và không kiểm tra các quy tắc nghiệp vụ riêng của đơn vị.

Mặc định, có dòng lỗi thì chưa xuất để bạn sửa Excel. Có thể bật **Bỏ qua dòng lỗi khi xuất** để chỉ xuất dòng hợp lệ và ghi các dòng bỏ qua vào báo cáo. Nếu tất cả dòng đều lỗi, ứng dụng yêu cầu sửa dữ liệu trước.

## Thay đổi mẫu Word

- Mẫu mặc định là `Lenh_dieu_phuong_tien_Mau06.docx` (Mẫu 06). Mẫu giữ các nội dung cố định như năm **2026**, tên và địa chỉ đơn vị. Mẫu cũ `mau.docx` vẫn chọn được trong ứng dụng. Muốn đổi, sửa trực tiếp trong mẫu Word, lưu rồi nạp lại.
- Thêm một trường bằng cách viết `@ten_cot` trong Word và thêm cột cùng tên trong Excel. Tên gồm chữ Latin, số hoặc dấu gạch dưới; bắt đầu bằng chữ hoặc gạch dưới. Không đặt tên trường dính sát một chữ khác phía trước.
- Một trường xuất hiện nhiều lần sẽ dùng cùng giá trị, kể cả trong bảng, đầu trang và chân trang.
- `@litf` được hỗ trợ như bí danh của `@lit`, phòng trường hợp mẫu cũ dùng tên này. Không tạo đồng thời cả hai cột.
- `@truban` được hỗ trợ như bí danh của `@trucban` (mẫu cũ). Không tạo đồng thời cả hai cột.
- Có thể thay mọi vị trí năm `2026` trong mẫu thành `@nam`, rồi thêm cột `@nam` trong Excel để điều khiển năm theo từng dòng.
- Không dùng file `.doc`, `.xls`, file mã hóa hoặc file có mật khẩu. Chuyển sang `.docx` / `.xlsx` trước.
- Giữ các trường trong nội dung văn bản thường; không hỗ trợ trường nằm trong ảnh hoặc trong mã lệnh field của Word.

## Dừng xuất và lỗi

Khi xuất, bấm **Dừng xuất**. Ứng dụng hoàn tất file hiện tại, giữ các file đã tạo và ghi rõ dòng chưa xuất trong báo cáo. Chờ xử lý xong trước khi đóng ứng dụng. Nếu một dòng gặp lỗi ghi file, các dòng khác vẫn được xử lý; xem báo cáo để biết chi tiết.

Nếu sửa Excel/mẫu sau khi nạp, ứng dụng yêu cầu nạp lại trước khi xuất. Để bảo đảm một lần xuất dùng cùng dữ liệu, ứng dụng lấy một bản chụp dữ liệu trong bộ nhớ. Không chỉnh file nguồn khi đang nạp/xuất.

Cài đặt và lịch sử lưu ở `.state/` cạnh ứng dụng. Nếu không có quyền ghi tại đó, xuất Word vẫn có thể chạy nhưng cài đặt/lịch sử sẽ không được nhớ. Hãy đặt ứng dụng và chọn thư mục xuất tại nơi bạn có quyền ghi.

## Dành cho người phát triển

Python 3.11+ có Tk. Linux chạy từ mã nguồn cần Tcl/Tk tương ứng với bản Python đang dùng.

Một số bản Python standalone sử dụng Tk không có Xft, khiến chữ trên Linux bị răng cưa. Bản Linux đi kèm đã đóng gói bằng Python 3.12/Tk 8.6 có Xft để khắc phục. Khi tự đóng gói, ưu tiên Python/Tk do hệ điều hành cung cấp.

```bash
python -m pip install -r requirements.txt
python app.py
python -m unittest discover -s tests -v
```

Xuất không cần giao diện:

```bash
python app.py --excel templates/Book1.xlsx --template templates/Lenh_dieu_phuong_tien_Mau06.docx --sheet Sheet1 --from-row 2 --to-row 2 --output output
```

Bỏ `--from-row` và `--to-row` để xuất tất cả. Có thêm `--header`, `--prefix`, `--skip-invalid`, `--tp` (điền `@typesep` là `TP` thay vì `PTP`). Chế độ dòng lệnh trả mã 1 nếu lỗi đầu vào, mã 2 nếu có dòng xuất thất bại, mã 0 nếu hoàn tất (bao gồm các dòng lỗi được chủ động bỏ qua).

Đóng gói trên hệ điều hành đích:

```bash
python -m pip install pyinstaller
python build.py
```

Các thư viện chính: [CustomTkinter](https://customtkinter.tomschimansky.com/documentation/), [openpyxl](https://openpyxl.readthedocs.io/en/stable/tutorial.html), [lxml](https://lxml.de/tutorial.html). Bộ xuất thay trực tiếp các trường trong XML của gói DOCX, giữ nguyên các thành phần không thay đổi và định dạng của các run, thay được trường bị Word chia thành nhiều run.
