# Excel → Google Sheets Manager 2.1

Ứng dụng desktop Python/Tkinter, Windows 10/11. Đối chiếu file Excel cục bộ với tên tab trên một Google Sheets, đẩy có chọn lọc qua Google API. Không có máy chủ riêng, không thu mật khẩu Gmail, không cần đăng ký tài khoản app.

## 1. Chạy app

1. Giải nén toàn bộ ZIP vào thư mục bất kỳ, ví dụ `D:\TOOLS\ExcelSheetsManager`.
2. Cài Python 3.11–3.13 (kèm Tcl/Tk; chọn Add Python to PATH). Nếu đã có Python thì không cần cài lại.
3. Nhấp đúp `RUN.bat`. Lần đầu sẽ tự tạo `.venv` và tải thư viện qua Internet. Lần sau dùng lại môi trường đã tạo.
4. Muốn tạo bản EXE không cần Python trên máy đích: chạy `BUILD_EXE.bat` trên Windows. Sau khi build, giữ **toàn bộ** thư mục `dist\ExcelSheetsManager`, chạy `ExcelSheetsManager.exe`. Bản này dùng PyInstaller onedir; không cần admin. Không đưa token/credentials vào gói phân phối.

## 2. Tạo OAuth Client JSON (chỉ làm lần đầu)

Google bắt buộc ứng dụng dùng OAuth để truy cập Google Sheets riêng tư. ZIP không chứa thông tin xác thực dùng chung. Bạn cần tạo client riêng:

1. Mở https://console.cloud.google.com/ và chọn/tạo project.
2. Trong APIs & Services > Library, bật **Google Sheets API** và **Google Drive API**.
3. Vào Google Auth Platform > Branding / Audience, thiết lập tên app, email hỗ trợ. Chọn External nếu tài khoản Gmail cá nhân. Với app ở chế độ Testing, thêm địa chỉ Gmail sẽ đăng nhập vào Test users. Nếu là Workspace, quản trị viên có thể hạn chế OAuth.
4. Trong Data Access, cấu hình ba scope:
   - `https://www.googleapis.com/auth/spreadsheets` (đọc/ghi trang tính mà người dùng có quyền)
   - `https://www.googleapis.com/auth/drive.metadata.readonly` (xem metadata/quyền của link nhập vào và nhận email tài khoản)
   - `https://www.googleapis.com/auth/drive.file` (tạo, đọc và dọn file chuyển đổi do app tạo)
5. Vào Clients > Create client > Application type: **Desktop app**. Tải JSON xuống. Không chọn Web application hay Service account.
6. Trong app, chọn JSON, bấm Đăng nhập / khôi phục. Trình duyệt sẽ mở trang Google; chọn tài khoản và chấp thuận các scope. Không nhập mật khẩu trong app. Nếu Google cảnh báo chưa xác minh, kiểm tra đúng project cá nhân/test user; không cấp quyền cho app lạ. Google có thể yêu cầu xác minh nếu phân phối cho người dùng ngoài nhóm thử nghiệm.
7. OAuth ở chế độ Testing có thể hết hạn refresh token sau 7 ngày; đăng nhập lại khi cần.

Hướng dẫn chính thức: https://developers.google.com/workspace/sheets/api/quickstart/python

## 3. Sử dụng hằng ngày

- Dán URL Google Sheets, bấm Kiểm tra quyền. App đọc danh sách tab và kiểm tra Drive `capabilities.canEdit`. Chỉ khi xác nhận quyền chỉnh sửa mới cho phép đẩy; lỗi quyền đọc hiện trong nhật ký/hộp thoại. Quyền cấp file không đảm bảo mọi thay đổi đều được chấp nhận (chính sách Workspace, vùng bảo vệ, giới hạn Google... vẫn áp dụng).
- Chọn thư mục Excel, bấm Quét / đối chiếu. Nếu chưa đăng nhập, vẫn xem được file cục bộ nhưng không đẩy được.
- Mặc định mỗi file tương ứng một tab đích: `1-1.xlsx` → `1-1`, lấy worksheet đầu tiên hiển thị. Hỗ trợ `.xlsx`, `.xlsm`, `.xls` (không hỗ trợ `.xlsb`, file mã hóa hoặc file hỏng). Bỏ qua file tạm `~$`.
- Bật Quét thư mục con nếu cần. Nếu hai file trùng tên đích, app chặn cả hai để tránh nhầm hồ sơ; đổi tên hoặc tách thư mục rồi quét lại.
- Bật Lấy tất cả tab hiển thị nếu file có nhiều worksheet cần đẩy. Với nhiều tab, tên đích là `tên file - tên tab nguồn`. Một tab hiển thị vẫn dùng tên file. Tên được làm sạch ký tự đặc biệt và giới hạn 100 ký tự; nếu trùng sau chuẩn hóa sẽ báo lỗi.
- Chọn một dòng, Ctrl+click chọn rời rạc, Shift+click chọn một dải, Ctrl+A chọn tất cả dòng đang lọc. Chọn nhiều trong bộ lọc khác nhau vẫn được giữ; kiểm tra số đã chọn trước khi xác nhận.
- Nhấp đúp file để xem đường dẫn, tên tab nguồn/đích. Tab Google Sheets hiển thị danh sách trực tuyến; nhấp đúp để mở đúng gid trên trình duyệt.
- **Đã có** chỉ có nghĩa là trùng tên tab (không phân biệt hoa thường, bỏ khoảng trắng ngoài). Không đối chiếu nội dung ô, không chứng minh dữ liệu đúng. **Có một phần** chỉ dùng khi nhiều tab đích. Màu xanh: chưa có; xám: đã có; cam: một phần; đỏ nhạt: lỗi/trùng nội bộ.
- Đẩy file đã chọn: áp dụng chính sách đang chọn. Đẩy tất cả chưa có: xử lý toàn bộ file thiếu tab (kể cả ngoài bộ lọc), luôn bỏ qua tab đã có.
- Chế độ trùng:
  1. **Bỏ qua** (mặc định): không sửa tab đã tồn tại.
  2. **Tạo tên mới**: thêm `(2)`, `(3)`... nếu trùng. Chạy lại chế độ này có thể tạo thêm bản sao, nên chỉ dùng khi có chủ đích.
  3. **Thay thế có bản lưu**: sao chép tab mới trước, rồi đổi tên tab cũ và tab mới trong cùng một Sheets batchUpdate. Không tự xóa tab cũ. GID của tab chính sẽ đổi; link cũ/công thức tham chiếu có thể vẫn trỏ vào bản cũ. Không dùng cho file có tham chiếu phức tạp nếu chưa thử nghiệm.
- Nút Dừng ngừng trước file kế tiếp, không ngắt giữa tác vụ API. Khi có lỗi ở một file, app ghi log và tiếp tục file sau. Khi API không xác nhận kết quả ghi, app không tự gửi lại mù quáng; kiểm tra log/tab `Copy of…` và quét lại trước khi chạy lại. Không chạy đồng thời nhiều app lên cùng một Google Sheets.
- Sau đẩy, app tự đọc lại trạng thái trên Google Sheets. Có thể xuất CSV danh sách đối chiếu; CSV dùng UTF-8 BOM để Excel đọc tiếng Việt.

## 4. Cơ chế và giới hạn

Google Drive API import Excel thành một Google Spreadsheet tạm, Sheets API copyTo sao chép worksheet, batchUpdate đổi tên. Sau khi xong, app đưa **file tạm do chính app tạo** vào thùng rác. Không đưa file đích hoặc file Excel gốc vào thùng rác. Nếu lỗi mạng khiến không dọn được, nhật ký lưu tên `_ESM_TEMP_...` và ID nếu biết; có thể kiểm tra/dọn thủ công. Google Drive sẽ chứa nội dung file Excel trong quá trình import; chỉ dùng tài khoản/trang tính được phép lưu trữ hồ sơ.

Google có thể thay đổi font, công thức, định dạng in, ảnh, conditional formatting, biểu đồ, validation, macro VBA và các tính năng Excel nâng cao. App không sao chép macro thực thi. Công thức tham chiếu chéo tab có thể lỗi vì copyTo từng tab; không bảo đảm giữ nguyên workbook đa tab. Nên thử 1–2 file đại diện và kiểm tra kỹ trước khi đẩy hàng loạt. Google Sheets có giới hạn kích thước và quota riêng; app đẩy tuần tự, cách tối thiểu 2,2 giây giữa các lần ghi, đọc metadata có retry. Không hứa tốc độ cố định. Không retry tự động các thao tác ghi có thể sinh tab trùng.

## 5. Dữ liệu cục bộ và bảo mật

- `%LOCALAPPDATA%\ExcelSheetsManager\config.json`: đường dẫn JSON, thư mục, link và tùy chọn.
- `%LOCALAPPDATA%\ExcelSheetsManager\token.json`: OAuth token cục bộ (JSON không mã hóa; bảo vệ tài khoản Windows và không chia sẻ file này).
- `%LOCALAPPDATA%\ExcelSheetsManager\activity.log`: lịch sử thao tác; có tên file, tài khoản và chi tiết lỗi.
- Đăng xuất xóa token cục bộ, không thu hồi quyền Google từ xa. Muốn thu hồi, vào https://myaccount.google.com/connections.
- Không có dữ liệu gốc hay token mẫu trong ZIP. Không gửi credentials/token vào chat, không commit lên Git.

## 6. Kiểm thử

Sau khi cài dependencies: `.venv\Scripts\python.exe -m unittest discover -s tests -v`.

Kiểm thử cục bộ gồm xử lý link, đối chiếu, tên trùng, thứ tự, nhiều worksheet, quyền đọc/ghi giả lập, batch đổi tên bảo toàn tab cũ và không retry ghi mù quáng. Phiên bản này chưa xác thực OAuth hoặc upload lên Google thật, chưa chạy build EXE trên Windows trong môi trường tạo gói. Cần kiểm tra tích hợp bằng tài khoản của bạn.


## 7. Mới trong V2.0 — Quản lý tab và CHỈNH FORM IN

Giữ nguyên toàn bộ chức năng V1.0 và cấu hình OAuth. Không cần chọn thư mục Excel nếu chỉ quản lý tab: đăng nhập, nhập link, Kiểm tra quyền, mở **Tab trên Google Sheets**. Bảng hiển thị thứ tự thật trên Google. Ctrl/Shift/Ctrl+A để chọn nhiều tab. Chọn phạm vi: hồ sơ dạng số, tab đã chọn, hoặc tất cả (trừ CHINH_FORM_IN_BAO_CAO). Chọn thao tác, **Xem trước** để đọc kế hoạch trong nhật ký, rồi **Thực thi** để ghi. Không mở app khác hoặc sửa Google Sheets đồng thời trong lúc chạy. Xem trước không khóa dữ liệu; khi thực thi app đọc lại dữ liệu.

- Sắp xếp tab theo số tự nhiên, tăng/giảm dần; tab ngoài phạm vi giữ vị trí cuối cùng. Không đổi dữ liệu, không đổi gid. Đổi tên: chọn một tab và nhập tên mới; không sửa tiêu đề hồ sơ tự động (chạy chuẩn hóa sau nếu cần).
- Chuẩn hóa form: nhận diện hàng tiêu đề theo nhãn A:G, khớp toàn bộ sau chuẩn hóa tiếng Việt, chọn hàng duy nhất có điểm cao nhất. Nếu mơ hồ hoặc vùng gộp giao ranh giới nguy hiểm, bỏ qua. Chuẩn hóa về hàng 4; ba hàng đầu A:G gộp từng hàng và ghi lại tiêu đề, tên hồ sơ, năm lấy từ C. Không thay nội dung A4:G4. Tự tính STT và khoảng F theo quy tắc cũ, giữ công thức và khoảng nhập sẵn; F đảo tô vàng, tab đỏ. Không tự điền F trống. Font Times New Roman 15 toàn bộ vùng dữ liệu, kể cả cột H+ có dữ liệu; A:G căn giữa, wrap, bỏ cố định, viền, tự giãn hàng. Độ rộng mặc định A:G = 55,140,115,470,120,95,105 px; có thể chỉnh 7 số ngay trên giao diện.
- Áp dụng form mẫu: nhập đúng tên tab mẫu. App chỉ lấy style trực tiếp 3 hàng đầu, tiêu đề và hàng thân đầu tiên của mẫu; không sao chép giá trị/công thức/định dạng số. Vẫn ép font 15, độ rộng theo cấu hình và giãn hàng; mẫu không bị chỉnh sửa. Không sao chép chiều cao/độ rộng từ mẫu vì dùng cấu hình 15 mới.
- Xóa H+ mặc định TẮT. Bật sẽ xóa hẳn dữ liệu/công thức H trở đi, cần xác nhận. Cắt đuôi mặc định TẮT. Khi bật, chỉ cắt phần đuôi không có giá trị hoặc công thức và dài ít nhất 3 hàng; không cắt từ đoạn 3 hàng trống xen giữa. Không tự xóa hàng đầu nếu hàng đó có dữ liệu. Việc cắt đuôi xét giá trị/công thức, không bảo đảm giữ ghi chú, hình ảnh, định dạng hoặc các cấu trúc không chứa giá trị. Nên sao lưu trước thao tác cấu trúc. Ba hàng tiêu đề A:G sẽ được ghi lại; chỉ sử dụng với tab hồ sơ có cấu trúc phù hợp.
- Điền nội dung: nhập E5 (ví dụ), nhập nội dung, ghi cùng một chuỗi vào cột từ E5 đến hàng cuối có giá trị/công thức. Ghi đè cả công thức cũ và các hàng trống xen giữa, không kéo dài lưới. Bỏ qua vùng giao ô gộp. Chuỗi 001 và =ABC lưu dưới dạng văn bản.
- Kiểm tra lỗi: F5 đến hàng cuối có dữ liệu, kể cả hàng trống xen giữa; ô F trống hoặc ô chứa [không rõ] ở bất kỳ cột nào được tô đỏ, tab tím. Không tự xóa màu lỗi cũ khi đã sửa. Chạy riêng, không sửa nội dung. Bỏ cố định: đặt frozen rows/columns = 0.
- Tiến độ: một worker, batchGet theo nhóm tối đa 10 tab, gom tối đa 1200 request/1.8 MB mỗi lô; không chia một thao tác cấu trúc tab. Ghi tối đa khoảng 27 lượt/phút; gặp quota đọc/ghi chờ 65 giây và thử lại tối đa 5 lần. Lỗi 400/403/404 được tách lô tìm tab lỗi. Lỗi mạng không rõ đã ghi hay chưa sẽ giữ pending và dừng để kiểm tra, tránh tự lặp thao tác xóa/chèn.
- Dừng: dừng giữa các lô (không ngắt request đang chạy), nút Tiếp tục dùng checkpoint theo tài khoản + spreadsheet ID, Chạy lại lỗi chỉ lấy tab LỖI đã ghi nhận của lượt hoàn tất. Nút Báo cáo xuất CSV từ checkpoint, không tạo tab báo cáo trên Google. Nhật ký xem trên app hoặc activity.log. Nếu checkpoint có pending, kiểm tra kết quả trên Google trước khi sao lưu/đổi tên file checkpoint thủ công trong thư mục nhật ký rồi tạo lượt mới. Không chỉnh sửa checkpoint trong khi app chạy. Không có trigger chạy khi đóng app.

### Kiểm thử

`python -m unittest discover -s tests -v` — 29 kiểm thử logic cục bộ. Đã kiểm tra khởi tạo GUI bằng màn hình ảo Linux và biên dịch cú pháp. Chưa có OAuth thực tế để kiểm thử trực tiếp trên Google Sheets hoặc đóng gói EXE Windows. Hãy thử Xem trước và chạy trên một bản sao Google Sheets trước khi xử lý hồ sơ thật.

## V2.1 — Hiển thị nút đẩy Excel

Hai nút đẩy nằm ngay trên bảng Excel, có số lượng và thông báo điều kiện. Thanh tiến độ và nút Dừng nằm ở chân cửa sổ. Chọn file bằng Ctrl/Shift/Ctrl+A; lựa chọn vẫn được giữ khi lọc. Chế độ bỏ qua không đẩy lại file đã có đủ tab. Sau khi đăng nhập, chọn thư mục và bấm Quét / đối chiếu (kiểm tra quyền chỉnh sửa).
