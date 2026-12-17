# Excel → Google Sheets Manager 2.3 — Linux + Windows

Ứng dụng desktop ttk/Tkinter cho Linux Mint/Ubuntu và Windows 10/11. Trình quét Rust đọc cấu trúc workbook Excel cục bộ theo lô. Phần Python đối chiếu tên tab, xử lý đăng nhập và tải tệp lên qua Google API.

## 1. Chạy app

### Linux Mint (khuyến nghị Python hệ thống 3.12 trên Mint 22)

Giải nén vào một thư mục ổn định, ví dụ `~/Projects/google_sheets_manager-linux`. Mở Terminal tại thư mục đó.

Cài đặt lần đầu:

```bash
bash CAI_DAT_LINUX.sh
```

Script dùng apt để cài Python, Tcl/Tk, venv, xdg-utils, font và công cụ hỗ trợ build. Chỉ apt sử dụng sudo; các thư viện Python được cài vào `.venv-linux`, không sửa Python hệ thống. Cần Internet lần đầu. Dùng `/usr/bin/python3` mặc định để tương thích với `python3-tk`; có thể đặt `PYTHON_BIN` nếu dùng Python khác đã có Tk và venv.

Khởi chạy mỗi lần:

```bash
bash RUN.sh
```

Môi trường và dependency được tái sử dụng; chỉ cài lại khi requirements thay đổi hoặc thiếu thư viện. Nếu chuyển project từ máy khác, không sao chép venv giữa các hệ điều hành. Tạo lại `.venv-linux` nếu Python nền đã thay đổi hoặc venv cũ không còn hợp lệ.

`RUN.sh` và `RUN.bat` build trình quét Excel khi có Cargo trên PATH. Ứng dụng dùng trình đọc Python cho những tệp trình quét Rust không đọc được hoặc khi máy chưa có trình quét. Bản đóng gói đã kèm trình quét Rust.

Thêm ứng dụng vào Menu Linux Mint (không cần sudo):

```bash
bash CAI_MENU.sh
```

Tìm **Excel Sheets Manager** trong Menu. Launcher trỏ đến thư mục project hiện tại; nếu di chuyển project, chạy lại `CAI_MENU.sh`. Nếu mở từ Menu không được, chạy `bash RUN.sh` trong Terminal để xem lỗi. Gỡ launcher bằng cách xóa `excel-sheets-manager.desktop` trong `${XDG_DATA_HOME:-$HOME/.local/share}/applications`.

Đóng gói trên Linux đích hoặc distro tương thích. Cài Rust stable trước khi chạy:

```bash
bash BUILD_LINUX.sh
```

Kết quả dự kiến: `dist-linux/ExcelSheetsManager/ExcelSheetsManager`. Giữ nguyên cả thư mục onedir để phân phối. Không phải file EXE, không yêu cầu Python riêng trên máy đích nếu build thành công, nhưng vẫn cần hệ điều hành/kiến trúc và thư viện hệ thống tương thích. Chưa thực hiện build PyInstaller trong môi trường tạo ZIP.

### Windows 10/11

1. Giải nén toàn bộ ZIP, ví dụ `D:\TOOLS\ExcelSheetsManager`.
2. Cài Python 3.11–3.13 kèm Tcl/Tk và PATH nếu chưa có.
3. Chạy `RUN.bat`. Môi trường Windows `.venv` tách biệt `.venv-linux`.
4. Để đóng gói, cài Rust stable MSVC và Visual Studio Build Tools với workload **Desktop development with C++**. Chạy `BUILD_EXE.bat` và giữ toàn bộ thư mục `dist\ExcelSheetsManager`.

## 2. Tạo OAuth Client JSON (chỉ làm lần đầu)

Google bắt buộc ứng dụng dùng OAuth để truy cập Google Sheets riêng tư. ZIP không chứa thông tin xác thực dùng chung. Bạn cần tạo client riêng:

1. Mở https://console.cloud.google.com/ và chọn/tạo project.
2. Trong APIs & Services > Library, bật **Google Sheets API** và **Google Drive API**.
3. Vào Google Auth Platform > Branding / Audience, thiết lập tên app, email hỗ trợ. Chọn External nếu tài khoản Gmail cá nhân. Với app ở chế độ Testing, thêm địa chỉ Gmail sẽ đăng nhập vào Test users. Nếu là Workspace, quản trị viên có thể hạn chế OAuth.
4. Trong Data Access, cấu hình ba scope:
   - `https://www.googleapis.com/auth/spreadsheets` (đọc/ghi trang tính mà người dùng có quyền)
   - `https://www.googleapis.com/auth/drive.readonly` (kiểm tra quyền và tải bản sao XLSX của bảng tính có quyền đọc)
   - `https://www.googleapis.com/auth/drive.file` (tạo, đọc và dọn file chuyển đổi do app tạo)
5. Vào Clients > Create client > Application type: **Desktop app**. Tải JSON xuống. Không chọn Web application hay Service account.
6. Trong app, mở **Tài khoản…**, chọn tệp JSON rồi bấm **Đăng nhập**. Khi trình duyệt mở trang Google, chọn tài khoản và chấp thuận các scope. Không nhập mật khẩu trong app. Nếu Google cảnh báo chưa xác minh, kiểm tra đúng project cá nhân và tài khoản thử nghiệm. Không cấp quyền cho app lạ. Google có thể yêu cầu xác minh nếu phân phối cho người dùng ngoài nhóm thử nghiệm.
7. Khi cập nhật từ bản 2.1.1, phiên cũ sẽ cần cấp quyền đọc Drive để hỗ trợ sao lưu. Ứng dụng phục hồi phiên đã lưu nếu còn tệp OAuth JSON. OAuth ở chế độ Testing có thể hết hạn refresh token sau 7 ngày; đăng nhập lại khi cần.

Hướng dẫn chính thức: https://developers.google.com/workspace/sheets/api/quickstart/python

## 3. Sử dụng hằng ngày

- Màn hình **Đối chiếu** đặt **Tệp Excel** bên trái và **Google Sheets** bên phải. Kéo vạch giữa để điều chỉnh độ rộng. Menu **Hiển thị** cho phép mở rộng từng khung hoặc chia đều hai khung. Khi mở **Quản lý tab…**, Google Sheets dùng toàn bộ vùng làm việc. Bấm **Về bảng đối chiếu** để trở lại hai khung.
- Dùng menu **Cỡ** ở góc trên bên phải để phóng to hoặc thu nhỏ giao diện. **Tự động theo cửa sổ** điều chỉnh cỡ chữ theo màn hình và kích thước cửa sổ. Có thể dùng Ctrl++ và Ctrl+- để đổi mức hoặc Ctrl+0 để về tự động. Ứng dụng ghi nhớ lựa chọn khi đóng.
- Bấm **Google Sheets…** trên thanh công cụ, dán URL rồi bấm **Kết nối**. Ứng dụng đọc danh sách tab và kiểm tra quyền chỉnh sửa qua Google Drive. Các nút tải lên khả dụng sau khi xác nhận quyền chỉnh sửa và đối chiếu tệp.
- Bấm **Thư mục Excel…** rồi **Quét và đối chiếu**. Khi đã đăng nhập và nhập link, ứng dụng đối chiếu tên tab đích và kiểm tra quyền trong cùng bước này. Có thể quét thư mục để xem tệp cục bộ trước khi đăng nhập.
- Mặc định mỗi file tương ứng một tab đích: `1-1.xlsx` → `1-1`, lấy worksheet đầu tiên hiển thị. Hỗ trợ `.xlsx`, `.xlsm`, `.xls` (không hỗ trợ `.xlsb`, file mã hóa hoặc file hỏng). Bỏ qua file tạm `~$`.
- Trong khung **Tệp Excel**, mở **Tùy chọn** để chọn **Gồm thư mục con**, chọn toàn bộ kết quả tìm kiếm hoặc xuất CSV. Nếu hai tệp trùng tên đích, ứng dụng chặn cả hai để tránh nhầm hồ sơ. Hãy đổi tên hoặc tách thư mục rồi quét lại.
- Bật **Mọi tab hiển thị** nếu tệp có nhiều worksheet cần tải lên. Với nhiều tab, tên đích là `tên file - tên tab nguồn`. Một tab hiển thị vẫn dùng tên tệp. Ứng dụng làm sạch ký tự đặc biệt, giới hạn tên ở 100 ký tự và báo lỗi nếu tên trùng sau chuẩn hóa.
- Dùng Ctrl+F để tìm tệp. Ctrl+click chọn từng dòng và Shift+click chọn một dải. Nút **Chọn kết quả** hoặc Ctrl+A trong bảng chọn tất cả dòng đang hiển thị. Lựa chọn được giữ khi đổi bộ lọc và số tệp được chọn ngoài bộ lọc hiện bên dưới bảng.
- Nhấp đúp file để xem đường dẫn, tên tab nguồn/đích. Tab Google Sheets hiển thị danh sách trực tuyến; nhấp đúp để mở đúng gid trên trình duyệt.
- Trong tab **Google Sheets**, bấm **Tên tab…** để lấy tất cả tên tab, gồm cả tab ẩn, theo thứ tự hiện tại trên Google. Chọn **Liệt kê một dòng** (ngăn cách bằng dấu phẩy) hoặc **Liệt kê theo hàng** (mỗi tên một dòng). Cả hai kiểu có dòng **Tổng N file** ở cuối. Bấm **Sao chép** để đưa danh sách vào clipboard hoặc **Xuất TXT…** để lưu tệp UTF-8.
- Trong bảng **Google Sheets** ở mục **Đối chiếu**, chọn một hoặc nhiều tab rồi nhấn **Ctrl+C** để sao chép tên các tab đã chọn theo thứ tự trong bảng. Tên được ngăn cách bằng dấu phẩy và kết thúc bằng dòng `Tổng: N file`.
- **Đã có** chỉ có nghĩa là trùng tên tab (không phân biệt hoa thường, bỏ khoảng trắng ngoài). Không đối chiếu nội dung ô, không chứng minh dữ liệu đúng. **Có một phần** chỉ dùng khi nhiều tab đích. Màu xanh: chưa có; xám: đã có; cam: một phần; đỏ nhạt: lỗi/trùng nội bộ.
- **Tải tệp đã chọn** dùng chế độ trong mục **Khi trùng tab**. **Tải tệp chưa có** lấy mọi tệp có toàn bộ tên tab đích chưa tồn tại, kể cả tệp ngoài bộ lọc.
- Chế độ mặc định **Chặn tệp trùng tab** bỏ qua cả tệp nếu ít nhất một tab đích đã tồn tại. Muốn xử lý tệp **Có một phần**, chọn một trong các chế độ sau:
  - **Tạo tên khác khi trùng** thêm số thứ tự khi cần. **Thêm hậu tố (mới)** luôn thêm hậu tố rồi chọn số thứ tự nếu tên đó cũng đã có.
  - **Thay sheet (đổi GID)** xóa tab cũ và đưa tab mới vào vị trí cũ. Công thức và liên kết trỏ tới GID cũ có thể bị lỗi.
  - **Thay nội dung (giữ GID)** thay ô, ô gộp, định dạng và độ rộng cột trong tab đích cùng tên. Các đối tượng như biểu đồ, ảnh và quy tắc định dạng có điều kiện thuộc về tab đích vẫn được giữ.
  - **Thay sheet, giữ bản sao** đổi tên tab cũ thành bản lưu rồi tạo tab chính. Công thức tham chiếu có thể vẫn trỏ vào bản lưu.
- Nút Dừng ngừng trước file kế tiếp, không ngắt giữa tác vụ API. Khi có lỗi ở một file, app ghi log và tiếp tục file sau. Khi API không xác nhận kết quả ghi, app không tự gửi lại mù quáng; kiểm tra log/tab `Copy of…` và quét lại trước khi chạy lại. Không chạy đồng thời nhiều app lên cùng một Google Sheets.
- Sau đẩy, app tự đọc lại trạng thái trên Google Sheets. Có thể xuất CSV danh sách đối chiếu; CSV dùng UTF-8 BOM để Excel đọc tiếng Việt.

## 4. Cơ chế và giới hạn

Google Drive API import Excel thành một Google Spreadsheet tạm, Sheets API copyTo sao chép worksheet, batchUpdate đổi tên. Sau khi xong, app đưa **file tạm do chính app tạo** vào thùng rác. Không đưa file đích hoặc file Excel gốc vào thùng rác. Nếu lỗi mạng khiến không dọn được, nhật ký lưu tên `_ESM_TEMP_...` và ID nếu biết; có thể kiểm tra/dọn thủ công. Google Drive sẽ chứa nội dung file Excel trong quá trình import; chỉ dùng tài khoản/trang tính được phép lưu trữ hồ sơ.

Google có thể thay đổi font, công thức, định dạng in, ảnh, conditional formatting, biểu đồ, validation, macro VBA và các tính năng Excel nâng cao. App không sao chép macro thực thi. Công thức tham chiếu chéo tab có thể lỗi vì copyTo từng tab; không bảo đảm giữ nguyên workbook đa tab. Nên thử 1–2 file đại diện và kiểm tra kỹ trước khi đẩy hàng loạt. Google Sheets có giới hạn kích thước và quota riêng; app đẩy tuần tự, cách tối thiểu 2,2 giây giữa các lần ghi, đọc metadata có retry. Không hứa tốc độ cố định. Không retry tự động các thao tác ghi có thể sinh tab trùng.

## 5. Dữ liệu cục bộ và bảo mật

- Linux: `${XDG_DATA_HOME:-$HOME/.local/share}/ExcelSheetsManager/` (XDG phải là đường dẫn tuyệt đối). Windows: `%LOCALAPPDATA%\ExcelSheetsManager\`.
- `config.json`: đường dẫn OAuth JSON, thư mục, link và tùy chọn.
- `token.json`: token OAuth cục bộ. Trên Linux thư mục được đặt 0700 và file nhạy cảm 0600. Token không mã hóa; không chia sẻ. Config, token và checkpoint được ghi thay thế nguyên tử qua file tạm riêng.
- `projects.json` lưu danh sách dự án. `projects/<spreadsheet-id>/` lưu tùy chọn, thống kê số dòng, tệp Excel và bản sao của dự án. Ứng dụng giữ các tệp danh mục và lịch sử từ phiên bản cũ trên máy.
- `activity.log`: lịch sử thao tác, có tên file, tài khoản và chi tiết lỗi. `job_*.json`: checkpoint.
- Đăng xuất xóa token cục bộ, không thu hồi quyền Google từ xa. Muốn thu hồi, vào https://myaccount.google.com/connections.
- Không có dữ liệu gốc hoặc OAuth JSON/token trong ZIP. Không gửi credentials/token vào chat, không commit lên Git.
- Nếu dùng OAuth Desktop JSON cũ từ Windows, chọn lại file JSON trên Linux và đăng nhập; không cần tạo client khác chỉ vì đổi OS. Trình duyệt mặc định (Edge nếu đã đặt) được dùng theo cơ chế webbrowser/OAuth cục bộ của hệ thống.

## 6. Kiểm thử

Linux: `bash TEST_LINUX.sh` (cài pytest nếu cần). Nếu chạy không có màn hình, cài `xvfb` và `xauth` để chạy test GUI qua Xvfb. Windows: `.venv\Scripts\python.exe -m pip install pytest` rồi `.venv\Scripts\python.exe -m pytest -q`.

Bộ test chạy trong thư mục dữ liệu tạm, không gọi Google thật. Bản 2.1.1 đã đạt 35 bài test trên Linux với màn hình ảo; kiểm tra thêm bố cục 1000x650, đường dẫn XDG, quyền file, launcher, loại file khóa LibreOffice và cú pháp Bash. Chưa xác thực OAuth/upload thật, chưa cài dependency trực tuyến hay build PyInstaller trong môi trường tạo ZIP. Báo cáo lịch sử của bản 2.1.1 nằm trong `TEST_REPORT.txt`. Bộ kiểm thử hiện tại bao gồm dự án, liệt kê tên tab, xóa tab và các chế độ tải lên bằng Google API giả lập.

## 7. Mới trong V2.0 — Quản lý tab và CHỈNH FORM IN

Để quản lý tab, đăng nhập, nhập link, bấm **Kết nối** và mở **Google Sheets**. Bảng hiển thị thứ tự thật trên Google. Ctrl/Shift/Ctrl+A để chọn nhiều tab. Chọn phạm vi hồ sơ dạng số, tab đã chọn hoặc tất cả các tab (trừ CHINH_FORM_IN_BAO_CAO). Mở **Quản lý tab**, chọn thao tác, bấm **Xem trước** để đọc kế hoạch trong nhật ký rồi bấm **Thực thi** để ghi. Khi thực thi, app đọc lại dữ liệu.

- Sắp xếp tab theo số tự nhiên, tăng/giảm dần; tab ngoài phạm vi giữ vị trí cuối cùng. Không đổi dữ liệu, không đổi gid. Đổi tên: chọn một tab và nhập tên mới; không sửa tiêu đề hồ sơ tự động (chạy chuẩn hóa sau nếu cần).
- Chuẩn hóa form: nhận diện hàng tiêu đề theo nhãn A:G, khớp toàn bộ sau chuẩn hóa tiếng Việt, chọn hàng duy nhất có điểm cao nhất. Nếu mơ hồ hoặc ô gộp trong vùng dữ liệu giao ranh giới xóa, bỏ qua. Đưa hàng nhãn về hàng 4 và giữ nội dung A4:G4. Tách các ô gộp cũ giao vùng A:G của ba hàng tiêu đề, kể cả ô gộp vượt cột G. Sau đó gộp riêng A1:G1, A2:G2 và A3:G3 để ghi tiêu đề, tên hồ sơ và năm lấy từ C. Tự tính STT và khoảng F theo quy tắc cũ, giữ công thức và khoảng nhập sẵn; F đảo tô vàng, tab đỏ. Không tự điền F trống. Đặt font Times New Roman 15 trong vùng dữ liệu. Đổi toàn bộ chữ trong tab thành màu đen, kể cả màu đặt riêng cho từng đoạn chữ và màu chữ của quy tắc định dạng có điều kiện. A:G căn giữa, wrap, bỏ cố định, viền, tự giãn hàng. Độ rộng mặc định A:G = 55,140,115,470,120,95,105 px; có thể chỉnh 7 số ngay trên giao diện.
- Áp dụng form mẫu: nhập đúng tên tab mẫu. App chỉ lấy style trực tiếp 3 hàng đầu, tiêu đề và hàng thân đầu tiên của mẫu; không sao chép giá trị/công thức/định dạng số. Vẫn ép font 15, độ rộng theo cấu hình và giãn hàng; mẫu không bị chỉnh sửa. Không sao chép chiều cao/độ rộng từ mẫu vì dùng cấu hình 15 mới.
- Mặc định, **Chuẩn hóa form** và **Áp dụng form mẫu** xóa từ cột K trở đi, gồm cả dữ liệu và công thức, rồi ẩn các cột H–J còn lại. Đổi mốc trong ô **Xóa từ cột** và **Ẩn từ cột** (H đến ZZZ). Để trống một ô để bỏ qua thao tác tương ứng. Ứng dụng lưu hai mốc cho lần mở sau. **Xem trước** hiển thị số cột sẽ xóa và ẩn trên từng tab.
- Cắt đuôi mặc định TẮT. Khi bật, chỉ cắt phần đuôi không có giá trị hoặc công thức và dài ít nhất 3 hàng; không cắt từ đoạn 3 hàng trống xen giữa. Không tự xóa hàng đầu nếu hàng đó có dữ liệu. Việc cắt đuôi xét giá trị/công thức, không bảo đảm giữ ghi chú, hình ảnh, định dạng hoặc các cấu trúc không chứa giá trị. Nên sao lưu trước thao tác cấu trúc. Ba hàng tiêu đề A:G sẽ được ghi lại; chỉ sử dụng với tab hồ sơ có cấu trúc phù hợp.
- Điền nội dung: nhập E5 (ví dụ), nhập nội dung, ghi cùng một chuỗi vào cột từ E5 đến hàng cuối có giá trị/công thức. Ghi đè cả công thức cũ và các hàng trống xen giữa, không kéo dài lưới. Bỏ qua vùng giao ô gộp. Chuỗi 001 và =ABC lưu dưới dạng văn bản.
- **Chuẩn hóa mã kèm theo** sửa mã ngay trong cột, từ **Ô bắt đầu** (mặc định **H5**) trở xuống. Ví dụ, `12` và `1 2` thành `1, 2`, `1a 23` thành `1a, 2, 3`, `1Giấy trích lục 5` thành `1, Giấy trích lục, 5`. Nếu Sheets hiển thị `1, 3, 2004` hoặc ngày `01/03/2004`, kết quả là văn bản `1, 3, 4`. Thao tác giữ thứ tự mã và bỏ qua công thức, danh sách đã hợp lệ. Bật **Tô đỏ ô trống** để tô nền các ô rỗng hoặc chỉ có khoảng trắng trong cột đã chọn, đến hàng cuối có dữ liệu của tab. Tùy chọn này mặc định tắt. **Xem trước** cho biết số ô cần sửa và số ô sẽ tô trên từng tab.
- **Xóa nội dung cột** xóa giá trị và công thức trong một cột từ ô bắt đầu (mặc định **G5**) trở xuống, giữ định dạng và cấu trúc cột. Tích **Giữ ô bắt đầu bằng “khuyết”** để giữ các ô có nội dung hoặc kết quả công thức bắt đầu bằng từ đó, kể cả chữ hoa hoặc có khoảng trắng ở đầu. **Xem trước** cho biết số ô sẽ xóa và số ô được giữ theo tùy chọn trên từng tab.
- **Kiểm tra và chuẩn hóa số tờ** kiểm tra từ ô đã chọn (mặc định **F5**) đến hàng cuối có dữ liệu ở bất kỳ cột nào của tab. **Thực thi** dùng số đầu của hàng kế tiếp để hoàn thành khoảng cho hàng đang chỉ có một số. Hàng cuối có thể giữ một số đơn. Ví dụ, ba hàng `1`, `2`, `5` thành `1-2`, `2-5`, `5`.
- Số tờ phải là số nguyên từ 1 đến 500. Số đầu của hàng sau có thể bằng hoặc lớn hơn số cuối của khoảng hợp lệ trước đó. Ví dụ, sau `2-5`, cả `5-9`, `6-9` và `8-9` đều hợp lệ. Dãy kết thúc bằng `59-76`, `77-80`, `89` cũng hợp lệ.
- Khi số cuối nhỏ hơn số đầu, ứng dụng lấy số đầu của hàng ngay sau trừ 1 để sửa số cuối, nếu tạo được khoảng hợp lệ. Ví dụ, `45-20` đứng trước `54-60` được sửa thành `45-53`. Các ô trống, sai định dạng, mốc lùi hoặc thiếu mốc để sửa được tô đỏ. Công thức được kiểm tra theo kết quả và được giữ lại.
- Trong thao tác số tờ, bấm **Xuất lỗi Excel…** để kiểm tra lại phạm vi đang chọn và lưu tệp `.xlsx`. Mỗi lỗi còn lại sau khi tính các khoảng có một dòng ghi tên tab, địa chỉ ô, giá trị, lý do và liên kết mở đúng ô trên Google Sheets. Có thể xuất trước khi thực thi. Nếu có tab bị bỏ qua, báo cáo liệt kê lý do trong trang **Tab chưa kiểm tra**.
- Trong bảng **Đối chiếu**, cột **Màu tab** hiển thị màu của từng tab hoặc nhãn **Không màu**. Vào **Quản lý tab → Thao tác → Thống kê màu và hồ sơ thiếu**, rồi bấm **Xem thống kê** để lấy màu và tên tab mới nhất. Chọn phạm vi **Tất cả tab** để đếm toàn bộ trang tính, kể cả tab ẩn. Với tên dạng `a-b`, số hồ sơ là `b`. Nếu tên chỉ gồm một số, số đó là số hồ sơ. Ứng dụng liệt kê các số thiếu từ 1 đến số hồ sơ lớn nhất trong phạm vi. Các số thiếu liên tiếp được gộp thành khoảng.
- **Kiểm tra trùng thừa** đối chiếu các dòng trong toàn bộ phạm vi tab đã chọn, mặc định từ hàng 5 ở hai cột B và D. Có thể đổi cả hai cột và hàng bắt đầu. Hai dòng cùng nhóm khi cả hai giá trị hiển thị tương ứng đều khớp, kể cả giữa các tab. Việc so sánh bỏ qua hoa thường, đồng thời phân biệt dấu tiếng Việt và khoảng trắng. Dòng có cả hai ô trống được bỏ qua. Bấm **Xuất báo cáo Excel…** để lưu nhóm trùng, tên tab, hàng, nội dung gốc và liên kết tới từng dòng. Bấm **Thực thi…** để quét lại và tô nền đỏ toàn bộ các dòng thuộc mỗi nhóm, kể cả dòng đầu.
- **Báo cáo tác giả khác xã** tìm cụm từ đã nhập trong cột tác giả, mặc định từ **E5** đến hàng cuối có dữ liệu của mỗi tab. Ví dụ, khi nhập `Trung Dũng`, ô hiển thị `UBND XÃ TRUNG DŨNG` khớp. **Thực thi…** xuất tệp Excel và tô đỏ các ô tác giả thiếu cụm từ, kể cả ô trống trong vùng kiểm tra. Excel ghi tên tab, địa chỉ ô, nội dung, lý do và liên kết mở đúng ô. **Xuất báo cáo Excel…** chỉ xuất tệp và dùng được với quyền xem.
- Kiểm tra lỗi: F5 đến hàng cuối có dữ liệu, kể cả hàng trống xen giữa; ô F trống hoặc ô chứa “không rõ” hoặc “không có” ở bất kỳ cột nào được tô đỏ, tab có lỗi cũng được tô đỏ. Không tự xóa màu lỗi cũ khi đã sửa. Chạy riêng, không sửa nội dung. Bỏ cố định: đặt frozen rows/columns = 0.
- Tiến độ: một worker, batchGet theo nhóm tối đa 10 tab, gom tối đa 1200 request/1.8 MB mỗi lô; không chia một thao tác cấu trúc tab. Ghi tối đa khoảng 27 lượt/phút; gặp quota đọc/ghi chờ 65 giây và thử lại tối đa 5 lần. Lỗi 400/403/404 được tách lô tìm tab lỗi. Lỗi mạng không rõ đã ghi hay chưa sẽ giữ pending và dừng để kiểm tra, tránh tự lặp thao tác xóa/chèn.
- Dừng: dừng giữa các lô (không ngắt request đang chạy), nút Tiếp tục dùng checkpoint theo tài khoản + spreadsheet ID, Chạy lại lỗi chỉ lấy tab LỖI đã ghi nhận của lượt hoàn tất. Nút Báo cáo xuất CSV từ checkpoint, không tạo tab báo cáo trên Google. Nhật ký xem trên app hoặc activity.log. Nếu checkpoint có pending, kiểm tra kết quả trên Google trước khi sao lưu/đổi tên file checkpoint thủ công trong thư mục nhật ký rồi tạo lượt mới. Không chỉnh sửa checkpoint trong khi app chạy. Không có trigger chạy khi đóng app.

### Kiểm thử

Xem mục 6 để chạy bộ kiểm thử hiện tại. Hãy thử Xem trước và chạy trên một bản sao Google Sheets trước khi xử lý hồ sơ thật.

## V2.1 — Hiển thị nút đẩy Excel

Hai nút đẩy nằm ngay trên bảng Excel, có số lượng và thông báo điều kiện. Thanh tiến độ và nút Dừng nằm ở chân cửa sổ. Chọn file bằng Ctrl/Shift/Ctrl+A; lựa chọn vẫn được giữ khi lọc. Chế độ bỏ qua không đẩy lại file đã có đủ tab. Sau khi đăng nhập, chọn thư mục và bấm Quét / đối chiếu (kiểm tra quyền chỉnh sửa).

## V2.1.1 — Hỗ trợ Linux

Giữ nguyên quy tắc xử lý Sheets, quyền OAuth, chế độ upload và giới hạn API. Thay font giao diện bằng font có sẵn trên Linux (ưu tiên DejaVu Sans), không đổi font Times New Roman của bảng tính Google. Điều chỉnh kích thước cửa sổ theo màn hình và chia hàng nút quản lý tab để tránh khuất nút. Mở thư mục nhật ký qua xdg-open. Quét bỏ qua file khóa LibreOffice. Không thay đổi dữ liệu Google khi cài app.


## V2.3 — Dự án và sao lưu

- Trong tab **Dự án**, thêm dự án bằng link Google Sheets, chọn **Dùng dự án** để chuyển sang dự án đó, hoặc đổi tên và bỏ liên kết. Khung **Dự án đang dùng** có nút **Đồng bộ** và tùy chọn tự đồng bộ mỗi 60 giây. Menu **Thư mục dự án…** tạo, chọn, mở hoặc nhập tệp vào thư mục Excel. Khi cập nhật từ 2.1.1, link đang lưu trở thành dự án và giữ thư mục Excel đã chọn.
- Trong **Google Sheets**, dùng **Công cụ…** để chuẩn hóa tên, tô hoặc xóa màu, đếm dòng từ hàng 5, đếm một khoảng hồ sơ và đánh lại STT. **Xóa tab…** yêu cầu quyền chỉnh sửa và xác nhận, đồng thời giữ ít nhất một tab hiển thị.
- Trong tab **Dự án**, **Sao lưu… → Tải bản sao XLSX** xuất bảng tính qua Google Drive và lưu kèm JSON trạng thái dự án. Drive giới hạn dữ liệu xuất qua API ở 10 MB. XLSX lưu dữ liệu theo khả năng chuyển đổi của Google và không bao gồm quyền chia sẻ, lịch sử Drive hoặc Apps Script.
