# M3 / TID Test Dashboard

Script Python xuất dashboard HTML và file Excel theo `Copy of DashBoard.xlsx`, có thêm **Location** ở cột đầu tiên. Mỗi dòng là một **TID session × operation M3 khớp**.

## Đổi vị trí kết quả và tách dòng OPN — v1.3.1

- Thứ tự cột: `FIXTURES` → `TEST-PASS` → `TEST FAIL` → `TEST-REPAIRED` → `TEST-REPEAT` → `OPN Description` → `TESTINST` → `OPN Status`.
- Nếu một TID session khớp hai OPN, xuất hai dòng độc lập. Mỗi dòng giữ description, status và số OPN của đúng operation nguồn; không nối description/status bằng `; `. Hai OPN có cùng description/status vẫn là hai dòng.
- Thời gian, fixture và bốn kết quả TID được giữ trên từng dòng OPN. Đây vẫn là giá trị của session nguồn, được lặp lại trên các dòng tương ứng; không phải các số lượng riêng đã phân bổ cho từng OPN. Không cộng chúng qua các dòng OPN để tính tổng TID.
- Chỉ tiêu **TID sessions** đếm session nguồn một lần; số dòng của bảng, phân trang và Excel phản ánh tất cả các dòng OPN. Có nhiều OPN khớp là hành vi được yêu cầu và không tự đánh dấu lỗi ghép.
- Loại description trống / MARRIAGE / MERGING theo từng operation. Operation hợp lệ khác của cùng session vẫn được giữ. Không tách chuỗi FIXTURES theo dấu `;`.

**Cập nhật:** chép đè toàn bộ file trong gói, giữ `.env` và cache, sau đó chạy BAT chính để dựng lại Excel/HTML. TID/M3 raw cache của v1.3.0 tiếp tục dùng được; không cần xóa cache hoặc Refresh toàn bộ. BAT vẫn không tự mở file.

Workbook cũ đã gộp description/status không đủ thông tin để tự suy ra lại đúng cặp OPN. Chạy BAT chính một lần sau cập nhật, thay vì chỉ chạy HTML_From_Excel trên workbook cũ. Chế độ Excel-only sẽ báo rõ nếu phát hiện dữ liệu gộp cũ; không đoán cặp description/status.

Đã kiểm tra 31 trường hợp bằng dữ liệu/driver giả lập, bao gồm giữ đúng cặp description/status, hai OPN giống description, số 0/NULL và bộ lọc theo operation. HTML và Excel xuất từ HTML được kiểm tra bằng DOM giả lập. Chưa chạy Oracle nội bộ hoặc Windows thật.

## Kết quả kiểm tra từ TID — v1.3.0

Thêm 4 cột trong Excel, bảng HTML và Excel xuất từ nút **Export Excel** (từ v1.3.1 đặt ngay sau `FIXTURES`):

| Cột hiển thị | Cột nguồn TID |
| --- | --- |
| TEST-PASS | TEST_PASSED |
| TEST FAIL | TEST_FAILED |
| TEST-REPAIRED | TEST_REPAIRED |
| TEST-REPEAT | TEST_REPEATED |

Lấy đúng giá trị của từng TID session, không cộng theo MO. Khi tách nhiều dòng OPN ở v1.3.1, giữ nguyên kết quả session trên từng dòng. Giữ số 0 là số 0 và giá trị NULL là ô trống. Các bộ lọc MO Status 60–90, 30 ngày và đường dẫn output giữ nguyên; bộ lọc description áp dụng riêng cho từng operation.

**Cập nhật:** chép đè toàn bộ nội dung gói vào thư mục đang chạy, giữ `.env` và cache. Cần cập nhật cả `m3_tid_dashboard.py` và `incremental_cache.py`. Chạy BAT chính một lần để bổ sung 4 trường vào Excel; chưa dùng chế độ HTML_From_Excel với workbook cũ thiếu 4 cột.

Cache TID dùng profile dữ liệu mới nên lần đầu sau cập nhật sẽ tải lại TID trong phạm vi 30 ngày để lấy đủ 4 trường; không cần xóa cache hoặc ép Refresh toàn bộ M3. Profile M3 giữ nguyên. Những lần sau kiểm tra cả 4 giá trị kết quả trong chỉ mục cache, ngoài dấu cập nhật và TS_END: kết quả thay đổi vẫn được tải lại ngay cả khi LASTUPDATE/TS_END chưa đổi. Dữ liệu không đổi tiếp tục lấy từ cache. Nếu nguồn không có dấu cập nhật an toàn thì vẫn kiểm chứng toàn bộ như bản trước.

HTML vẫn nhẹ và dùng `_data.js` lấy nội dung từ Excel. BAT chính tiếp tục không tự mở file. Preview trong gói là dữ liệu giả lập minh họa hai session × hai OPN thành bốn dòng; không phải kết quả truy vấn Oracle nội bộ.

## Chạy xong không tự mở file

`run_M3_TID_Dashboard.bat` mặc định chỉ đồng bộ cache, xuất Excel, `_data.js` và HTML rồi kết thúc; không mở trình duyệt hoặc Excel. Đã bỏ `--open` mặc định trong BAT. Không thêm `pause` hoặc thời gian chờ. BAT Refresh và HTML_From_Excel gọi BAT chính nên cũng không tự mở file.

Nếu đang dùng đủ bản v1.2.2, chỉ cần chép đè `run_M3_TID_Dashboard.bat`; giữ nguyên Python, `.env` và cache. Muốn xem báo cáo, mở `M3_TID_Dashboard.html` thủ công tại thư mục output.

## Tối ưu đọc M3 — v1.2.2

Thay đổi tập trung vào lượng dữ liệu/lượt đọc Oracle, thay vì chỉ hiển thị thêm log:

- Đặt `cursor.arraysize=5000` cho truy vấn kiểm tra cache M3 và truy vấn chi tiết. Bản trước chưa cấu hình arraysize ở cursor kiểm tra cache; `fetchmany(5000)` không tự tăng buffer nội bộ của driver. Giữ prefetch thông thường cho tập kết quả có kích thước biến động. Tham khảo [Tuning Fetch Performance](https://python-oracledb.readthedocs.io/en/v3.4.2/user_guide/tuning.html#tuning-fetch-performance).
- Dùng cursor riêng với buffer nhỏ để dò metadata, tránh áp dụng buffer lớn cho `SELECT * ... WHERE 1=0` trên bảng nhiều cột.
- Batch MO mặc định tăng từ 500 lên 900, giảm số lượt gửi truy vấn khi danh sách MO lớn.
- Tái dùng một kết nối M3 cho bước kiểm tra cache và tải chi tiết; chỉ đóng sau khi đồng bộ M3 xong.
- Điều kiện `TRIM(E.VODOID) IS NOT NULL` nằm trong **ON của LEFT JOIN**, để tránh tải operation không có mã chương trình mà vẫn giữ header MO. Những operation này không thể ghép với TESTINST để tạo dòng báo cáo hợp lệ. Không loại MARRIAGE/MERGING sớm khỏi raw routing: description được lọc tại bước xuất từng dòng operation.
- TID thiếu MONO/ITNO dùng được vẫn được ghi nhận khi phân tích báo cáo, nhưng không tạo truy vấn M3 không cần thiết.

Chép đè toàn bộ gói, giữ `.env` và cache hiện có, rồi chạy `run_M3_TID_Dashboard.bat`. Những MO có routing rỗng mã chương trình có thể được đọc lại một lần sau cập nhật do chỉ mục so sánh đã thu hẹp; cache TID tiếp tục dùng được.

Các cấu hình tùy chọn sau có mặc định sẵn; không cần sửa `.env` để dùng bản này:

```ini
M3_BATCH_SIZE=900
M3_FETCH_ROWS=5000
```

`M3_BATCH_SIZE` nhận 1–900; `M3_FETCH_ROWS` nhận 100–20000. Log sẽ hiện cấu hình buffer và số batch. Kích thước tốt nhất phụ thuộc Oracle/mạng/bộ nhớ máy chạy. Đã kiểm tra dữ liệu báo cáo tương đương sau khi bỏ các operation rỗng mã, header mơ hồ vẫn được giữ để kiểm tra, buffer đặt trước truy vấn và kết nối được tái dùng/đóng đúng. Chưa đo tốc độ trên Oracle nội bộ.

## Chẩn đoán chờ lâu sau bước TID — v1.2.1

Sau `TID sync elapsed`, chương trình chuẩn bị danh sách MO và chuyển sang M3. Bản cũ có khoảng trống log trong lúc kết nối Oracle, đọc metadata và kiểm tra thay đổi routing, nên cửa sổ có thể trông như đang dừng dù tác vụ M3 chưa kết thúc.

Bản này ghi log trước/sau từng giai đoạn M3 và nhắc trạng thái mỗi 15 giây khi lời gọi còn đang chờ. Số MO, batch, dòng index/chi tiết và thời gian từng giai đoạn được hiển thị. Heartbeat chỉ ghi log, không thử lại đăng nhập hoặc truy vấn.

| Log đang hiển thị | Giai đoạn đang chờ |
| --- | --- |
| `M3 Oracle client initialization` | Nạp thư viện Oracle Client nếu cấu hình Thick mode |
| `M3 Oracle connection` | Đăng nhập/kết nối EDWH |
| `M3 metadata PFODS...` | Đọc cấu trúc và dấu thay đổi của bảng M3 |
| `M3 cache-index batch ... execute / fetch` | Kiểm tra phiên bản MO/routing/sản phẩm |
| `M3 detail batch ... execute / fetch` | Tải chi tiết những MO cần cập nhật |
| `M3 cache: compare versions and load changed MOs` | Đối chiếu và cập nhật cache cục bộ |

Bỏ `ORDER BY` ở truy vấn chỉ kiểm tra phiên bản cache vì phần so sánh đã chuẩn hóa thứ tự trong Python. Truy vấn chi tiết và các bộ lọc giữ nguyên. Đây là giảm bớt công việc sắp xếp; thời gian thực tế còn phụ thuộc Oracle và mạng.

Giải nén chép đè toàn bộ gói, giữ `.env` và cache hiện có, rồi chạy `run_M3_TID_Dashboard.bat`. Các profile cache trước đó tiếp tục dùng được; không đổi định dạng cache. `DB_QUERY_TIMEOUT` giữ cấu hình hiện tại, mặc định 600 giây cho mỗi lời gọi M3; thời gian này không phải timeout tổng cho toàn bộ lần chạy.

Đã kiểm tra heartbeat, dọn thread khi lỗi, log trước kết nối, truy vấn index không sắp xếp, đồng bộ cache và xuất dữ liệu offline. Chưa xác định được câu lệnh/kết nối chậm trên Oracle nội bộ nếu chưa có log của lần chạy mới.

## HTML nhẹ, nội dung lấy từ Excel — v1.2.0

HTML chỉ giữ giao diện và mã xử lý, khoảng **27 KB**, không nhúng toàn bộ dòng dữ liệu hoặc file XLSX dạng Base64. Luồng xuất: dựng Excel → đọc sheet `Dashboard` trong XLSX → xuất dữ liệu hiển thị `_data.js` → HTML nạp file đi kèm. Không cần thêm thư viện để đọc Excel ở luồng này.

Ba file cùng thư mục output mạng SG:

- `M3_TID_Dashboard.xlsx`: file Excel nguồn, gồm dữ liệu đầy đủ và `Join review` khi có.
- `M3_TID_Dashboard_data.js`: nội dung hiển thị được xuất từ sheet Dashboard của Excel.
- `M3_TID_Dashboard.html`: giao diện nhẹ để tìm kiếm, lọc và xuất Excel theo bộ lọc.

Giữ cả ba file cùng thư mục khi sao chép. HTML nạp classic script cục bộ để dùng từ `file://`/thư mục mạng, không dùng Fetch để tự đọc XLSX qua trình duyệt. Cặp HTML/dữ liệu có mã phiên bản theo workbook để phát hiện file thiếu hoặc lệch lần cập nhật. Nếu chia sẻ lên HTTP, có tham số phiên bản để giảm dùng nhầm dữ liệu đã cache.

**Cách chạy:**

1. Giải nén toàn bộ bản ZIP, chép đè các file và giữ `.env` hiện tại.
2. `run_M3_TID_Dashboard.bat`: đồng bộ Oracle/cache, xuất Excel rồi tạo dữ liệu và HTML nhẹ.
3. **`run_M3_TID_Dashboard_HTML_From_Excel.bat`**: đọc Excel đã có tại thư mục output rồi xuất lại dữ liệu/HTML; không truy vấn Oracle và không cập nhật cache. Lưu thay đổi trong Excel trước khi chạy BAT này.

Chế độ chỉ đọc Excel giữ thông tin ghép của các dòng trùng khớp dữ liệu hiển thị lần trước; dòng mới/được sửa có thể không còn thông tin ghép Oracle và sẽ được ghi nhận là dòng nguồn Excel. Bộ lọc OPN Description trống / MARRIAGE / MERGING vẫn áp dụng cho bảng HTML. File Excel nguồn không bị ghi đè trong chế độ này.

Nút **Open source Excel** mở/tải file XLSX tại cùng thư mục. **Export Excel** vẫn xuất các dòng đang lọc. Xem HTML không tự đọc Oracle hoặc tự đồng bộ các sửa đổi trong Excel; chạy BAT phù hợp để xuất lại `_data.js`.

```bat
run_M3_TID_Dashboard_HTML_From_Excel.bat
run_M3_TID_Dashboard_HTML_From_Excel.bat --output-dir "C:\MyDashboard"
```

## Cache tăng dần v1.1.0

Mỗi lần chạy vẫn kiểm tra Oracle để lấy dữ liệu mới/đã thay đổi. Các dòng không đổi lấy từ SQLite trên máy chạy. Không dùng cache snapshot cố định theo 15 phút/1 giờ và không chỉ lấy những dòng có `TS_START` mới.

- Lần đầu: đọc đầy đủ phạm vi 30 ngày và tạo `m3_tid_cache.sqlite3`.
- Những lần sau: đọc danh sách ID/MO và dấu thay đổi gọn hơn, chỉ tải chi tiết các ID TID hoặc nhóm MO mới/đã thay đổi. Dữ liệu không đổi lấy từ cache.
- ID không còn trong nguồn/kỳ báo cáo được xóa khỏi profile cache. Session cũ cập nhật `TS_END`, bản ghi bổ sung muộn trong kỳ và MO đổi trạng thái đều được kiểm tra lại.
- TID tự dò cột cập nhật có thật (`LASTUPDATE`, `TS_LASTUPDATE`, ...), kèm `TS_END`; nếu không có thì thử `ORA_ROWSCN`. Có thể khai báo cột thực tế bằng `TID_CACHE_UPDATE_COLUMN` trong `.env`.
- M3 kiểm tra dấu thay đổi của cả header MO (`MWOHED`), operation (`MWOOPE`) và sản phẩm (`MITMAS`), ưu tiên `CHNO` hoặc cặp `LMDT/LMTM`. Không dùng riêng ngày `LMDT` để kết luận dữ liệu trong ngày không đổi.
- Nếu nguồn không có dấu thay đổi dùng được, script đọc đầy đủ nguồn đó để kiểm chứng và ghi rõ `Full source verification` trong log. Trường hợp này không bảo đảm giảm thời gian đọc Oracle. Cột cập nhật do nguồn quản lý phải được cập nhật khi dữ liệu đổi.
- Với `ORA_ROWSCN` ở mức block, Oracle có thể đánh dấu thêm các dòng không đổi; khi đó script tải lại dư một số dòng. Không cần thay đổi cấu trúc bảng hoặc quyền ghi Oracle. Tham khảo [Oracle ORA_ROWSCN](https://docs.oracle.com/en/database/oracle/oracle-database/19/sqlrf/ORA_ROWSCN-Pseudocolumn.html).

**Cách chạy:**

1. Giải nén toàn bộ ZIP, chép đè các file vào folder đang chạy; giữ `.env` hiện tại. Cần có file mới `incremental_cache.py` cạnh `m3_tid_dashboard.py`.
2. Dùng `run_M3_TID_Dashboard.bat` như cũ để đồng bộ tăng dần và xuất báo cáo.
3. Dùng `run_M3_TID_Dashboard_Refresh.bat` khi cần tải lại toàn bộ profile đang chọn. BAT tự động hiện tại cũng đồng bộ tăng dần; có thể truyền `--refresh` để tải đầy đủ.

Cache mặc định tại `%LOCALAPPDATA%\MX_TID_M3_dashboard\m3_tid_cache.sqlite3`, tách riêng theo máy/tài khoản và cấu hình nguồn/bộ lọc. Không đặt SQLite trên thư mục SMB; HTML/Excel vẫn xuất vào đường dẫn mạng SG của v1.0.3. Có thể đổi cache bằng `DASHBOARD_CACHE_DIR` hoặc `--cache-dir`. Không cần cài thêm thư viện SQLite.

Log có `TID cache` / `M3 cache` với số lượng `checked`, `reused`, `downloaded`, `removed` và thời gian xử lý từng nguồn. Số M3 tính theo nhóm MO, số TID tính theo ID. Nếu nguồn lỗi, script báo lỗi; không âm thầm xuất cache cũ thành dữ liệu mới. Cache nguồn đã đồng bộ thành công có thể được dùng cho lần chạy lại nếu nguồn còn lại bị lỗi.

Các tùy chọn:

```bat
run_M3_TID_Dashboard.bat
run_M3_TID_Dashboard_Refresh.bat
run_M3_TID_Dashboard.bat --no-cache
run_M3_TID_Dashboard.bat --cache-dir "C:\MX_Cache\TID_M3"
```

Chế độ đọc file offline không dùng cache Oracle. Bộ kiểm tra: `python -m unittest discover -s tests -v`. Đã kiểm tra đồng bộ bằng dữ liệu/driver giả lập; chưa đo tốc độ hoặc kiểm tra metadata trên Oracle nội bộ.

## Đường dẫn output v1.0.3

HTML và Excel mặc định được xuất vào thư mục mạng sau khi chạy thành công:

```text
\\pfsg-netapp2.ap.p-f.biz\files\87-Manufacturing-Excellence\_Common\04-M+S-SEA-DASH BOARD\Raw_data\TID_M3_dashboard
```

Áp dụng khi chạy Python trực tiếp, BAT thủ công và BAT tự động. File summary JSON và log tiến độ Python cũng nằm trong thư mục kết quả này; run log của BAT thủ công nằm cạnh BAT như trước. Có thể dùng `--output-dir "..."` để chọn thư mục khác cho một lần chạy.

Chỉ cần thay `m3_tid_dashboard.py` nếu đã cập nhật đầy đủ v1.0.2. Khi cập nhật bằng ZIP, chép đè các file trong gói, giữ `.env` hiện tại rồi chạy lại BAT.

## Cập nhật v1.0.2

- Loại khỏi bảng chính các dòng có `OPN Description` trống hoặc chứa `MARRIAGE` / `MERGING`, không phân biệt chữ hoa/thường. Áp dụng sau khi ghép TID với M3, nên dòng không tìm thấy operation và có description trống cũng được loại. Từ v1.3.1, áp dụng riêng cho từng operation thay cho description gộp.
- Điều kiện này áp dụng cho HTML, Excel Python và Excel xuất từ HTML. Số dòng bị loại được ghi trong summary/log với các khóa `excluded_opn_description*`.
- Đổi các cột M3 từ vàng sang xanh da trời nhạt (`#DDEBF7` trong Excel; cùng tông màu trên HTML).
- Giải nén, chép đè các file trong gói vào folder đang chạy rồi chạy lại BAT. Cần cập nhật cả `m3_tid_dashboard.py`, `dashboard_template.html` và `xlsx_styles.xml` để áp dụng đủ thay đổi.

## Bản sửa Oracle ODBC v1.0.1

Log `HYC00 ... Optional feature not implemented ... SQLSetConnectAttr` cho thấy driver từ chối một thuộc tính kết nối. Bản 1.0.0 truyền thêm `readonly=True`, `autocommit=True`, login timeout và đặt `connection.timeout`; các tùy chọn này có thể không được Oracle ODBC trên máy hỗ trợ.

**Cập nhật:** chỉ thay `m3_tid_dashboard.py` bằng file trong ZIP này, giữ file `.env` đã nhập tài khoản/mật khẩu và chạy lại `run_M3_TID_Dashboard.bat`. Các file template và BAT vẫn dùng như cũ.

Bản sửa dùng đúng cách của `test_adaptor_usages.py`: `pyodbc.connect(connection_string)`, không đặt thêm các thuộc tính kết nối trên. Truy vấn TID vẫn chỉ là `SELECT`, với mốc thời gian truyền bằng bind parameters. `DB_QUERY_TIMEOUT` tiếp tục áp dụng cho kết nối M3 qua `oracledb`; timeout của TID theo cấu hình DSN/driver.

Khi chạy đúng file mới, log có `Dashboard v1.0.1` và `TID ODBC: plain connection; optional connection attribute overrides disabled`. Lỗi đăng nhập và lỗi thuộc tính ODBC có thông báo ngắn, mật khẩu được che và bỏ ký tự NUL.

Đã kiểm tra bằng driver giả lập từ chối thuộc tính tùy chọn và chạy xuất HTML/XLSX offline. Chưa kiểm thử đăng nhập trên Windows/Oracle nội bộ của bạn.

## Chạy nhanh trên Windows

1. Giải nén toàn bộ ZIP vào một folder. Giữ các file Python, HTML template, JS, XML và BAT cùng folder.
2. Copy file `.env` đang dùng với các script M3/TID vào folder này. Nếu chưa có, copy `.env.example` thành `.env` và điền kết nối.
3. Kiểm tra `TID_UTC_OFFSET`: đặt theo múi giờ của **TS_START / TS_END được lưu trong TID**. Mặc định `+07:00` (Việt Nam). Nếu TID lưu UTC, đổi thành `+00:00`. Giá trị này xác định mốc “bây giờ” khi lọc 30 ngày.
4. Nếu Python đang chọn chưa có thư viện, chạy `install_requirements.bat` một lần.
5. Chạy `run_M3_TID_Dashboard.bat` để lấy dữ liệu và xuất file. Mở HTML thủ công khi muốn xem.

BAT chạy thủ công chọn Python theo file BAT tham khảo: ưu tiên `C:\Program Files\Python313\python.exe`, sau đó `C:\FWTools\WinPython-202103\python-3.9.5.amd64\python.exe`. Có thể chỉ định đường dẫn khác:

```bat
set "DASHBOARD_PYTHON=C:\YourFolder\python.exe"
run_M3_TID_Dashboard.bat
```

BAT chạy thủ công hiển thị tiến độ stdout ngay trong cửa sổ, không dừng chờ phím và không có `pause` hoặc thời gian đợi được chèn thêm. Stderr và chẩn đoán native crash ghi vào `m3_tid_dashboard_run.log` cạnh script, được in ra sau khi Python kết thúc nếu có nội dung. Python chạy unbuffered và bật `faulthandler`; log tiến độ đầy đủ `m3_tid_dashboard.log` vẫn nằm tại thư mục kết quả. Mã thoát của Python được trả về cho chương trình gọi BAT.

Chỉ có dòng `[1/5] TID` chưa đủ xác định nguyên nhân dừng. Chạy lại bằng BAT này để lấy lỗi và mã thoát đầy đủ.

`run_M3_TID_Dashboard_Auto.bat` chạy không mở trình duyệt, không `pause`, phù hợp Windows Task Scheduler. BAT này chỉ lấy dữ liệu khi được chạy; gói này không tự tạo lịch chạy.

Máy chạy cần truy cập được EDWH và có ODBC DSN/driver tương ứng với `TID_CONNECTION_STRING`. Dùng cùng cấu hình kết nối đang chạy được trong script đính kèm. Mật khẩu không được ghi vào HTML/Excel.

## Phạm vi dữ liệu

- Lấy **30 × 24 giờ gần nhất**, kết thúc tại thời điểm bắt đầu chạy script.
- Điều kiện thời gian: `start <= TID.TS_START < end`. Không lọc theo ngày tạo/bắt đầu MO của M3. Vì vậy MO tạo trước kỳ vẫn được lấy nếu có TID session bắt đầu trong kỳ.
- Chỉ lọc **MO Status**: `MWOHED.VHWHST BETWEEN 60 AND 90`, bao gồm 60 và 90.
- **Không lọc OPN Status**. Hiển thị đúng `MWOOPE.VOWOST` của operation được ghép.
- Mặc định lấy tất cả FACI/WHLO và company. Muốn giới hạn, đặt `M3_LOCATIONS` / `M3_COMPANY` trong `.env`.
- Giữ nguyên các session riêng biệt, không cộng dồn, không tách mỗi fixture thành một dòng, không cộng MO Qty qua các session.
- TS_END trống được giữ trống ở cả cột ngày và giờ. Không tự thay bằng thời điểm hiện tại.

## Mapping Location

Location được suy ra từ FACI/WHLO của M3, ưu tiên FACI có tên nhận diện được. Nếu không có tên trong bảng, giữ nguyên mã M3 để không tự loại bỏ site.

| Mã M3 | Location hiển thị |
| --- | --- |
| BT1, BT | BT1 |
| MF1, SG1, SG | MF1 |
| VN1, VN | VN1 |
| CZ2, CZ | CZ |
| H, HU | H |
| MA1, MHM | MHM |

## Cột và nguồn dữ liệu

Các cột M3 tô **xanh da trời nhạt**. TS_START / TS_END được tách thành bốn cột ngày/giờ theo yêu cầu.

| Thứ tự | Cột | Nguồn / field |
| --- | --- | --- |
| 1 | Location | Quy đổi `MWOHED.VHFACI` / `VHWHLO` theo bảng trên |
| 2 | MO Status | M3 `MWOHED.VHWHST` |
| 3 | MONO | M3 `MWOHED.VHMFNO` |
| 4 | ITNO | M3 `MWOHED.VHPRNO` |
| 5 | Product Name | M3 `MITMAS.MMITDS`, ghép theo company + item |
| 6 | MO Qty | M3 `MWOHED.VHORQA` |
| 7 | TS_START_DAY | Phần ngày của TID `TS_START` |
| 8 | TS_START_TIME | Phần giờ của TID `TS_START` |
| 9 | TS_END_DAY | Phần ngày của TID `TS_END` |
| 10 | TS_END_TIME | Phần giờ của TID `TS_END` |
| 11 | SYSTEMTYPE | TID `SYSTEMTYPE` |
| 12 | FIXTURES | TID `FIXTURES`, giữ nguyên chuỗi |
| 13 | TEST-PASS | TID `TEST_PASSED` |
| 14 | TEST FAIL | TID `TEST_FAILED` |
| 15 | TEST-REPAIRED | TID `TEST_REPAIRED` |
| 16 | TEST-REPEAT | TID `TEST_REPEATED` |
| 17 | OPN Description | M3 `MWOOPE.VOOPDS` của operation khớp test program |
| 18 | TESTINST | TID `TESTINST`, giữ nguyên giá trị gốc |
| 19 | OPN Status | M3 `MWOOPE.VOWOST` của operation khớp test program |

## Nguyên tắc ghép M3/TID

1. Đọc TID trong kỳ qua ODBC, dùng `TID_TABLE` / `TID_CONNECTION_STRING` như script `test_adaptor_usages.py`.
2. Tra M3 theo danh sách MONO, mặc định 900 MO mỗi batch từ v1.2.2 (cấu hình bằng `M3_BATCH_SIZE`). M3 kết nối qua `ALS_DB_*` như script routing đính kèm.
3. Ghép header bằng **MONO + ITNO**. M3 giữ khóa company/facility/warehouse để phát hiện trường hợp một cặp MONO/ITNO tồn tại ở nhiều site.
4. Ghép operation bằng **TESTINST ↔ MWOOPE.VODOID**. Ưu tiên mã chính xác sau khi bỏ khoảng trắng. Với mã 908-, hỗ trợ các cách viết tương đương như `908-A4M0E`, `908-A4M0_E` và `908-A4M0_E-P`, nhưng phải giữ đúng index `E`. Khi cả hai phía có suffix stage như `-P` / `-F`, suffix phải giống nhau.
5. Không tìm thấy operation: OPN Description trống nên session được loại khỏi bảng chính theo bộ lọc v1.0.2. Dòng có description chứa `MARRIAGE` / `MERGING` cũng được loại.
6. Nhiều operation khớp: xuất **một dòng cho mỗi operation**, giữ đúng description/status của operation đó. Số OPN nằm trong tooltip HTML. Chỉ đưa vào `Join review` nếu có vấn đề dữ liệu khác; nhiều operation không tự tạo lỗi ghép. TID không có số OPN nên script hiển thị tất cả operation phù hợp, không tự chọn một operation duy nhất.
7. Không tìm thấy MO/item có status/location đã chọn, hoặc có nhiều M3 header phù hợp: không đưa vào bảng chính, ghi lý do vào `Join review`.

Không áp dụng các bộ lọc riêng của báo cáo khác như loại order type, `MBPUIT`, fixture bắt buộc, hoặc chỉ tên operation chứa TEST.

## File kết quả

Trong thư mục mạng output nêu ở đầu README:

- `M3_TID_Dashboard.html`: HTML nhẹ, đọc file `_data.js` cùng thư mục; không cần CDN, web server hoặc Excel cài trên máy xem.
- `M3_TID_Dashboard_data.js`: dữ liệu hiển thị được xuất từ sheet Dashboard của Excel; cần giữ cùng HTML.
- `M3_TID_Dashboard.xlsx`: dữ liệu đầy đủ, sheet `Dashboard`; thêm `Join review` khi có dòng cần kiểm tra ghép dữ liệu.
- `M3_TID_Dashboard_summary.json`: mốc thời gian, bộ lọc và số dòng.
- `m3_tid_dashboard.log`: log các bước và tiến độ tra M3.

Mỗi lần chạy cập nhật các tên file trên. Đóng file Excel kết quả trước khi chạy lại. HTML là snapshot tại lần chạy gần nhất; mở lại HTML không tự truy vấn database.

Trên HTML:

- Tìm MONO, ITNO, tên sản phẩm, fixture, test program.
- Lọc Location, System type, MO Status, tình trạng ghép và ngày TS_START.
- Bấm tiêu đề cột để sắp xếp; bảng phân trang để đọc dữ liệu lớn.
- **Export Excel**: xuất tất cả dòng đang lọc, bao gồm các trang chưa hiển thị, theo thứ tự đang sắp xếp.
- **Open source Excel**: mở/tải file Excel nguồn tại cùng thư mục, có cả `Join review` khi có, không nhúng XLSX vào HTML.
- Excel giữ MONO/ITNO dạng text, ngày/giờ dạng giá trị Excel, có AutoFilter, cố định header và bốn cột đầu.

## Ví dụ lệnh

```bat
python m3_tid_dashboard.py
python m3_tid_dashboard.py --locations VN1,MF1
python m3_tid_dashboard.py --locations CZ,MHM --company 1
python m3_tid_dashboard.py --days 30 --output-dir "H:\0000. Global MX\M3_TID_Dashboard"
python m3_tid_dashboard.py --end 2026-12-01T17:00:00
```

Chạy offline với hai file raw export (không kết nối DB):

```bat
python m3_tid_dashboard.py --tid-file TID.xlsx --m3-file M3_Routing.xlsx --end 2026-12-01T17:00:00
```

Offline nhận `.xlsx`, `.csv` hoặc `.json`. File TID cần `MONO, ITNO, SYSTEMTYPE, FIXTURES, TESTINST, TS_START, TS_END`; `ID` tùy chọn. M3 cần các field theo query trong script, hoặc các tên tương đương của file routing (`MO_NO, PRODUCT, MO_STATUS, MO_QTY, PRODUCT DESCRIPTION, OP_NAME, DOCS_ID`) và **OPN_STATUS**. FACI/WHLO cần có để xuất Location. `--tid-sheet` / `--m3-sheet` chọn sheet cụ thể.

`Test_adaptor_usages.zip` được dùng để tham khảo kết nối TID. Các Excel usage bên trong ZIP đã tổng hợp/tách fixture và thiếu một số field cần cho dashboard này, nên không dùng làm raw input thay cho bảng TID.

## Bản xem thử và kiểm tra

`Preview_from_Excel.html` dùng 56 dòng từ Excel mẫu, đi cùng `Preview_from_Excel.xlsx` và `Preview_from_Excel_data.js`. Bốn cột ngày/giờ được tách từ hai timestamp gốc. Location trong preview để trống vì mẫu không có FACI/WHLO. Đây không phải dữ liệu live 30 ngày.

Đã kiểm tra logic Python với các tình huống status 60/90, ranh giới thời gian, đổi ngày qua 00:00, TS_END trống, khác index/stage test program, nhiều operation, trùng MO ở nhiều site và mapping Location. Đã chạy đường xử lý offline với `TID.xlsx` đính kèm và dữ liệu M3 kiểm thử. Bộ kiểm tra JavaScript xác nhận lọc và xuất Excel qua nhiều trang; đối chiếu 56 dòng × 15 cột cho kết quả Excel Python/JavaScript giống nhau. Chưa kiểm thử trực tiếp trên Windows, database nội bộ hoặc trình duyệt thật của bạn.
