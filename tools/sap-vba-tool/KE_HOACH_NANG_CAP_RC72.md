# MA Logistics Flow 1.8 · Kế hoạch nâng cấp RC71 → RC72

Ngày lập 05/12/2026. Bản chạy kèm theo là RC71 Portable. RC72 là phiên bản dự kiến. Mục tiêu ưu tiên là chốt ca bằng một lần bấm, ghi đúng hai sheet Excel đang sử dụng và giải thích được số mã phát sinh.

## 1. Điểm xuất phát và ví dụ nghiệm thu

| Hạng mục | Đã xác minh ở RC71 | Đích cần đạt |
|---|---|---|
| Chọn ORDER | Tự chọn sheet chi tiết duy nhất hoặc sheet duy nhất còn Pending/cấp một phần. Khi có nhiều ứng viên đang hoạt động, người dùng chọn và app nhớ. | Dùng đúng sheet xuyên suốt tra cứu, lấy mốc S1, tính kết quả S2 và lưu. |
| Sản lượng VF5 ngày 04/12 | Đối chiếu 129 mã. Có 66 mã từ Pending, tổng cấp bằng 0 sang Done có tăng tổng cấp. Trong đó 31 mã còn NOTE “Đã ra đơn, chờ cấp”, 35 mã có NOTE trống. Cả 66 đều có AF trống. Có thêm 21 mã phát sinh một phần. | Phân biệt số thay đổi trong ORDER, số theo bộ lọc Pivot và số có bằng chứng thực cấp trong ca. |
| Hàng thùng VF5 | Cùng 12 mã hàng thùng ở hai file. Cuối S2 có 7 Done, 3 một phần, 2 Pending. RC71 hiển thị 2 ở cột Cấp theo giờ. | Cùng phạm vi phải hiện 12/129, xấp xỉ 9,3%. Cấp thêm hàng làm đổi sản lượng và trạng thái. |
| Lưu cuối ca | Nút hiện hỏi xác nhận. Hàm ghi mở một Excel riêng. File đang mở tại máy có thể thành ReadOnly ở phiên thứ hai. Mẫu có cột K là ODBS trong khi code đòi Hoàn thành. Cùng ngày/ca/TL bị chặn lưu lại. | Ghi trực tiếp theo mẫu đang dùng và cập nhật đúng khối ca. |
| In, MIGO và tra WH | RC71 có thao tác theo dòng đã chọn, tiếp tục xử lý PDF, nhận bảng WH từ người khác và hỗ trợ gợi ý số phiếu có thể sửa tay. | Kiểm thử hồi quy các luồng này cùng bản báo cáo mới. |

## 2. Ưu tiên 1 · Ghi báo cáo vào đúng workbook

Điểm chỉnh trong mã nguồn kèm ZIP là nút xuất ở `zone_report_ui.py`, hàm `archive` ở `zone_daily.py`, tìm workbook tại `zone_excel_live.py` và mở Excel riêng tại `zone_shift.py`. Giới hạn thay đổi chế độ lưu vào luồng báo cáo để bảo toàn các quy trình ghi ORDER.

1. Khi bấm **Lưu cuối ca**, chụp một bộ dữ liệu chung cho hai bảng. Giữ ngày, ca nghiệp vụ, TL, phạm vi KHSX, bộ lọc ca chạy, tùy chọn ẩn ngày cũ, file/sheet ORDER và mốc bàn giao. Kiểm tra ORDER vừa thay đổi trước khi ghi. Hai bảng dùng cùng thời điểm nhưng vẫn theo phạm vi riêng như giao diện.
2. Tìm workbook báo cáo theo đường dẫn đầy đủ trong các phiên Excel cục bộ mà người dùng hiện tại truy cập được. Xử lý đường dẫn ổ mạng và UNC cùng trỏ một file. Hai file trùng tên ở hai thư mục phải được phân biệt.
3. Nếu tìm thấy workbook có quyền ghi, dùng chính workbook đó. Bấm Lưu là đồng ý lưu cả những chỉnh sửa tay đang có trong workbook. Giữ nguyên cửa sổ và sheet đang xem. Nếu chưa mở, mở một phiên nền, ghi, lưu và chỉ đóng phiên do app tạo.
4. Khi Excel báo có khóa ghi từ bên ngoài, chỉ hiện **Thử lại / Hủy** với đúng tên file báo cáo. Thử lại phải tìm workbook và kiểm tra khóa lại. Khi chỉ biết ReadOnly, báo đúng trạng thái. Tách thông báo thiếu quyền thư mục, Excel đang sửa ô, sheet bảo vệ, file bị di chuyển và lỗi khi Save. Chế độ theo dõi vẫn chỉ đọc.
5. Kiểm tra đủ hai sheet, quyền ghi, cột bắt buộc và khối dữ liệu trước lần sửa đầu tiên. Lập danh sách thay đổi, lưu trạng thái các ô, công thức, vùng gộp và định dạng sẽ đụng tới để hoàn tác cả hai bảng nếu ghi lỗi. Với workbook đang mở, giữ cả chỉnh sửa tay trước khi bấm. Nếu Save trả lỗi không rõ kết quả, đọc lại bản đã lưu trước khi cho phép ghi lại.
6. Đọc lại từng nhóm và hai dòng tổng, lưu workbook một lần. Chỉ báo thành công sau khi xác minh bản lưu. Hiện ngày/ca/TL, tên file và dải dòng ở cả hai sheet. Bấm hai lần khi đang ghi chỉ tạo một tác vụ.

## 3. Ưu tiên 1 · Ánh xạ mẫu Excel và lưu nhiều lần trong ca

| Sheet | Dữ liệu và quy tắc ghi |
|---|---|
| Tình trạng cấp NVL | Mẫu đã kiểm tra có B–E là Ngày, Ca, TL, KHSX dùng lọc. G–J là KHSX trình bày, Xe, Ca SX, Order. K là ODBS. L–Q lần lượt là Hoàn thành, 1 phần, Pending, Tập kết, Cấp theo giờ, Hết tồn. R–V là năm tỷ lệ. W là Ghi chú. Bảo toàn chỉ tiêu bổ sung ở Z. |
| Kết quả cấp NVL | B–D là Ngày/Ca/TL. F–L gồm KHSX, Xe, Ca SX, Hoàn thành, 1 phần, Tập kết, Tổng. Mẫu có KPI ở O. Tìm Tỷ lệ và Ghi chú theo tiêu đề. Nếu cần bổ sung, chỉ dùng cột đã kiểm tra trống cả tiêu đề lẫn dữ liệu. Giữ công thức KPI. |
| Các sheet khác | Giữ nguyên dữ liệu, bộ lọc, công thức và bố cục. Sheet phụ có bảng copy không phải đích lưu. |

- Tìm tiêu đề theo từng sheet, chuẩn hóa dấu, khoảng trắng, xuống dòng và tên tương đương. Hai cột KHSX có vai trò khác nhau nên nhận diện theo khu vực của mẫu. Nếu thiếu hoặc trùng cột bắt buộc, báo tên sheet/cột trước khi ghi. Hỗ trợ cả mẫu cũ thiếu cột ODBS.
- Dùng ngày Excel thực cho ngày ca và KHSX. Kiểm thử cả 04/12 và 05/12 trên máy đặt định dạng tháng/ngày. Đối chiếu giá trị ngày đã lưu, không chỉ nhìn chuỗi hiển thị.
- Ca mới ghi nối tiếp. Cùng ngày + ca + TL thì cập nhật khối đã có. Ghép chi tiết theo KHSX/model và nhóm ca SX khi có phân nhóm riêng. Đọc cả giá trị KHSX trong ô gộp. Chèn thêm nhóm mới trước dòng Tổng, giữ ghi chú tay và KPI theo đúng nhóm khi vị trí thay đổi. Chỉ có một dòng Tổng cho mỗi khối ca ở mỗi sheet.
- Phạm vi nhỏ hơn lần lưu trước có thể là thao tác xem tạm. Đề xuất cập nhật các nhóm có trong phạm vi đang lưu, giữ nhóm ngoài phạm vi và tính lại tổng trên toàn khối. Báo rõ phạm vi cập nhật khi số tổng toàn khối khác bảng đang lọc. Chỉ xóa nhóm khi xác định đã bị rút khỏi ORDER trong lần chốt toàn phạm vi.
- ODBS lấy từ các dòng được nhận diện là OD bổ sung của đúng nhóm và ca. Kiểm thử mail bổ sung được đọc lại, một mail nhiều mã, một mã xuất hiện nhiều dòng và ca đêm qua ngày. Phân biệt giá trị 0 đã xác định với thiếu nguồn. Nếu thiếu nguồn mà mẫu đã có số tay thì giữ số đó. Giữ nội dung ghi chú do TL nhập khi app không có nội dung thay thế.

## 4. Ưu tiên 2 · Sản lượng, tỷ lệ và hàng cấp theo giờ

1. Chốt mốc đầu ca theo file và sheet bàn giao. Hỗ trợ file S2 tạo tay chưa dọn Done và file đã dọn. File ca trước đã chốt có thể dùng lại làm mốc. Đọc phiên bản đã lưu của ca mới khi máy theo dõi chỉ có quyền đọc.
2. Đối chiếu theo OD/mã, KHSX, model, trạm và thông tin phân biệt dòng. Lưu tổng cấp đầu/cuối ca cùng SL của từng lượt. Nếu đổi SL giữa các lượt nhưng tổng không đổi, ghi nhận chỉnh sửa để truy vết. Khi tổng tăng và chuyển từ thiếu sang đủ, ghi nhận hoàn thành theo thay đổi ORDER. Cấp một phần từ ca trước được hoàn tất trong ca mới vẫn là phát sinh.
3. Với ca S2 nêu trên, chi tiết phải truy ra đủ 66 mã hoàn thành, gồm 31 còn NOTE và 35 NOTE trống. Tỷ lệ 87/129 làm tròn thành 67% là tỷ lệ mã thay đổi của nhóm. Nếu hiển thị tỷ lệ riêng cho hoàn thành thì dùng 66/129. Khi sử dụng nghiệp vụ “thực cấp trong ca”, cần thống nhất bằng chứng như giờ giao dịch gắn đúng OD hoặc xác nhận bàn giao. Chưa dùng NOTE trống để tự gán 35 mã sang ca khác.
4. Dùng chung bộ nhận diện Packing cho tra cứu, báo cáo và xuất Excel. Với phạm vi KHSX/model cố định, đếm mã thùng ngay cả khi đã Done, cấp một phần hoặc hết tồn. Đếm rõ theo mã hay theo dòng OD và dùng cùng đơn vị ở mẫu số. Nếu một mã có nhiều OD, hiển thị được số dòng trong chi tiết.
5. Hàng thùng là thuộc tính có thể trùng với trạng thái. Tính Tổng tỷ lệ theo hợp các mã/dòng đạt điều kiện trong cùng phạm vi để mỗi đối tượng chỉ tính một lần. Tỷ lệ toàn bảng tính từ tổng tử số và mẫu số. Đồng bộ cách tính giữa màn hình, copy, ảnh PNG và hai sheet.
6. Khi cần giải thích số lệch, mở chi tiết tại dòng KHSX/model, hiện mã, trạng thái đầu/cuối, lượng tăng, Packing, NOTE và căn cứ đối chiếu. Ghi rõ trường hợp chưa ghép được; các dòng đã ghép thành công phải tự hết nhãn cần đối chiếu.

## 5. Kiểm thử các chức năng đang dùng

| Luồng | Tình huống phải chạy | Kết quả mong đợi |
|---|---|---|
| ORDER và bàn giao | Chỉ ORDER1 hợp lệ; ORDER chỉ Done; hai sheet đều có dòng cần cấp; đổi sheet; người khác lưu file | Chọn đúng nguồn, chỉ hỏi khi cần, tên sheet rõ, không lẫn kết quả hay mốc ca. |
| Tồn và MIGO | Lọc hết tồn, chỉ còn tồn line; chọn FT, loại QT; EA/PC; user đổi layout; một mã bị hold giữa lượt | Phạm vi check khớp bộ lọc. Tồn kho bằng 0 vẫn hiện tồn line riêng. Dùng lại layout đã xác nhận, bỏ mã lỗi xác định được, các mã còn lại tiếp tục. |
| Ra đơn | Chuyển ngày KHSX; sửa số tay; cấp bù; nhóm có OB và chưa có OB; Post trả kết quả không rõ | Gợi ý theo số lớn nhất đúng ngày; sửa tay giữ nguyên; cấp bù theo ngày và dãy ba số. Giữ OB đã sinh với Chờ số. Xác minh lượt chưa rõ trước khi gửi lại. |
| Check WH và PDF | Hai user có SQL riêng; dán WHO–số phiếu và PDF SAP; lỗi in giữa lượt; nhiều WHO trong một OB | Gán đúng WHO, tiếp tục bằng số gốc, mở đúng PDF của lượt, kiểm tra số liên. Không phát sinh đơn SAP mới khi in lại. |
| Dữ liệu và giao diện | Mất đường dẫn SQL, máy theo dõi chỉ đọc; đang chạy MIGO chuyển tab; lọc mail ca trước | Cho chọn lại nguồn dữ liệu; chỉ người có quyền mới ghi. Tiến độ chỉ hiện khi chạy. Không nhập lẫn sản lượng hay mail của ca trước vào ca hiện tại. |

## 6. Trình tự triển khai và điều kiện phát hành

| Bước | Việc thực hiện | Bằng chứng cần có |
|---|---|---|
| A · Dữ liệu thử | Tạo bản sao mẫu cũ và mẫu có ODBS/KPI, ca mới và ca đã lưu. Dùng số liệu tổng hợp khi lưu test trong Git. | Danh sách trường và kết quả kỳ vọng cho từng nhóm, có ví dụ ô gộp, ghi chú tay và ngày dễ đảo. |
| B · Lưu theo mẫu | Tách chuẩn bị dữ liệu, nhận diện workbook, lập thay đổi và ghi. Chạy với file đóng, file đang mở trên cùng máy có chỉnh sửa và file do máy thứ hai giữ khóa. | Máy cục bộ ghi trực tiếp, máy thứ hai có Thử lại/Hủy. Các thay đổi trước đó vẫn có. Không ảnh hưởng phiên Excel khác. |
| C · Lặp và phục hồi | Lưu cùng ca hai lần, mở rộng đến KHSX mới, lọc hẹp lại, gây lỗi khi ghi sheet thứ hai và khi Save. | Giữ một khối/ca, một dòng Tổng/sheet; tra lại đúng dữ liệu sau khi mở file. Khi lỗi nêu được bước lỗi, không báo thành công khi chỉ một sheet đã ghi. |
| D · Đối chiếu chỉ tiêu | So S1/S2, trường hợp sửa ô SL, hàng thùng Done/partial, một mã nhiều OD. So số từ màn hình, ảnh, copy và Excel. | Tái hiện 66/31/35 và 12 mã thùng của VF5. Tổng và tỷ lệ cùng phạm vi khớp giữa các đầu ra. |
| E · Phát hành | Chạy lại kiểm thử RC71 từ EXE đã đóng gói. Thử thực tế trên Windows có Excel và SAP với hai user trước khi áp dụng ca sản xuất. | Lưu phiên bản mẫu, kết quả từng ca thử, lỗi còn lại và SHA-256 ZIP. Nếu cần quay lui, dùng lại RC71 và bản sao báo cáo trước lần thử. |

**Bàn giao của bản RC72 sau nghiệm thu** gồm ZIP chạy được, ghi chú thay đổi, hướng dẫn một lượt lưu cuối ca và kết quả thử Windows/Excel. Gói hiện tại là mốc RC71 để tái hiện và so sánh. SHA-256 của ZIP RC71 là `4c5d8eebd1bde7225ece705a07f11a3bcc4d119b447e911d6b5467fc46daedac`.

## 7. Tải và mở RC71 trên Windows

Tải cả [phần 001](MA_Logistics_Flow_v1.8_RC71_PORTABLE.zip.001) và [phần 002](MA_Logistics_Flow_v1.8_RC71_PORTABLE.zip.002) bằng nút Download raw file trên GitHub. Đặt cả hai trong cùng thư mục, giữ đúng tên. Mở Command Prompt ở thư mục đó rồi chạy lệnh sau.

```bat
copy /b MA_Logistics_Flow_v1.8_RC71_PORTABLE.zip.001+MA_Logistics_Flow_v1.8_RC71_PORTABLE.zip.002 MA_Logistics_Flow_v1.8_RC71_PORTABLE.zip
certutil -hashfile MA_Logistics_Flow_v1.8_RC71_PORTABLE.zip SHA256
```

Đối chiếu SHA-256 ở mục 6, giải nén ZIP vừa ghép rồi mở MA_Logistics_Flow.exe. Tổng kích thước ZIP là 16.819.214 byte.
