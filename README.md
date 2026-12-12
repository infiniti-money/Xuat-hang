# HISA Xuất hàng · Quản lý kho Windows

![Logo HISA](src/Hisa.App/Assets/hisa-logo.jpg)

**HISA Xuất hàng** là ứng dụng Windows x64 theo dõi cont/kiện, lịch nhập–xuất, xuất/bàn giao, vật tư theo hợp đồng và tiến độ máy kéo. Ứng dụng dùng C# / WPF trên .NET 10, đọc workbook Excel bằng ClosedXML và có trợ lý Mây Mây theo quyền người dùng.

[Tải v1.9.53](https://github.com/infiniti-money/Xuat-hang/releases/tag/v1.9.53) · [Ghi chú các bản phát hành](RELEASE_NOTES.md) · [Nghiệm thu Windows 11](WINDOWS11_UAT.md) · [Nghiệm thu máy kéo](MOTOR_SERIAL_UAT.md)

## Mục lục

- [Cài đặt và cập nhật](#cài-đặt-và-cập-nhật)
- [Điều hướng và công việc hàng ngày](#điều-hướng-và-công-việc-hàng-ngày)
- [Dữ liệu và an toàn Excel](#dữ-liệu-và-an-toàn-excel)
- [Kiến trúc và kiểm thử](#kiến-trúc-và-kiểm-thử)
- [Ảnh giao diện](#ảnh-giao-diện)
- [Nhật ký tính năng cũ](#nhật-ký-tính-năng-cũ)

## Cài đặt và cập nhật

1. Tải `HISA-Kho-Vat-Tu-1.9.53-Setup.exe` và tệp `.exe.sha256` cùng release. Đối chiếu với `Get-FileHash -Algorithm SHA256 <tệp>`. ZIP x64 và checksum ZIP có sẵn ở cùng release.
2. Trước khi cài đè, sao lưu từ ứng dụng và lưu một bản sao riêng của các workbook đang kết nối. Cài ứng dụng không tự sửa workbook sản xuất.
3. Chạy bộ cài trên Windows x64 và mở HISA. Tại cấu hình nguồn dữ liệu, chọn đúng thư mục Kho HISA; kiểm file Excel nào được nhận và đóng các workbook đang mở trước khi thử nghiệp vụ ghi.
4. Để nâng cấp, dùng **↑ Cập nhật**. Ứng dụng xác minh tệp tải trước khi hỏi cho phép đóng HISA để cài; nếu chưa tiện thì từ chối và tiếp tục làm việc. Có thể tải bằng GitHub Releases nếu cập nhật trong app không thành công.

## Điều hướng và công việc hàng ngày

| Nhóm màn hình | Việc thực hiện | Điểm kiểm soát |
| --- | --- | --- |
| Nguồn dữ liệu / Tổng hợp | Kiểm liên kết workbook và lọc theo công trình, đơn vị, số HĐ | Kiểm dữ liệu trùng giữa công trình trước khi lập phiếu. |
| Container / kiện Hưng Yên | Xem kế hoạch, kiểm kiện và số lượng trước khi xác nhận hàng về | Kế hoạch chưa phải chứng từ nhập thực tế. |
| Ảnh Zalo / lịch nhập–xuất | Nhận diện danh sách, đối chiếu hợp đồng và chọn các dòng liên quan | Tích chọn không tự ghi nhập/xuất. |
| Phiếu xuất hoặc bàn giao | Soạn phiếu **Chờ xuất**, đối chiếu từng máy/serial, xem trước/in; xác nhận **Đã xuất/Đã bàn giao** khi giao thật | Phiếu chờ không ghi ngày bàn giao vào Excel. |
| Máy kéo gia công tại Hưng Yên / Lịch làm máy kéo | Lọc theo công trình, HĐ, serial và trạng thái; kiểm lại nguồn Excel | Chỉ ghi chính xác máy đã đối chiếu; nếu không khớp thì dừng. |
| Trợ lý Mây Mây / Cấu hình | Hỏi thông tin, đề xuất nháp; cấu hình giọng nói và quyền riêng | Không tự mở micro, xác nhận phiếu, hay ghi Excel. |
| Sao lưu / phục hồi | Xem trước dữ liệu, giữ bản sao và phục hồi khi đã kiểm tra đích | Phiên bản 1.9.53 chặn hai tệp nguồn trùng đích, kiểm checksum sau giải nén ZIP V2. |

**Lập phiếu xuất:** chọn đúng HĐ và công trình → đối chiếu cont/kiện → mở nháp Chờ xuất → kiểm model, số lượng và serial → xem trước → xác nhận theo thời điểm xuất thực tế → đối chiếu chứng từ và workbook.

## Dữ liệu và an toàn Excel

- `MÁY KÉO.xlsx`: xác định dòng theo HĐ và công trình; đọc serial cột I. Nếu nhiều công trình T1/T2, chọn đúng công trình. Chỉ đề nghị ghi serial mới vào ô I trống sau khi đối chiếu và xác nhận.
- Cột K ghi ngày bàn giao thực tế khi phiếu đã xác nhận Đã xuất/Đã bàn giao. Không lấy ngày từ kế hoạch. Nếu sai số lượng, trùng serial hoặc dòng không xác định duy nhất, không đoán dữ liệu.
- Đóng Excel trước khi lưu nguồn, giữ bản sao, kiểm serial/công thức/ngày bàn giao sau thử và giữ nguyên workbook gốc để quay lui.
- Gemini API Key nằm ở Windows Credential Manager, không đưa vào cấu hình, workbook, ZIP hoặc ảnh. Quyền thu micro và quyền chia sẻ tóm tắt kho khác nhau. Chỉ gửi tóm tắt giới hạn khi được cho phép, không dùng file kho thật để tái hiện lỗi công khai.

## Kiến trúc và kiểm thử

```mermaid
flowchart LR
  UI["Giao diện WPF Windows"] --> Flow["Điều phối cont, lịch, phiếu và bàn giao"]
  Flow --> XL["Workbook Excel · kiểm và sao lưu trước ghi"]
  Flow --> Files["Phiếu, nhật ký, mẫu in và hồ sơ sao lưu"]
  UI --> AI["Mây Mây · đề xuất nháp"]
  AI -. "Tóm tắt khi có quyền" .-> Gemini["Gemini API"]
```

Cần Windows x64 và .NET 10 SDK để phát triển. Từ thư mục repo:

```powershell
dotnet run --project src/Hisa.App/Hisa.App.csproj
./BUILD.ps1
```

- `src/Hisa.App/` chứa UI, nghiệp vụ, Excel và in; [installer](installer/Hisa.iss) mô tả bộ cài Inno Setup tiếng Việt.
- [CI Windows](.github/workflows/windows-release.yml) biên dịch với cảnh báo là lỗi, chạy `--self-test`, thử cài mới/cài đè, kiểm ZIP và SHA-256. PR chỉ kiểm/đóng gói; nhánh `main` có bước phát hành riêng bị ràng buộc điều kiện và phiên bản. Không coi build thử là phát hành.
- Xem [báo cáo audit](AUDIT_REPORT.md) và [kiểm máy kéo](MOTOR_SERIAL_UAT.md). Workbook giả lập không thay thế nghiệm thu bản sao Excel thật, máy in A4, micro/loa và DPI Windows.
- Khi lỗi, ghi phiên bản, tên màn hình, trạng thái phiếu và bước tái hiện bằng mã HĐ/serial mẫu. Không kèm dữ liệu khách, token, file Excel hoặc ảnh Zalo thật.

## Ảnh giao diện

Logo phía trên không phải ảnh chụp. Chưa có album giao diện QA xác minh trong cây mã nguồn hiện tại. Nên chụp từ bản chạy Windows có dữ liệu mẫu: Tổng hợp, Container, Phiếu chờ, xem trước phiếu, Lịch làm máy kéo, Sao lưu và Cấu hình Mây Mây đã ẩn trường bí mật. Ghi phiên bản và DPI từng ảnh.

## Nhật ký tính năng cũ

Các mục sau giữ lịch sử của README trước. Mô tả từng phiên bản cũ không thay thế [ghi chú mới nhất](RELEASE_NOTES.md), đặc biệt là điều kiện xử lý serial còn thiếu.

## HISA v1.9.32 — Serial máy kéo nhập tay ghi ngược MÁY KÉO.xlsx

- Khi lập hoặc in phiếu xuất/bàn giao, HISA **tự tra serial từ MÁY KÉO.xlsx theo HĐ, công trình, đơn vị, model và số máy**. Nếu không tìm thấy đủ serial, ứng dụng **thông báo số máy thiếu** và mở bảng cho người vận hành **nhập serial tay**.
- Sau khi người vận hành bấm xác nhận trong bảng serial, HISA **đề nghị ghi các serial vừa nhập vào cột I của file MÁY KÉO.xlsx** với danh sách đối chiếu serial → dòng Excel cụ thể; chỉ khi người vận hành xác nhận thì mới ghi nguồn. Serial cũng được lưu trong phiếu để in.
- Chỉ ghi vào **ô serial đang trống** khi đủ HĐ + công trình + công ty + model, khớp duy nhất số máy với đúng số dòng nguồn (mỗi dòng một máy). Không tự thêm dòng, không đổi trạng thái cột K, không bịa serial, không lấy nhầm công trình T1/T2, không ghi đè serial khác/công thức hoặc file Excel đang mở; tự sao lưu nguồn và kiểm tra trước khi thay file. Nguồn quá mơ hồ sẽ báo không thể ghi an toàn để người dùng sửa cấu trúc/serial trong file gốc.
- Đã bổ sung kiểm thử workbook XLSX thật: ghi serial vào cột I, không chạm công thức/cột K, khác công trình và serial trùng bị chặn, tạo bản backup, chạy lại không ghi trùng.
- Ngoài ra, **Máy kéo gia công tại Hưng Yên** có bộ lọc trạng thái dạng ô thống kê bấm được, tô màu từng dòng, tìm hợp đồng/serial và hành động xác nhận Đã làm xong/Chưa làm ngay trên trang; **Cấu hình Mây Mây** có thử Gemini, thử giọng, chọn micro, độ nhạy, tự đọc loa, quyền chia sẻ dữ liệu và quyền micro riêng biệt, lưu tùy chọn qua cập nhật.

---
## HISA v1.9.32 — Máy kéo trực quan; Trung tâm cấu hình Mây Mây đầy đủ hơn

- Trang **Máy kéo gia công tại Hưng Yên** có năm ô thống kê bấm được: Tổng số máy / Chưa gửi / Đang gia công / Đã làm xong / Đã bàn giao. Nhấp một ô lọc ngay theo tình trạng; nhấp hợp đồng rồi chọn máy đúng serial. Có bộ lọc tìm trực tiếp HĐ, công trình, máy và serial; nút Bỏ lọc HĐ; bảng dòng máy tô màu nhẹ theo trạng thái.
- **Nút hành động chính ngay trên trang**: Đã gửi gia công (lưu nhật ký thực tế); **Đã làm xong · Ghi Excel** hoặc **Chưa làm · Ghi Excel** chỉ cho đúng *một* máy đã chọn theo serial. Mỗi thao tác yêu cầu xác nhận rõ ngày và trạng thái, tuân thủ các kiểm tra khóa file, trùng máy và bảo vệ ngày xuất cột K. Các điều khiển nâng cao, lựa chọn trạng thái tùy ý và xem lịch sử chuyển vào mục mở rộng không chiếm diện tích chính.
- **Trung tâm Cấu hình AI / Mây Mây** nay có kiểm tra kết nối Gemini theo yêu cầu (gửi một câu thử, không kèm dữ liệu kho), hiện rõ model trò chuyện/giọng TTS đang dùng, nút thử giọng nữ miền Nam, danh sách nguồn kho đã liên kết, lối tắt Mây/ảnh Zalo/phiếu nháp/Excel AI.
- Chọn **micro Windows cụ thể, độ nhạy thu, tự động đọc câu trả lời**; lưu tùy chọn không bí mật trong LocalAppData, giữ khi cài đè, mở Chat cũng sử dụng đúng các tùy chọn. Nếu đổi thiết bị lúc rảnh tay đang nghe thì dừng phiên micro để người dùng chủ động khởi động lại.
- **Quyền đọc tóm tắt kho qua Gemini và quyền thu micro là hai quyền độc lập**. Cấp mới cần hộp thoại xác nhận trước khi lưu; thu hồi quyền micro lập tức dừng thu âm/loa. Cấu hình giọng nói không bao giờ tự bật quyền. Gemini API Key tiếp tục lưu riêng trong Windows Credential Manager, ô nhập luôn ẩn và không lưu vào cấu hình/Excel/ZIP.
- Trạng thái Đã làm/Chưa làm không được ghi ngày xuất; chỉ phiếu xuất/bàn giao **Đã xuất** và serial khớp mới được ghi ngày thực tế vào MÁY KÉO.xlsx. Không tự duyệt phiếu.
- CI Windows kiểm thử bộ điều khiển UI, tùy chọn lưu/tải, cài đặt mới và cài đè. Trường hợp Gemini API thực tế và thiết bị micro/loa của người dùng cần kiểm tra riêng sau cài.

---

## HISA v1.9.31 — Tự lấy serial MÁY KÉO.xlsx lên phiếu xuất/bàn giao và bản in

- **Điều chỉnh đúng nghiệp vụ**: serial không chỉ để tra cứu tình trạng máy kéo. Khi người dùng lập **phiếu xuất kho hoặc biên bản bàn giao**, HISA đọc file **MÁY KÉO.xlsx** đã cấu hình, lấy serial từng máy đúng số HĐ, công trình, đơn vị, model, số lượng, **điền trực tiếp vào phiếu** và **in serial từng máy** trên tất cả mẫu phiếu. Luồng tạo phiếu bằng tay, từ ảnh Zalo/lịch đã duyệt, từ màn hình kế hoạch hoặc do Mây Mây đề xuất đều dùng chung cơ chế này.
- **Tự điền trước khi xem/in, lưu, xác nhận xuất**. Mở màn hình Phiếu bàn giao có nút **Lấy serial từ MÁY KÉO.xlsx** và **Kiểm tra / sửa serial**. Khi nguồn khớp chắc chắn, người dùng không phải dán serial bằng tay. In một phiếu đã lưu dùng bản sao có serial từ nguồn, không tự thay đổi phiếu cũ; với phiếu nháp đang mở, serial được giữ trong nháp để lưu sau.
- **Bản in thực sự chứa serial**: mẫu nội bộ, mẫu theo hợp đồng và mẫu chuẩn đã có đường in serial trong dòng máy kéo; bổ sung kiểm thử xuyên suốt lấy serial từ nguồn rồi kết xuất trang in cho tất cả mẫu.
- **Bảo vệ đối chiếu**: không lấy nhầm HĐ trùng số nhưng khác công trình T1/T2 hoặc đơn vị; từ chối tự gán khi trùng serial trong Excel, khác số máy, không đủ model hoặc serial đã xuất trong phiếu trước. Giữ nguyên serial đã nhập đúng; không tự ghi đè dữ liệu người dùng. Nếu chưa xác định được tất cả serial, HISA mở bảng để kiểm tra thay vì in phiếu máy kéo thiếu serial.
- **Ngày xuất thực tế** vẫn chỉ được đồng bộ vào cột K của MÁY KÉO.xlsx theo đúng serial sau khi người dùng xác nhận phiếu **Đã xuất**. Lấy serial hoặc in phiếu khi **Chờ xuất** không đánh dấu xuất kho và không sửa Excel.
- Bộ kiểm thử Windows kiểm tra trường hợp nhiều máy cùng HĐ, serial khác T1/T2, model khác tên nhưng nguồn duy nhất, lưu serial nhập tay, trùng serial, serial đã xuất và sự xuất hiện serial trên các mẫu in. Chưa thể thử trên file Excel/máy in thực tế của người dùng trong CI.

---

## HISA v1.9.30 — Mây đối chiếu nguồn HISA, chọn tất cả trên ảnh Zalo và phiếu nháp

- **Mây có thể đọc toàn bộ các nguồn HISA đã cấu hình qua trình đọc nội bộ**: dữ liệu Tổng hợp, cont/kiện chi tiết, danh sách Máy kéo, Tủ điện, Đầu cửa car, phiếu đã lưu và lịch Zalo đã duyệt. Tình trạng hiện diện của các file Excel Xuất hàng và KT cũng được kiểm tra, nhưng không trực tiếp tải nguyên văn file lên Gemini. Khi người dùng bật riêng ô chia sẻ dữ liệu HISA, chỉ tóm tắt có giới hạn và chi tiết HĐ được hỏi mới gửi tới Gemini, không gửi file gốc, API Key hay đường dẫn tuyệt đối. Các tệp bên ngoài nguồn được cấu hình không tự được quét.
- **Mây đề xuất phiếu ngay cả khi Gemini API không trả lời**: trong Trợ lý Mây có ô nhập số hợp đồng và nút **Mây đề xuất phiếu xuất** để tạo đề xuất nội bộ. Lệnh giọng nói/văn bản “Mây lập phiếu xuất HĐ …” cũng hiện nút **Xem phiếu Mây đề xuất** trước khi gọi Gemini API. Chỉ sau khi người dùng bấm Xem, HISA mới đối chiếu kiện và mở phiếu nháp ở trạng thái **Chờ xuất**. Chưa tự lưu và không đánh dấu xuất thực tế.
- Khi Mây lập phiếu nháp, các vật tư của **toàn bộ kiện Hưng Yên trong phạm vi HĐ/công trình được chọn** đều được đưa vào phiếu. Serial máy kéo chỉ tự gợi ý nếu khớp duy nhất số HĐ, công trình, đơn vị, loại máy và số máy; không tự bịa serial, có cảnh báo và còn phải duyệt.
- **Ảnh Zalo**: bổ sung **Chọn tất cả cont Hưng Yên** ở danh sách hàng dự kiến về và **Chọn tất cả HĐ xuất Hưng Yên** ở danh sách xuất. Hai lựa chọn độc lập, chỉ tích các hợp đồng để đối chiếu. Chưa xác nhận hàng đã về hoặc đã xuất. Có nút bỏ tích riêng.
- **Đối chiếu Máy kéo.xlsx**: ở chi tiết và nút riêng của hai danh sách Zalo hiển thị tình trạng gia công, đã/chưa làm, lịch xuất cũ/mới, serial, ngày xuất ở cột K và ngày bàn giao từ HISA. Cùng số HĐ mà khác T1/T2, công trình hoặc đơn vị bị cảnh báo, không coi là trùng máy đã bàn giao.
- Chỉ khi nhân viên **xác nhận phiếu ở trạng thái Đã xuất/đã bàn giao** thì nghiệp vụ sổ hàng mới ghi các dòng vật tư đã chọn. Riêng máy kéo, HISA đã có cơ chế ghi ngày **cột K MÁY KÉO.xlsx** theo serial xác minh và ngày trên phiếu; cấm ghi ngày từ kế hoạch. Dữ liệu Excel được sao lưu và kiểm tra trùng/sửa bên ngoài. Nếu không khớp serial chính xác thì cảnh báo và không ghi nhầm dòng.
- Kiểm thử tự động bao gồm lựa chọn hàng loạt độc lập, không đổi lịch khi tích; đọc trạng thái K và ngày xuất máy kéo, phân biệt HĐ T1/T2 và chỉ gửi serial cho câu hỏi HĐ cụ thể. Không thể kiểm tra live dữ liệu Excel và API Key trên máy người dùng bằng CI.

---

## HISA v1.9.29 — Mây Mây chạy nền Windows; cập nhật chỉ một lần nhấn

- Khi nhấn **Thu nhỏ HISA**, cửa sổ ẩn vào **khay hệ thống Windows** (notification area), không đóng ứng dụng. Nhấp đúp biểu tượng HISA để mở lại; nhấp chuột phải có **Mở HISA / Mây Mây**, **Dừng micro Mây** và **Thoát hẳn HISA**.
- **Micro không tự bật khi mở HISA, khi thu nhỏ hoặc khi khôi phục cửa sổ**. Nếu người dùng đã chủ động bật Mây rảnh tay và cấp quyền, micro/loa tiếp tục xử lý theo vòng nghe → Gemini nhận dạng → Mây trả lời ngay cả khi cửa sổ đang ẩn. Chỉ khi đang nghe mới hiện thông báo khay một lần và tooltip hiển thị trạng thái micro. Mây vẫn trả lời khi bạn mở các trang HISA khác. Nút **⏹ Dừng Mây** trên thanh công cụ luôn cho phép tắt micro ngay cả khi đang xem tab khác. Khi quay lại Mây, giao diện trò chuyện đang hoạt động được giữ nguyên. Bấm Dừng, thoát hẳn HISA hoặc thu hồi quyền thì tắt micro.
- Để **thoát hẳn**, bấm nút X của cửa sổ hoặc chọn Thoát hẳn HISA trong khay. Đóng hẳn sẽ giải phóng Excel và dừng phiên giọng nói.
- Nút **↑ Cập nhật** ở thanh trên cùng đã là thao tác chính duy nhất: nhấn → kiểm tra GitHub Releases → tự tải trong nền, hiển thị % tải trên nút, xác minh SHA-256 → khi sẵn sàng mới hỏi **Có đóng HISA để cài bản mới không?**. Nhấn Không để làm việc tiếp; nhấn cùng nút sau này để cài bộ đã tải. Nếu đang ở bản mới nhất chỉ cập nhật trạng thái mà không mở thông báo làm phiền.
- Màn hình Thông tin phần mềm loại bỏ luồng riêng **Cài bản đã tải**: thay bằng một nút **CẬP NHẬT HISA · MỘT LẦN NHẤN**; có đường dẫn GitHub Releases dự phòng. Đã tải nền mà không có sự đồng ý sẽ không tự cài.
- Bộ cài được kiểm tra từ GitHub chính thức và đối chiếu SHA-256, Windows UAC không bị vượt qua; HISA tắt micro và giải phóng file Excel trước khi khởi chạy installer. Không tự xác nhận xuất kho hoặc sửa Excel.
- Bộ kiểm thử giao diện xác minh nút cập nhật duy nhất, giao diện tray chỉ khởi tạo khi cửa sổ thực sự mở và không tự bật micro. Việc dùng tray/micro cùng phần cứng thực tế cần kiểm tra trên Windows người dùng.

---

## HISA v1.9.28 — Mây Mây, trợ lý nữ giọng miền Nam; đề xuất phiếu xuất chờ duyệt

- Đặt tên trợ lý **Mây**, gọi thân mật **Mây Mây**. Lời chào, khung trò chuyện và nút **Nói với Mây** đồng nhất.
- Gemini trả lời bằng tiếng Việt có dấu, phong cách nữ dịu dàng, tự nhiên, thân thiện. Gemini TTS dùng giọng **Leda** với mô tả chi tiết yêu cầu phát âm **giọng nữ Nam Bộ / Sài Gòn, ấm áp, tốc độ vừa phải**. Đây là yêu cầu phong cách, giọng vùng miền thực tế còn phụ thuộc mô hình TTS, API Key và thiết bị loa.
- **Mây được phép đề xuất phiếu xuất nháp để người dùng duyệt**. Câu lệnh ví dụ: “Mây ơi, lập phiếu xuất cho hợp đồng 56062026 ngày mai”. Mây nhận mã HĐ và ngày từ câu nói người dùng, kiểm tra lại dữ liệu kiện/vật tư từ HISA lúc nhấn **Xem phiếu Mây đề xuất**; chuyển tới màn hình phiếu ở trạng thái **Chờ xuất**, chưa lưu; người dùng có thể chỉnh sửa, xem cảnh báo, in và **chủ động bấm Lưu**.
- Nếu nói “Mây soạn phiếu xuất cho lịch ngày mai” không có mã HĐ, Mây chỉ lấy mã HĐ **từ lịch xuất đã duyệt** đúng ngày. Không lấy mã từ output AI, dữ liệu ghi chú hoặc lịch chưa duyệt. Giới hạn 10 HĐ một lượt, thiếu dữ liệu thì dừng thay vì tạo phiếu sai.
- **Không tự lưu, không tự chuyển Đã xuất, không ghi Excel, không phê duyệt thay người dùng.** Không tự mở microphone khi chạy HISA; quyền dữ liệu và âm thanh vẫn có thể thu hồi.
- Kiểm thử Windows: giọng TTS Nam Bộ được yêu cầu, phân tích câu lệnh hợp đồng/ngày, chống tạo nháp khi có phủ định, giám sát giới hạn số HĐ, thao tác từ giao diện tạo được phiếu **chưa lưu** và không phát sinh sổ xuất. Chưa thể kiểm chứng chất giọng thực tế hoặc dữ liệu trên máy người dùng bằng CI.

---

## HISA v1.9.27 — Trợ lý HISA một nút, rút gọn thao tác

- Thêm nút **🎙 Nói với HISA** ở thanh công cụ trên cùng: **một lần nhấn** mở trực tiếp Trợ lý Gemini và bật rảnh tay; bấm lại để tắt. Không phải đi qua nhiều menu hoặc tìm nút microphone.
- Lần đầu sử dụng có **một hộp thoại đồng ý rõ ràng** cho quyền bật mic, tự gửi các đoạn âm thanh đến Gemini và chia sẻ có giới hạn tóm tắt dữ liệu kho HISA (chỉ đọc) để trả lời các câu hỏi. Chấp thuận được lưu riêng cho quyền âm thanh và quyền dữ liệu. Những lần sau không cần lặp lại hộp thoại khi bật rảnh tay. Nếu người dùng chủ động đã tắt chia sẻ kho mà vẫn cho phép mic, HISA chỉ gửi câu hỏi, không tự bật lại quyền chia sẻ kho.
- Khi chỉ mở HISA hoặc chỉ xem trang Gemini **micro vẫn tắt**. Trạng thái nút hiển thị rõ **Nói với HISA / Dừng HISA**. Rời trang, bấm dừng hoặc đóng ứng dụng ngắt mic/loa.
- Giao diện Gemini thu gọn: một nút chính và ô nhập câu hỏi; phần thiết bị mic, độ nhạy, kiểm tra mic, quyền dữ liệu, quyền giọng nói, API Key, xóa hội thoại... đặt trong **Tùy chọn nâng cao** đóng mặc định. Quyền riêng tư vẫn thu hồi được riêng.
- Không tự ghi Excel, không sửa lịch nhập/xuất từ lời nói, không mở mic khi khởi chạy. Phần **Cập nhật** giữ luồng một nút kiểm tra, tải nền, chỉ đóng/cài khi người dùng đồng ý.
- Kiểm thử Windows có kiểm tra nút truy cập trực tiếp, phần nâng cao thu gọn và mở trang không tự thu mic; không thể kiểm tra phần cứng hoặc API Key thật trong CI.

---

## HISA v1.9.26 — Gemini hiểu dữ liệu vận hành HISA và lịch cont/lịch xuất

- Gemini Chat có nút đồng ý riêng **Cho phép Gemini đọc dữ liệu HISA liên quan**; lựa chọn được lưu cho các lần mở sau và có thể thu hồi bất kỳ lúc nào. Tắt mặc định cho tới khi chủ động đồng ý. Không gửi Excel gốc, đường dẫn tệp, API Key hoặc serial máy kéo đầy đủ.
- Khi đã bật, HISA cung cấp dữ liệu **chỉ đọc có giới hạn**: số kiện đang tải, nguồn cont đã có trong bộ nhớ, phiếu thực tế, tình trạng chuẩn bị, **nhiều lịch Zalo đã duyệt**, gồm hàng dự kiến về kho và lịch xuất hàng; hỗ trợ hỏi qua bàn phím hoặc micro/rảnh tay. Không tự quét toàn bộ Container hoặc nhập lịch đã duyệt vào sổ xuất.
- **Ngày dự kiến cont về kho** là lịch ngày hàng sẽ về để chuẩn bị tiếp nhận, trừ khi có thay đổi/hoãn; không tự ghi thành đã nhập kho.
- **Dự kiến xuất hàng** chính là lịch xuất hàng để điều hành, trừ khi hoãn/đổi ngày; không tự ghi phiếu đã xuất thực tế.
- **Đã LX** = đã có lịch xuất từ trước, không phải đã có lái xe/đã xuất thực tế. **Ô LX để trống** = việc/lịch mới phát sinh; không tự hiểu là không có lịch xuất. Giữ phân biệt này trong phân tích ảnh Zalo và trong câu trả lời Gemini.
- Khi dữ liệu kho chưa được phép chia sẻ, ứng dụng nói rõ Gemini chỉ thấy câu hỏi, không thể biết tình hình HISA; khi không có lịch đã duyệt, không bịa lịch.
- Tự động kiểm thử đọc lịch JSON đã duyệt/loại lịch chưa duyệt, đúng nghĩa trạng thái, lọc hợp đồng, không suy ngày dự kiến thành nhập/xuất thực tế. Chưa thể kiểm chứng live Gemini hoặc file Excel của máy người dùng chỉ từ CI.

---

## HISA v1.9.25 — Gemini trả lời/đọc tiếng Việt và cập nhật nền

- Gemini Chat gửi **ràng buộc vi-VN rõ ràng** cả trong hướng dẫn và từng câu hỏi; nhận dạng mic ưu tiên tiếng Việt có dấu. Nội dung hợp đồng, mã kỹ thuật giữ nguyên.
- Giọng trả lời qua loa nay dùng **Gemini Vietnamese TTS** (giọng nữ Leda), phát WAV trong RAM. Không dùng giọng mặc định tiếng Anh của Windows khi máy chưa có SAPI vi-VN. Tính năng này cần Internet, Gemini API Key và hạn mức Gemini TTS; nếu không hỗ trợ, hiển thị lỗi mà không tự phát giọng tiếng Anh.
- Không bật micro chỉ vì mở HISA. **Quyền thu và gửi âm thanh** được trình bày đầy đủ trong một ô đồng ý tại Gemini Chat, mặc định tắt, có thể thu hồi; sau khi chấp thuận thì các lần bật micro hoặc rảnh tay không còn hộp thoại lặp lại. Chế độ rảnh tay vẫn tự gửi từng lượt nói đến Google Gemini khi đang bật.
- Bấm **Cập nhật** trên thanh trên cùng hoặc tại Cấu hình & sao lưu sẽ kiểm tra bản chính thức, **tải nền**, giữ ứng dụng hoạt động, xác minh SHA-256, sau đó mới hỏi có đóng HISA và cài đặt hay không. Chọn Không thì giữ bộ cài đã xác minh và có thể làm việc tiếp; chọn Có thì bộ cài được mở sau khi tiến trình HISA giải phóng Excel. Windows UAC có thể vẫn hiện.
- Kiểm thử cấu hình TTS, giải mã audio WAV, chính sách quyền mic và kịch bản cập nhật; CI không thể kiểm thử phần cứng loa/micro hoặc quota API Key của người dùng.

---

## HISA v1.9.24 — Chẩn đoán micro tiếng Việt và sửa lỗi không phát hiện giọng nói

- Chọn micro **Windows mặc định (audio mapper -1)** thay vì cưỡng ép thiết bị số 0. Khi Windows có nhiều mic, người sử dụng có thể chọn đúng thiết bị từ danh sách.
- Thêm nút **Thử micro (không gửi)**: xin phép trước khi mở, đọc mức tín hiệu dBFS khi nói; không gọi Gemini và không lưu WAV ra đĩa. Hủy để dừng.
- Thêm độ nhạy **Cao / Vừa / Thấp** của chế độ rảnh tay. Giảm ngưỡng mặc định để nhận tiếng nói trên microphone có gain thấp. Tính 1,2 giây im lặng theo số mẫu PCM, thay vì số lần callback driver.
- Trong chế độ rảnh tay, hiện mức âm thanh đầu vào và ngưỡng phát hiện để phân biệt 'mic không nhận âm thanh' với lỗi Gemini qua mạng/API.
- Trước khi gửi Gemini, kiểm tra WAV chứa header RIFF đúng và PCM 16kHz, mono, 16-bit; từ chối bản ghi hỏng thay vì gửi âm thanh vô hiệu.
- Không thay đổi chính sách quyền: chỉ thu micro khi bật, có xác nhận rõ ràng cho phiên rảnh tay, không tự sửa Excel; tắt micro khi chuyển trang hoặc tắt chế độ.
- Kiểm thử tự động âm thanh mềm, buffer dài ngắn khác nhau, định dạng WAV thật, thiếu thiết bị, giới hạn tải. **CI không thể chứng minh mic và Gemini trên máy người sử dụng đã hoạt động; người dùng cần thử thực tế.**

---

## HISA v1.9.23 — Trò chuyện giọng nói rảnh tay bằng Gemini

- **Bật rảnh tay** có hộp thoại đồng ý rõ ràng: micro được mở trong phiên, từng lượt giọng nói được **tự động gửi cho Google Gemini** để nhận dạng và tự động gửi lời nói đã nhận dạng làm câu hỏi. Không hỏi lại từng lượt sau khi người sử dụng bật.
- Nhận dạng khoảng lặng bằng bộ phát hiện âm thanh PCM cục bộ; tự dừng khi ngừng nói khoảng 1,2 giây, đoạn ghi tối đa 25 giây; không lưu âm thanh ra ổ đĩa, chỉ giữ tối đa 300–400ms âm thanh đệm khi chưa bắt đầu nói.
- Gemini trả lời → loa Windows tự đọc → micro chỉ nghe tiếp sau khi phát xong và khoảng nghỉ ngắn 750ms, tránh thu lại tiếng loa. Không tự khởi động khi mở HISA.
- Có nút **Tắt rảnh tay** và **Hủy micro**; chuyển trang, xóa hội thoại, đổi quyền chia sẻ hoặc đóng ứng dụng sẽ ngắt phiên, hủy cuộc gọi đang chờ và dừng micro.
- Chế độ micro thủ công v1.9.22 giữ nguyên xác nhận từng lượt. Gemini Chat chỉ tư vấn; không tự ý sửa hoặc ghi Excel.
- Bổ sung kiểm thử hồi quy ngưỡng âm thanh, ngắt sau im lặng, phục hồi sau ngắt và Windows build/self-test/installer smoke test.
- **Giới hạn:** Bộ nhận dạng âm lượng có thể bị kích hoạt bởi tiếng ồn hoặc người khác trong phòng. Bật rảnh tay có nghĩa micro luôn sẵn sàng thu và gửi các lượt nhận dạng qua Internet cho tới khi người dùng tắt; Windows vẫn cần cho phép micro. Cần kiểm thử thực tế loa/micro/Internet trên máy sử dụng.

---

**HISA v1.9.22:** Gemini Chat có xác nhận thu micro trong HISA và xác nhận lần hai trước khi gửi WAV cho Gemini để chuyển tiếng Việt thành chữ qua Internet. Âm thanh không tự gửi hoặc lưu vào đĩa; không cần Windows Speech vi-VN. Nút Quyền micro Windows mở `ms-settings:privacy-microphone`. HISA là ứng dụng desktop nên không thể tự tạo hộp thoại quyền truy cập riêng của Windows.

# HISA v1.9.21 — Nhập kho từ thư mục Container theo kiện Hưng Yên

**Nguồn vật lý:** Chọn đúng thư mục gốc `Kho HISA`. Khi người dùng đọc ảnh Zalo hoặc tự nhập số hợp đồng rồi bấm **Tìm kiện**, HISA mới quét các Excel nằm trong `Kho HISA/Container` và các thư mục ngày (ví dụ `26.10`). Không quét Container lúc mở chương trình, ở nút Làm mới chung hoặc trong đồng bộ nền. Không dùng trang `Cont đi Hưng Yên` trong `Tổng hợp.xlsx` làm nguồn tra cứu hoặc nơi ghi dữ liệu nữa.

**Nhận diện:** Lấy đúng kiện có nhãn `HƯNG YÊN`, `Hưng Yên`, `HUNG YEN` (kể cả xuống dòng); không coi kiện ghi số hoặc nhãn nơi khác là Hưng Yên. Tìm số hợp đồng chính xác và giữ riêng công trình, thang 1/2, T1/T2, các hậu tố ngoặc, ngày cont đi, từng kiện, vật tư/ĐVT/số lượng. Thiếu metadata công trình/đơn vị hoặc số lượng không hợp lệ phải sửa nguồn/đối chiếu; tuyệt đối không tự tạo vật tư từ ảnh.

**Chứng từ nhận:** Ảnh Zalo chỉ là lịch dự kiến. Người vận hành chọn ngày thực tế, tích **từng kiện đã về**, xem xác nhận và cảnh báo trùng vật tư. Khi nhấn ghi, HISA **quét lại file Container**, so khớp ID và dấu vân tay vật tư, sao lưu `Tổng hợp.xlsx` rồi chỉ chèn kiện đã chọn vào trang `chi tiết`. **Cột B** là kiểu ngày Excel (`dd/MM/yyyy`), **cột E** là số Excel nếu hợp đồng dạng số tối đa 15 chữ số; trường hợp mã dài hoặc có hậu tố được giữ dạng văn bản để không mất số 0 đầu/độ chính xác.

**Phân loại file:** Sau khi ghi và đọc lại chứng từ thành công, chỉ chuyển file có **toàn bộ kiện Hưng Yên đã nhập** sang thư mục ngang cấp `Đã nhập kho/<thư mục ngày>/<tên file>`. File còn kiện chưa nhận vẫn ở `Container`. File có tên `hanggui`/`hàng gửi` được loại trừ và chuyển ngang cấp sang `Hàng gửi` trong luồng xử lý có xác nhận. Không ghi đè file đích trùng tên và không xóa file gốc khi phân loại lỗi.

**Giữ nguyên các nghiệp vụ:** Máy kéo gia công Hưng Yên đọc/ghi cột K, xác nhận xuất mới ghi ngày; không đối chiếu KT tổng hợp, không nạp lại lịch AI đã duyệt; Gemini mic/loa và sửa Excel có bước duyệt; sao lưu ZIP, phục hồi/rollback và cập nhật EXE theo quy trình hiện tại.

**Kiểm chứng bắt buộc:** Windows CI gồm build .NET, self-test Excel độc lập, Inno Setup tiếng Việt, cài mới/cài đè, ZIP và SHA-256 phải xanh trước khi gộp. Chưa kiểm thử trên workbook kho thực tế hay Windows người sử dụng. Không đóng issue #13 chỉ vì CI xanh.

---

## HISA v1.9.20 — Ưu tiên tìm kiện trực tiếp trong thư mục CONT ĐI HƯNG YÊN

Khi người vận hành **đọc ảnh Zalo hoặc nhập số hợp đồng**, HISA ưu tiên quét các **file Excel trong thư mục CONT ĐI HƯNG YÊN** đã cấu hình. Chỉ các kiện có nhãn `HƯNG YÊN`/`HUNG YEN` khớp **chính xác số HĐ** mới xuất hiện; dữ liệu từ từng file phải đối chiếu khớp với trang `Cont đi Hưng Yên` của Tổng hợp.xlsx theo HĐ, công trình/T1/T2, ngày cont đi và dấu vân tay vật tư/số lượng. Không coi các dòng master cũ là chứng cứ file nguồn vẫn còn.

**Chế độ tương thích:** Nếu máy chưa cấu hình thư mục CONT ĐI, HISA có thể tra cứu tạm từ **trang Cont đi Hưng Yên trong Tổng hợp.xlsx**. Giao diện nêu rõ chế độ đang dùng, không tuyên bố đã quét thư mục vật lý. Muốn dò đúng file nguồn, vào **Cấu hình nguồn dữ liệu** và chọn thư mục Kho HISA.

**Quy trình ghi:** chọn ngày thực tế nhận hàng → tích đúng từng kiện Hưng Yên đã về → quét lại nguồn và kiểm tra số lượng/ID → xem xác nhận → sao chép vật tư của các kiện đã chọn vào trang **chi tiết** theo ngày về. Lưu bản sao trước khi ghi; không nhập trùng, không lấy hàng khác Hưng Yên và không dùng KT tổng hợp. Ảnh Zalo và ngày dự kiến không tự chứng minh hàng đã nhập.

---

## HISA v1.9.20 · Tìm và sao chép kiện Hưng Yên theo ngày cont về

**Từ ảnh Zalo:** mở **Ảnh Zalo → nhập cont / làm phiếu**, chọn ảnh và phân tích Gemini. Màn hình cùng lúc tìm nguồn theo số HĐ vừa trích xuất, ưu tiên quét các file Excel trong **CONT ĐI HƯNG YÊN**, liệt kê các kiện riêng biệt. Nếu nguồn thay đổi, nhấn **Tìm kiện Hưng Yên trong CONT ĐI** để quét mới.

**Từ số hợp đồng:** mở **Cont & kiện Hưng Yên → Nhập cont thủ công**, nhập các HĐ (mỗi dòng một mã). Chọn **ngày cont thực tế về kho** rồi bấm Tìm. Nếu một hợp đồng có nhiều kiện, T1/T2 hoặc ngày cont đi khác nhau, kiểm tra và tích **từng kiện thực tế đã về**; kiện chưa nhận giữ nguyên ở CONT ĐI.

**Ghi Excel:** bấm **Sao chép kiện đã về → Tổng hợp.xlsx**, đọc lại toàn bộ nguồn và kiểm tra ID, vật tư, số lượng một lần nữa, xem bảng xác nhận hợp đồng/kiện/ngày/vật tư. Chỉ khi xác nhận mới ghi đúng các dòng kiện HƯNG YÊN vào trang **chi tiết** theo ngày về, lưu bản sao workbook trước khi thay thế. Không sao chép KT, hàng ngoài Hưng Yên, hay các hợp đồng không tích. Đã nhập và nguồn thay đổi sẽ bị chặn ghi trùng.

**Lưu ý:** Ảnh Zalo và ngày dự kiến không phải chứng từ hàng thực nhập. Những hàng chưa đủ công trình, đơn vị hoặc ngày cont đi phải đối chiếu nguồn trước khi xác nhận. Cần đóng Excel khi ghi.

---

## HISA v1.9.19 — Cập nhật quy trình nhập kho và trợ lý AI

**Máy kéo:** trạng thái **Chưa làm / Đã làm / Ngày xuất kho** được đọc và ghi hai chiều tại **cột K** của `Danh sách sản xuất/MÁY KÉO.xlsx`. Trước khi ghi cần xác minh duy nhất hợp đồng, công trình, đơn vị và seri; ngày xuất chỉ theo phiếu Đã xuất. Giá trị lịch sử tại cột L/N giữ nguyên, không tự chuyển hoặc xóa.

**Nhập cont:** Không sử dụng `KT tổng hợp.xlsx` để đối chiếu hoặc tự điền vào Tổng hợp.xlsx; đây cũng không còn là tệp bắt buộc khi chọn Kho HISA. Trong **Ảnh Zalo → nhập cont / làm phiếu**, lịch dự kiến và bảng xác nhận kiện đã về thực tế nằm trên cùng màn hình. Chỉ lịch vừa được duyệt trong phiên làm việc được sử dụng; nút nạp lại lịch AI đã duyệt trước đây đã được bỏ. File lịch đã lưu vẫn được giữ để sao lưu/lịch sử, không xóa tự động.

**Gemini mic/loa Windows:** Tại **Trợ lý Gemini AI**, dùng **Mic nhập câu hỏi** và **Đọc câu trả lời**. Lời nói nhận dạng bằng bộ tiếng Việt cài trong Windows; nếu máy chưa hỗ trợ vi-VN, phần mềm báo rõ và không tự gửi âm thanh lên Gemini. Bản ghi nhận dạng chỉ được gửi sau khi bạn bấm Gửi. Loa đọc bằng giọng đã cài trên máy. Có thể bật tùy chọn tự đọc câu trả lời.

**Gemini đọc/sửa Excel có phê duyệt:** Mở **Trợ lý Gemini AI → AI đọc / đề xuất sửa Excel**, chọn file Kho HISA đã liên kết, xem trước tối đa 45 dòng × 16 cột, rồi mới bấm gửi bản xem trước tới Gemini. AI đề xuất tối đa 8 ô; người vận hành kiểm tra từng thay đổi và xác nhận trước khi sao lưu & ghi. Không cho AI sửa `Tổng hợp.xlsx`, sổ xuất, ô công thức, hợp đồng/seri hay cột K máy kéo; những thao tác đó thuộc quy trình xác minh nghiệp vụ riêng. Khi bật chia sẻ tóm tắt kho trong trò chuyện, Gemini có thể giúp tổng hợp hợp đồng, kiện, kế hoạch và công việc trong ngày.

Các ghi chú phiên bản cũ bên dưới phản ánh cách vận hành tại thời điểm trước v1.9.19, đặc biệt cột N/L và đối chiếu KT. **Quy tắc v1.9.19 ở trên được ưu tiên.**

---

## HISA v1.9.18 · Đồng bộ hai chiều trạng thái máy kéo tại cột L

**MÁY KÉO.xlsx — cột L (12)** là cột trạng thái làm máy và ngày xuất kho được HISA đọc/ghi hai chiều. **Cột N của các bản cũ chỉ được giữ lại**, không ghi tiếp và không xóa dữ liệu trước đây.

| Giá trị ở cột L | Khi nhập tại HISA | Khi sửa trực tiếp trong Excel |
| --- | --- | --- |
| `Chưa làm` | Lưu tình trạng gia công vào đúng dòng máy/seri | HISA đọc lại khi chọn **Làm mới từ file Máy kéo** |
| `Đã làm` | Lưu tình trạng gia công vào đúng dòng máy/seri | HISA đọc lại và hiển thị Đã làm |
| Ngày xuất kho | Chỉ **phiếu Đã xuất** có ngày và seri đã xác minh mới tự ghi | HISA hiển thị ngày trong cột **Cột L (Excel)** để đối chiếu, **không tự lập phiếu hoặc cập nhật sổ kho** |

**An toàn:** Cột L phải để trống, có tiêu đề ngày xuất kho/bàn giao hoặc tiêu đề trạng thái phù hợp; cột L chưa có tiêu đề chỉ được dùng nếu toàn bộ dữ liệu là `Chưa làm`/`Đã làm`/ngày hợp lệ. HISA không ghi đè cột L có ghi chú hay giá trị lạ, không đổi ngày xuất kho nhập tay, từ chối seri trùng và file Excel đang mở. Mỗi lần ghi đều sao lưu workbook. Lịch sử quyền ghi cột N của phiên bản cũ được giữ nguyên để kiểm tra, nhưng không được dùng làm quyền sửa cột L. Nếu file Excel đã có dữ liệu ở N, hãy kiểm tra và đối chiếu thủ công trước khi chuyển nghiệp vụ sang L; **không tự động chuyển hoặc xóa dữ liệu N**.

---

## Phục hồi ZIP và xử lý lỗi cập nhật (v1.9.15)

## Tên màn hình máy kéo từ HISA v1.9.17

**Tên chính thức trên giao diện:** **Máy kéo gia công tại Hưng Yên**. Mở bằng menu bên trái cùng tên, hoặc tại **Quản lý & lịch sử → Máy kéo gia công tại Hưng Yên**.

Chọn hợp đồng và máy/seri, ghi nhận giai đoạn **Đã gửi gia công tại Hưng Yên → Đã làm xong → Đã bàn giao**. Tình trạng **Chưa làm / Đã làm** được cập nhật vào cột N khi người vận hành xác nhận; ngày bàn giao theo phiếu **Đã xuất** vẫn do quy trình xuất kho kiểm soát. Phần **Cont & kiện Hưng Yên** là nghiệp vụ kho khác, không tự thay đổi theo trạng thái gia công.

Đây là thay đổi **tên hiển thị**, không di chuyển/xóa `motor_hung_yen_tracking.json`, không đổi mã trạng thái và không ảnh hưởng dữ liệu của các phiên bản trước. Ghi chú cũ sử dụng tên “Hồng Yên” là cách gọi đã được đính chính từ v1.9.17.

---


1. Sao lưu dữ liệu hiện tại và đóng mọi file Excel đang mở. Vào **Cấu hình & sao lưu → Phục hồi từ ZIP**; kiểm tra tên file, phiên bản ZIP và số lượng mục.
2. Chọn **Dữ liệu ứng dụng** (phiếu, trạng thái, cấu hình, lịch AI) hoặc **Excel**. Excel **không được chọn sẵn**, tránh ghi đè workbook kho ngoài ý muốn. Bấm xác nhận và chờ thông báo. HISA tạo thư mục Restore-Safety-* trong Backups chứa từng tệp gốc và restore-map.json; giữ thư mục này để có thể phục hồi thủ công.
3. HISA đóng sau khi khôi phục; mở lại và kiểm tra **Cấu hình nguồn**, đặc biệt nếu ZIP lấy từ máy Windows khác. ZIP v1 cũ không có manifest và không chứa lịch AI; phải đối chiếu thủ công phần lịch thiếu. Gemini API Key được Windows Credential Manager quản lý riêng và không nằm trong bản ZIP.
4. Nếu Excel đang khóa hoặc ZIP không đạt kiểm tra, HISA ngăn ghi. Nếu gặp lỗi giữa chừng, phần mềm cố gắng hoàn tác tự động; nếu báo lỗi hoàn tác, **không tiếp tục sửa dữ liệu**, sao chép nguyên thư mục Restore-Safety-* rồi đối chiếu từng cặp tệp trong restore-map.json trước khi phục hồi thủ công.
5. Nếu cập nhật bị ngắt mạng, mở **Thông tin phần mềm → Kiểm tra cập nhật** để thử tải tiếp; tiến độ hiển thị ngay trên màn hình. Nếu cài đặt Windows thất bại, kiểm tra log trong thư mục TEMP / HISA-Verified-Updates, đóng HISA/Excel, chạy bộ cài từ [GitHub Releases](https://github.com/infiniti-money/Xuat-hang/releases/latest) với UAC. **Không xóa dữ liệu tại Documents** hoặc Gemini Credential Manager khi cài đè.
6. Đối với ZIP/Setup tải thủ công, kiểm tra SHA-256 từ tệp .sha256 tương ứng trước khi sử dụng. Cập nhật tự động xác minh checksum trước khi cho cài.

---

## HISA v1.9.14 — Máy kéo: chỉ một lựa chọn, một cột N

Trong **Theo dõi máy kéo Hồng Yên**, chọn hợp đồng và đúng seri, sau đó chọn **Chưa làm** hoặc **Đã làm** và bấm **Lưu trạng thái vào Excel cột N**.

| Thao tác | Ô cột N trong `Danh sách sản xuất/MÁY KÉO.xlsx` |
|---|---|
| Chọn **Chưa làm** | Ghi chữ `Chưa làm`, không có ngày |
| Chọn **Đã làm** | Ghi chữ `Đã làm`, không có ngày |
| Xác nhận phiếu **Đã xuất** | Đổi thành **ngày bàn giao thực tế** theo đúng seri |
| Hủy phiếu đã xuất | Khôi phục chữ trước bàn giao hoặc giữ lại giá trị nhập tay |

Chỉ ghi khi xác nhận duy nhất HĐ + công trình + đơn vị + seri. **Cột N cố định**, không tự thêm cột khác, không ghi đè cột N có tiêu đề không đúng mẫu. HISA tự sao lưu workbook trước khi ghi; nếu Excel đang mở, hãy đóng file và thử đồng bộ lại. Các cột bàn giao cũ (nếu có từ v1.9.13) được giữ nguyên để đối chiếu, không tự xóa dữ liệu cũ. Việc **Đã bàn giao** chỉ xuất hiện khi phiếu xuất trong HISA được xác nhận; không sử dụng nút bàn giao thủ công trong danh sách máy kéo.

**Đây là thay đổi trong v1.9.14; bản đang cài v1.9.13 không có thao tác này.**

---

## HISA v1.9.13 — Tự ghi Ngày bàn giao vào MÁY KÉO.xlsx khi xác nhận xuất

Khi chốt phiếu **Đã xuất** trên màn hình **Phiếu bàn giao** (hoặc lưu phiếu với trạng thái Đã xuất), HISA tự thêm/tìm cột `Ngày bàn giao` trong sheet đầu của `Kho HISA/Danh sách sản xuất/MÁY KÉO.xlsx`, sau đó điền **ngày xuất thực tế trong phiếu** đúng các dòng máy kéo đã bàn giao. Không yêu cầu chọn lại file Excel: dùng đường dẫn tự nhận từ một thư mục `Kho HISA`.

**Quy tắc an toàn:**
- Chỉ ghi khi phiếu được xác nhận **Đã xuất**, có seri máy kéo cụ thể. Khớp duy nhất **số HĐ + công trình + đơn vị + seri**; model được lấy từ phiếu và file nguồn nhưng không dùng làm khóa vì cách viết có thể khác. Phiếu chờ, hợp đồng chỉ có dự kiến, hoặc máy không có seri **không được tự đánh dấu bàn giao**. Trùng seri/công trình, dữ liệu không khớp hoặc ngày đã nhập thủ công khác sẽ có cảnh báo và không ghi đè.
- Nếu `MÁY KÉO.xlsx` đã có cột `Ngày bàn giao`, dùng đúng cột đó. Nếu chưa có, **thêm một cột mới sau dữ liệu đang sử dụng**, không dịch cột hoặc xóa công thức/bảng mẫu.
- Trước khi sửa workbook, tạo bản sao `MAY-KEO-truoc-ngay-ban-giao-*.xlsx` trong thư mục sao lưu Excel của HISA; lưu workbook qua file tạm và thay thế sau khi ghi thành công. Nếu Excel đang mở khóa ghi, vẫn giữ trạng thái phiếu Đã xuất và thử lại đồng bộ sau.
- Khi sửa ngày xuất của phiếu, chỉ cập nhật ô do HISA đã ghi. Khi hủy/thu hồi phiếu, tự xóa ngày bàn giao do HISA ghi **nếu ô chưa bị con người chỉnh sửa**. Ngày nhập thủ công và các ô khác được giữ nguyên. File `motor_handover_excel_sync.json` ghi nhận các ô HISA quản lý để hoàn tác; có bản `.bak` và được đưa vào ZIP sao lưu ứng dụng.
- **Phân biệt:** Trạng thái **Đã bàn giao** trong màn hình gia công **Hồng Yên** là bàn giao giữa đơn vị sản xuất và kho, không đồng nghĩa **Đã xuất cho công trình**. Chỉ xác nhận Đã xuất trong phiếu kho mới tự điền ngày bàn giao xuất hàng vào `MÁY KÉO.xlsx`.

Kiểm thử Windows sử dụng bản sao Excel thử, bao gồm phiếu chờ/đã xuất/đã hủy, seri trùng và thiếu, ngày thủ công, Excel bị khóa và thử lại, giữ nguyên các cột/ghi chú cũ. Cần mở thực tế bản sao `MÁY KÉO.xlsx` có công thức, macro, hình ảnh hoặc bảng mẫu để kiểm tra khả năng bảo toàn định dạng trước khi dùng rộng rãi.

---

## HISA v1.9.12 — Chỉ chọn duy nhất một thư mục Kho HISA

Trong **Cấu hình nguồn dữ liệu**, chỉ còn một nút **Chọn Kho HISA**. Chọn đúng **thư mục gốc** (`Kho HISA`), không chọn bất kỳ file Excel hoặc thư mục con nào:

```text
Kho HISA/
├── Kho chính/
│   ├── Tổng hợp.xlsx
│   ├── KT tổng hợp.xlsx
│   └── Thành phẩm xuất kho.xlsx
├── CONT ĐI/
└── Danh sách sản xuất/
    ├── MÁY KÉO.xlsx
    ├── TỦ ĐIỆN.xlsx
    └── Đầu cửa car T10.2026.xlsx
```

HISA tự tìm và **hiển thị kết quả nhận diện 6 file Excel** trong cấu hình, sau đó **Lưu cấu hình & tải lại** một lần. Bỏ hoàn toàn các ô/nút `Chọn Excel` riêng cho máy kéo/tủ điện/đầu cửa car. Chỉ `CONT ĐI` được quét làm nguồn kiện; `Danh sách sản xuất` chỉ đọc.

**An toàn khi thiếu file:** Nếu chọn nhầm thư mục con, thiếu `KT tổng hợp`, `Thành phẩm xuất kho`, `TỦ ĐIỆN`, `MÁY KÉO`, hoặc `Đầu cửa car`, HISA báo lỗi và **không ghi đè cấu hình đã lưu**. Nếu thay thư mục gốc mới, cả sáu đường dẫn được lấy từ thư mục mới — không tái sử dụng nhầm file thiết bị của kho cũ. Nhiều bảng đầu cửa theo tháng thì dùng file tháng đã được chọn từ cấu hình trước nếu còn trong cùng thư mục; không đoán nếu không thể xác định. HISA không di chuyển hay sửa bất kỳ tệp Excel gốc nào.

Các màn hình hợp đồng, Gemini/Zalo và **Theo dõi máy kéo Hồng Yên** tiếp tục đọc từ các đường dẫn vừa tự nhận diện. Giữ lại toàn bộ lịch sử người dùng và file JSON trạng thái/phiếu.

---

## HISA v1.9.11 — Hiển thị hợp đồng máy kéo gửi Hồng Yên gia công

Trong **Theo dõi máy kéo → HĐ máy kéo · gia công Hồng Yên**, giao diện có hai bảng liên kết:

1. **Hợp đồng máy kéo gửi Hồng Yên gia công:** gộp theo **số hợp đồng + công trình + công ty**, hiển thị số máy, số lượng (nếu có dữ liệu), máy đang làm, làm xong, bàn giao và chưa ghi nhận gửi. Bảng mặc định **chỉ** hiện hợp đồng có ít nhất một máy đã xác nhận gửi Hồng Yên. Bỏ chọn bộ lọc để xem mọi hợp đồng từ file Máy kéo chưa gửi.
2. **Chi tiết máy kéo:** chọn một hợp đồng ở bảng trên sẽ lọc chính xác từng máy/seri; tiếp tục chọn máy để nhập ngày, ghi chú/chứng từ và bấm một trong ba nút **Đã gửi Hồng Yên → Đã làm xong → Đã bàn giao**. Có nút xem lịch sử từng máy và bộ lọc tìm hợp đồng/seri.

**Tên nghiệp vụ:** Hồng Yên là đối tác gia công máy kéo, **khác** với cont **Hưng Yên** trong phần nhập–xuất kho. Không thay khóa JSON cũ (`motor_hung_yen_tracking.json`) để giữ lịch sử, chỉ chỉnh nhãn người dùng. Dữ liệu gia công xác nhận bằng người thao tác, **không tự suy ra** từ file `Danh sách sản xuất/MÁY KÉO.xlsx` hay ghi chú DXH. Không cập nhật `Tổng hợp.xlsx` hoặc trạng thái phiếu chỉ từ danh sách gia công.

Các hợp đồng T1/T2 cùng số vẫn tách biệt. Máy đã làm xong hoặc đã bàn giao vẫn hiện trong nhóm đã gửi; chỉ hiển thị trạng thái từng máy sau khi có xác nhận. Giữ nguyên cấu hình chuẩn `Kho HISA/Kho chính`, `CONT ĐI`, `Danh sách sản xuất`.

---

## HISA v1.9.10 — Rà soát an toàn dữ liệu và hồi quy

- **Sao lưu ZIP v2:** thêm `ai_schedules/lich-kho-*.json` (các lịch Zalo/Gemini đã duyệt) bên cạnh ba file Excel chuẩn, phiếu, trạng thái máy kéo, mẫu in và cấu hình JSON đã có. Ghi `backup-manifest.json` với tên, dung lượng và SHA-256 từng file; kiểm tra toàn ZIP sau khi đóng gói, trước khi ghi đè bản sao lưu đang có.
- **Máy kéo Hưng Yên:** khi chèn hoặc đổi vị trí các dòng trong `MÁY KÉO.xlsx`, không làm mất dấu vết `Đã gửi / Đã làm / Đã bàn giao` nếu xác minh được **duy nhất** cùng số hợp đồng, công trình, đơn vị, tên máy, lô và seri. Nếu nhiều dòng trùng seri/định danh, KHÔNG gộp lịch sử hoặc tự đánh dấu bàn giao.
- **Cấu hình nguồn:** có thể quay lại màn hình sửa đường dẫn ngay cả khi `Kho chính/Tổng hợp.xlsx` tạm mất hoặc chưa được kết nối; không làm crash giao diện.
- **Hạn chế còn lại:** Chưa có nút `Phục hồi ZIP` an toàn, thử lại tải cập nhật theo byte range, hay xác nhận hoàn tất cài đặt trên máy thực tế. Xem issue #11 và #13. ZIP v2 chỉ được **tạo và kiểm chứng**; không có hành động tự khôi phục hoặc tự ghi Excel.
- Chỉ kiểm thử tự động bằng dữ liệu thử trong môi trường Windows GitHub Actions; cần kiểm thử trực tiếp với bản sao dữ liệu và giao diện Windows thực tế trước khi triển khai rộng.

---

## HISA v1.9.9 · Chọn một thư mục Kho HISA, tự nhận 6 file Excel theo đúng nhóm

```text
Kho HISA/
├── Kho chính/
│   ├── Tổng hợp.xlsx
│   ├── KT tổng hợp.xlsx
│   └── Thành phẩm xuất kho.xlsx
├── CONT ĐI/
└── Danh sách sản xuất/
    ├── MÁY KÉO.xlsx
    ├── TỦ ĐIỆN.xlsx
    └── Đầu cửa car T10.2026.xlsx
```

**Cài đặt một lần:** tại **Cấu hình nguồn dữ liệu → Chọn Kho HISA**, chọn `Kho HISA` (hoặc một trong các thư mục con `Kho chính`, `CONT ĐI`, `Danh sách sản xuất`) rồi kiểm tra 6 đường dẫn tự nhận; bấm **Lưu cấu hình & tải lại**.

- Tự liên kết `Tổng hợp.xlsx`, `KT tổng hợp.xlsx` và `Thành phẩm xuất kho.xlsx` từ **Kho chính**, không chọn riêng từng file.
- **Chỉ** `CONT ĐI` được quét là nguồn kiện đang chờ; không quét bừa `Kho HISA` làm nguồn cont, không đưa ba file sản xuất vào `Tổng hợp.xlsx`.
- Tự phát hiện ba file sản xuất ở **Danh sách sản xuất** để tra cứu theo hợp đồng Gemini/Zalo và theo dõi máy kéo Hưng Yên; chỉ đọc, không tự ghi/di chuyển. Nếu có nhiều file **Đầu cửa car** khác tháng, giữ đường dẫn đã chọn trước; yêu cầu chọn tay khi chưa biết tháng.
- `Đã nhập kho` và `Hàng gửi` vẫn được tổ chức ngang cấp với `CONT ĐI` nếu ứng dụng phân loại phát sinh nguồn, tránh lồng bên trong `CONT ĐI`. 
- Không đổi dữ liệu kho, phiếu bàn giao, lịch sử máy kéo, Gemini API Key hay nội dung Excel. Bản cài Windows kiểm thử hồi quy độc lập và cài đè.

---

## HISA v1.9.8 · Giữ các file Tủ điện, Máy kéo, Đầu cửa car ngoài thư mục Tổng hợp

**Không để ba file sản xuất chung thư mục với `Tổng hợp.xlsx` hoặc trong `CONT ĐI`.** Mỗi file dùng đường dẫn đầy đủ riêng, không bắt buộc chung thư mục với nhau. Ví dụ:

```text
D:\KhoHISA\
├── Kho chính\Tổng hợp.xlsx
├── CONT ĐI\
└── Danh sách sản xuất\
    ├── TỦ ĐIỆN.xlsx
    ├── MÁY KÉO.xlsx
    └── Đầu cửa car T10.2026.xlsx
```

Ba danh sách sản xuất có thể nằm trong **bất kỳ thư mục độc lập nào** trên máy hoặc ổ mạng. Tại **Cấu hình nguồn dữ liệu → Danh sách thiết bị theo hợp đồng**, bấm **Chọn Excel** cho từng file, sau đó **Lưu cấu hình & tải lại**. Việc thay thư mục nguồn `CONT ĐI` hoặc đổi vị trí `Tổng hợp.xlsx` **không tự thay đường dẫn** của ba danh sách. HISA chỉ đọc file nguồn, không tự di chuyển/sao chép hay chỉnh sửa nội dung.

- Khi lưu, nếu file thiết bị nằm cùng thư mục `Tổng hợp.xlsx`, trong `CONT ĐI`, hoặc dùng chung một file cho hai danh sách, HISA hiển thị lỗi rõ và yêu cầu chọn lại file ở thư mục độc lập.
- Để tương thích cấu hình cũ, HISA vẫn có thể mở và hiển thị các file đã liên kết trước đó nhưng cảnh báo ở trang cấu hình; danh sách sản xuất bị đặt nhầm vào thư mục `CONT ĐI` không được đưa vào dữ liệu cont/nhập kho.
- Cả ba nguồn vẫn dùng để tra cứu vật tư theo hợp đồng từ ảnh Gemini và màn hình theo dõi máy kéo gia công Hưng Yên. Danh sách sản xuất không tự xác nhận trạng thái thực nhận hoặc bàn giao.

---

## HISA v1.9.7 · Theo dõi máy kéo gửi Hưng Yên gia công và bàn giao

**Quy trình thao tác mới:** Mở **Máy kéo · gửi / làm / bàn giao** từ menu trái. HISA đọc các dòng của file **MÁY KÉO.xlsx** đã liên kết tại Cấu hình nguồn dữ liệu (file chỉ đọc). Mỗi dòng / máy / số seri được đối chiếu riêng với số HĐ, công trình, đơn vị và loại máy.

- Bước 1: Chọn máy kéo → nhập ngày thực tế và ghi chú → **Xác nhận đã gửi Hưng Yên**.
- Bước 2: Sau khi xác minh gia công xong → **Xác nhận đã làm xong**.
- Bước 3: Khi bàn giao có chứng từ → **Xác nhận đã bàn giao**.
- Có lọc nhanh theo số HĐ, công trình, seri; lọc theo trạng thái Chưa gửi / Đã gửi Hưng Yên / Đã làm / Đã bàn giao và xem **Lịch sử dòng chọn**.
- Nếu máy kéo xuất hiện trong Excel không có nghĩa là đã gửi hoặc đã hoàn thành; ghi chú kiểu `DXH` không tự chuyển thành bằng chứng đã giao. Chỉ người thao tác bấm xác nhận mới đổi trạng thái.
- Ngày chuyển giai đoạn không được trước giai đoạn trước hoặc sau ngày hiện tại; không nhảy giai đoạn hay tự quay lại trạng thái đã bàn giao.
- Lưu lịch sử trong `motor_hung_yen_tracking.json` ở thư mục dữ liệu HISA, sao lưu trong ZIP cùng các trạng thái và phiếu, tạo `.bak` mỗi khi thay đổi. Nếu dòng Excel bị xóa, lịch sử vẫn còn để đối chiếu nhưng không cho đổi trạng thái tới khi xác minh nguồn. Không sửa file `MÁY KÉO.xlsx`, `Tổng hợp.xlsx`, trạng thái phiếu hay tồn kho.

**Cài đặt:** Cài đè HISA phiên bản mới, giữ nguyên nguồn máy kéo đã chọn ở v1.9.6. Nếu danh sách trống, vào **Cấu hình nguồn dữ liệu → Danh sách thiết bị theo hợp đồng → Máy kéo** chọn file Excel trên máy rồi lưu cấu hình. Các giai đoạn ban đầu mặc định **Chưa ghi nhận gửi** cho đến khi người vận hành xác nhận.

---

## HISA v1.9.6 · Liên kết danh sách Tủ điện, Máy kéo và Đầu cửa car

Ba file Excel sản xuất tùy chọn **khác** với `Tổng hợp.xlsx` và dữ liệu kho:
- **TỦ ĐIỆN.xlsx:** đọc trang `Lịch tủ điện tổng hợp`, số HĐ, công trình, công ty, seri tủ, điện áp phanh, thông số máy kéo và lịch. Không tự suy ra số lượng nếu cột không có dữ liệu.
- **MÁY KÉO.xlsx:** đọc trang `DS máy kéo`, tên vật tư, số lượng, số lô/seri và thông tin cont. Bỏ qua trang in tem, danh mục máy kéo mẫu và các bảng cho mượn để không nhập trùng.
- **Đầu cửa car T10.2026.xlsx:** đọc các trang có cột `Số HĐ`, `Tên Vật tư` theo từng ngày, ngày xuất xưởng, mã VT, số lượng và đơn vị. Bỏ qua dòng `Tổng` và trang không đúng cấu trúc.

**Thiết lập:** mở **Cấu hình nguồn dữ liệu → Danh sách thiết bị theo hợp đồng**, chọn lần lượt ba tệp rồi bấm **Lưu cấu hình & tải lại**. Sau khi Gemini phân tích ảnh Zalo, chọn từng hợp đồng để thấy danh sách thiết bị bên dưới phần vật tư kho, hoặc bấm **Xem 3 danh sách thiết bị** để xem tất cả hợp đồng nhận diện theo từng nguồn.

**An toàn dữ liệu:** chỉ đọc danh sách sản xuất; không tự nhập kho, không ghi `Đã xuất` hay sinh phiếu khi chưa duyệt. Nếu số HĐ trùng nhưng công trình hoặc đơn vị khác nhau, phần mềm hiển thị cảnh báo đối chiếu; không dùng những dòng đó như vật tư đã nhận. Không đưa các file khách hàng lên GitHub.

---

## HISA v1.9.5 · Tích một lần, xem toàn bộ vật tư từ ảnh Zalo

- Hai bảng **Cont dự kiến về** và **Hợp đồng làm phiếu** dùng ô tích thực sự tương tác bằng **một lần nhấp**, không cần nhấp để vào chế độ sửa ô. Màn đối chiếu **từng kiện thực nhận** cũng dùng ô tích một lần.
- Chọn dòng hợp đồng bất kỳ để xem **danh sách vật tư, số lượng, đơn vị, ngày cont đi/ngày thực nhận** từ nguồn Excel ngay bên dưới bảng; có nút **Xem toàn bộ vật tư** của tất cả các HĐ trong lịch Zalo.
- HISA đối chiếu chính xác **số hợp đồng + công trình + công ty** và vẫn giữ riêng từng kiện. Cùng số HĐ có nhiều T1/T2 nhưng thông tin AI chưa rõ sẽ **cảnh báo, không tự lấy gộp hàng**. HĐ thiếu trong Excel hiển thị cảnh báo, không sinh vật tư giả.
- Các lựa chọn nhận cont/chọn phiếu không tự ghi dữ liệu kho. Phải duyệt lịch, kiểm tra từng kiện và xác nhận thực tế trước khi cập nhật `Tổng hợp.xlsx`. Cài đè giữ dữ liệu và Gemini API Key.

---

## HISA v1.9.4 · Phân loại file CONT ĐI an toàn

Cấu trúc thư mục mới, ví dụ khi chọn nguồn `D:\Kho\CONT ĐI`:

```text
D:\Kho\
├── CONT ĐI\          (file kiện chờ về; chưa nhập thực tế)
├── Đã nhập kho\     (file có tất cả kiện đã thực sự ghi vào Tổng hợp.xlsx)
└── Hàng gửi\        (file hàng gửi, không phải nhập kho)
```

- File **Hàng gửi** được đưa sang thư mục cùng cấp với CONT ĐI, vẫn giữ cấu trúc thư mục ngày.
- File **Đã nhập kho** chỉ được chuyển sau khi có dấu vết nguồn từng kiện trong phần chi tiết của `Tổng hợp.xlsx`. Nếu một file có nhiều kiện mà chỉ một số đã nhận, vẫn để nguyên trong CONT ĐI.
- Sau khi nâng cấp, các file do bản cũ đặt nhầm vào `CONT ĐI\Đã nhập kho` được kiểm tra: file có toàn bộ kiện được xác nhận mới chuyển sang thư mục Đã nhập kho cùng cấp, file chưa được xác nhận quay về CONT ĐI. File cũ `CONT ĐI\Hàng gửi` chuyển ra thư mục Hàng gửi cùng cấp. Không ghi đè file trùng tên; hiển thị cảnh báo.
- Khi đồng bộ, HISA vẫn đọc file ở thư mục Đã nhập kho cùng cấp để bảo toàn lịch sử, ID kiện và không làm trống nguồn cont.

---

## HISA v1.9.3 · Hai thao tác từ ảnh Zalo

Chọn ảnh Zalo → **Phân tích với Gemini** → kiểm tra ngày, công trình và hợp đồng → **Lưu kế hoạch đã duyệt**. Sau đó có hai danh sách độc lập:

1. **Cont dự kiến về:** chỉ khi cont *thực tế đã về* mới tích **Cont đã về?** và chọn **Đối chiếu cont đã về → Ghi Excel**. Ở bước tiếp theo, kiểm tra ngày thực nhận và tích **từng kiện** đúng nguồn. Không có kiện nào tự tích nhận. Chỉ ghi vào `Tổng hợp.xlsx` sau xác nhận và sao lưu.
2. **Hợp đồng dự kiến bàn giao:** tích **Làm phiếu** và chọn **Lập phiếu từ hợp đồng đã tích**, kiểm tra vật tư, tạo **phiếu chờ xuất**. Không tự xác nhận Đã xuất.

Các tính năng thêm hợp đồng thủ công và cảnh báo chi tiết được thu gọn bên dưới hai danh sách. Lịch dự kiến không phải bằng chứng hàng thực nhận. Bản cài đè vẫn giữ dữ liệu và Gemini API Key.

---

### Khôi phục chọn nguồn dữ liệu · HISA v1.9.2

- Chọn ngay **Cấu hình nguồn dữ liệu** từ thanh menu bên trái. Mục **Nguồn dữ liệu Excel → Chọn thư mục nguồn** hiện ở đầu trang, trước Gemini AI.
- Nếu chưa có thư mục nguồn được lưu nhưng `Tổng hợp.xlsx` hiện tại tồn tại, giao diện đề xuất thư mục của tệp đó mà không tự thay đổi cấu hình.
- Nhấn **Lưu cấu hình & tải lại** sau khi chọn thư mục; đường dẫn nguồn và các cài đặt đồng bộ chỉ thay đổi khi lưu. Không xóa dữ liệu Excel hoặc API Key.


### Cài đặt và cập nhật phiên bản 1.9.1

- Mở HISA → nút **↑ Cập nhật** trên thanh công cụ → **Kiểm tra cập nhật** → **Cài bản đã tải**. Bản tải xuống phải khớp SHA-256; chỉ cài khi người dùng xác nhận.
- Đối với HISA 1.8.1 hoặc bản cũ không hiện nút cập nhật: mở [GitHub Releases](https://github.com/infiniti-money/Xuat-hang/releases/latest), tải tệp `HISA-Kho-Vat-Tu-<phiên-bản>-Setup.exe`, đóng HISA và chạy bộ cài đè lên phiên bản hiện có.
- Nếu Windows hiện yêu cầu UAC, chọn Đồng ý để cài trong Program Files. Nếu từ chối, chương trình hiện tại không bị xóa. Không cần gỡ cài đặt trước và **không xóa thư mục Tài liệu\\HISA Kho Vat Tu**.
- Trong trường hợp bộ cài lỗi, giữ lại phiên bản đang sử dụng và tải lại từ GitHub Releases; không sao chép đè file EXE riêng lẻ trong Program Files.

# Quản lý kho — C# / .NET 10 · phiên bản 1.9.0

**Người tạo:** Trịnh Phương Tân  
**SĐT:** 0867899987  
**Email:** infinitimoney@icloud.com

## Bộ cài đặt Windows tiếng Việt và cập nhật tự động · phiên bản 1.3.0

- Vào [GitHub Releases](https://github.com/infiniti-money/Xuat-hang/releases/latest) và tải `HISA-Kho-Vat-Tu-1.9.0-Setup.exe`. Bộ cài sử dụng tiếng Việt và mặc định cài vào `C:\\Program Files\\HISA Kho Vat Tu`. Có biểu tượng trên Desktop và Start Menu, hỗ trợ gỡ cài.
- Giao diện chính hiển thị logo HISA. Phần mềm tự kiểm tra GitHub Releases khi mở, tải và xác minh bộ cài (SHA-256) trong nền; khi đóng ứng dụng sẽ nâng cấp yên lặng rồi mở lại.
- Chế độ `/VERYSILENT` ẩn trình hướng dẫn cài đặt nhưng **không thể bỏ qua cửa sổ UAC của Windows** khi nâng cấp ứng dụng cài trong Program Files. Nếu không cấp quyền quản trị, phiên bản cũ và dữ liệu vẫn giữ nguyên.
- Tài liệu ứng dụng: **Thư viện → Tài liệu → HISA Kho Vat Tu → APP KHO → data**.
- Sao lưu ZIP: **Thư viện → Tài liệu → HISA Kho Vat Tu → Backups**; các bản sao Excel trước khi ghi nằm trong thư mục **Backups → Excel**.
- Gỡ phần mềm hoặc nâng cấp không xóa dữ liệu và bản sao lưu trong Thư viện. Khi nâng cấp từ bản cũ, các file dữ liệu tìm thấy tại vị trí cũ sẽ được chuyển sang nếu file đích chưa tồn tại.


### Quy tắc phân biệt kiện Hưng Yên khi ghi Tổng hợp.xlsx
- **Ngày cont đi khác nhau luôn là hai kiện riêng**, kể cả khi cùng số hợp đồng, công trình, chủng loại và số lượng vật tư.
- Khi ghi vào trang `chi tiết` của `Tổng hợp.xlsx`, giữ nguyên tên công trình và nối ngày cont đi dạng ngắn trong ngoặc: `Công trình A T1 (26.10)`, `Công trình A T1 (27.10)`. Không ghi lặp ngày nếu tên đã có đúng hậu tố đó.
- Hai cột ẩn AA/AB ghi số cont và mã kiện nguồn; cột ẩn **AC ghi ngày cont đi đầy đủ yyyy-MM-dd** để phân biệt cả khác năm có cùng ngày/tháng. Ba cột đều kiểm tra trước khi ghi, không ghi đè dữ liệu người dùng.
- Ngày cont về và ngày cont đi được quản lý riêng; không tự chuyển hàng dự kiến về thành hàng đã về.


**Mỗi kiện vật lý là một bản ghi riêng**, không gộp theo số hợp đồng:
- Cùng số HĐ nhưng **khác số lượng hoặc danh mục vật tư** → giữ các kiện riêng.
- Cùng HĐ, cùng số lượng nhưng tên công trình có **T1 / T2, Thang 1 / Thang 2 hoặc (1) / (2)** → các kiện riêng.
- Cùng HĐ, cùng vật tư và số lượng nhưng **cont đi khác nhau** → các kiện riêng, có ID kiện nguồn và số cont để tránh ghi đè.
- Ảnh Gemini chỉ là lịch dự kiến: khi cont về thực tế, chọn đúng **từng kiện**, đối chiếu ngày cont đi / số cont / số HĐ / công trình và xác nhận mới ghi vào chi tiết của `Tổng hợp.xlsx`.
- Bản mới ghi mã cont và ID kiện nguồn vào hai cột ẩn **AA / AB** của trang `chi tiết`, giữ nguyên vùng hiển thị A:J. Nếu các cột ẩn đã có dữ liệu của ứng dụng khác, HISA dừng để tránh ghi đè.
- Những nguồn không xác định được kiện thuộc cont nào được cảnh báo và **không tự đoán**. Các dòng lịch chưa xác nhận không được nhập kho.

## HISA v1.9.0 – Lịch nhập/xuất từ ảnh Zalo hoặc số hợp đồng nhập tay

Mở **Trung tâm Gemini AI → Đọc lịch Zalo / Nhập hợp đồng**. Đây là một màn hình chung cho **hai danh sách độc lập**: (1) cont dự kiến về kho Hưng Yên và (2) hợp đồng dự kiến bàn giao. Các số HĐ có trên ảnh vẫn được Gemini đọc; những số phát sinh chưa có trên ảnh có thể **dán nhiều dòng hoặc thêm thủ công vào cùng lịch**, không cần API Key khi nhập tay.

- **Tạo lịch bằng tay** khi chưa có ảnh; **Mở lịch đã duyệt** để tiếp tục phiên trước, kể cả lịch chỉ có hợp đồng xuất.
- Phần **Thêm số hợp đồng thủ công**: chọn nhập kho hay bàn giao, dán một mã mỗi dòng, nhập công trình/đơn vị nếu biết, số cont và ngày cont đi đối với hàng về, ghi chú và ưu tiên. Nếu khớp đúng một danh tính trong nguồn, HISA tự điền thông tin; nếu cùng HĐ nhiều T1/T2 hoặc chưa có nguồn, giữ trạng thái **Chưa xác nhận**, không đoán sai công trình.
- Hai đợt cùng số HĐ nhưng khác cont/ngày cont đi là **hai dòng lịch riêng**. Khi nhận thật, chọn HĐ ở cột **Chọn nhận**, sau đó đối chiếu **từng kiện vật lý**, ngày cont đi và mã cont trên màn hình xác nhận cuối; chỉ ghi `Tổng hợp.xlsx` sau khi người dùng duyệt.
- Ở **Phần 2 – Xuất kho**, tích cột **Làm phiếu** trên HĐ ảnh Zalo hoặc nhập tay; kiểm tra dữ liệu hợp đồng, vật tư/serial máy kéo, rồi tạo **phiếu chờ xuất**, chưa chuyển thành Đã xuất.
- Sau bất kỳ chỉnh sửa ngày, thông tin nguồn hoặc thêm HĐ, lịch phải **duyệt lại trước khi ghi hoặc lập phiếu**; chuyển trạng thái chọn không được hiểu là phê duyệt tự động.
- **Đã có LX** vẫn là *đã có lịch xuất*, không phải đã có lái xe, đã bàn giao hay đã xuất hàng.
- Chức năng nhập tay vẫn hoạt động khi Gemini không có khóa API; Gemini API Key hiện có không bị thay đổi, các file Excel nguồn không bị chỉnh sửa chỉ vì người dùng nhập lịch.

## HISA v1.8.0 – Giao diện tập trung theo quy trình thực tế

**6 mục chính thay cho menu nhiều mục trùng:** Tổng quan · Điều hành xuất hàng · Cont & kiện Hưng Yên · Tra cứu hợp đồng · Trung tâm Gemini AI · Quản lý & lịch sử.

- **Quản lý & lịch sử** gom truy cập **Trạng thái hợp đồng (hoãn/hủy)**, **Phiếu bàn giao**, **Lịch sử xuất & báo cáo**, **Cấu hình & sao lưu**, **Mẫu phiếu in** và **Thông tin & cập nhật** vào một màn hình. Nút Phiếu bàn giao trong Điều hành xuất hàng vẫn là lối tắt tới **cùng danh sách phiếu**, không tạo bản sao dữ liệu.
- Các thao tác ghi kho, xác nhận xuất và xóa trạng thái vẫn nằm trong màn nghiệp vụ với bước xác nhận. Không di chuyển hoặc gộp vật lý file Excel, JSON hay dữ liệu Windows Credential Manager khi thay menu.
- Bản giao diện này **không thêm chức năng phục hồi ZIP**; chờ bản phục hồi có kiểm thử an toàn riêng.

1. Mở HISA → thấy lịch dự kiến hôm nay/ngày mai nếu có, kiện cần chuẩn bị và cont dự kiến về. Nếu chưa có lịch, phần mềm hỏi anh nhập ảnh Zalo hoặc nhập thủ công.
2. Vào **Điều hành xuất hàng** → nạp lịch AI đã duyệt hoặc thêm HĐ phát sinh → đối chiếu chuẩn bị vật tư → lập phiếu chờ → chỉ xác nhận sau bàn giao.
3. Vào **Cont & kiện Hưng Yên** → xem lịch cont đi / dự kiến về → tích đúng kiện thực tế về → duyệt ghi Tổng hợp.xlsx; có lối nhập cont thủ công và rà soát kiện trùng số HĐ nâng cao.
4. Vào **Trung tâm Gemini AI** để trò chuyện hoặc đọc ảnh Zalo. Chỉ gửi tóm tắt dữ liệu kho khi bật cho phép; khóa Gemini lưu ở Cấu hình, không nhập lại khi nâng cấp.
5. Vào **Báo cáo & tiện ích** để xem báo cáo, phiếu và in mẫu. Các tính năng cũ không bị xóa, chỉ gom điều hướng.

Giữ nguyên quy tắc: cùng HĐ nhưng khác cont, ngày cont đi, số lượng, quy cách hoặc T1/T2 là các kiện độc lập. Chưa cập nhật dữ liệu không tự coi là thiếu; chưa có phiếu xác nhận không coi là đã xuất.

## Trợ lý Gemini AI trực tiếp trong phần mềm (v1.7.0)

Mở **Trợ lý Gemini AI** từ thanh điều hướng hoặc nút trên Tổng quan kho để đặt câu hỏi bằng tiếng Việt. Dùng Gemini API Key đã lưu trong **Cấu hình & sao lưu**; không có kết nối GPT. Có thể hỏi cách làm phiếu, quy tắc phân biệt kiện, dự kiến xuất và tra cứu vật tư.

- **Mặc định chỉ gửi câu hỏi và lịch sử trò chuyện** đến Gemini qua Internet.
- Tích **Cho phép Gemini đọc tóm tắt dữ liệu kho liên quan** khi cần hỏi dữ liệu thực tế. HISA chỉ gửi một bản tóm tắt có giới hạn; câu hỏi có mã HĐ đầy đủ mới được đính kèm vật tư của HĐ đó. Không gửi file Excel nguyên bản, đường dẫn và serial. Bật/tắt chế độ này bắt đầu phiên chat mới.
- Lịch sử trò chuyện chỉ nằm trong bộ nhớ đang chạy, bấm **Xóa hội thoại** để làm mới. Không có lưu hội thoại hoặc ghi dữ liệu kho từ AI.
- Gemini chỉ hỗ trợ tư vấn; **không tự nhập kho, trừ tồn, ghi nhận Đã xuất hoặc lưu phiếu bàn giao**. Anh duyệt mọi bước trong các màn hình chức năng hiện hữu.
- Muốn dùng chat cần Internet và Gemini API Key còn hiệu lực/hạn mức.

## Bản vá v1.6.1: tách kiện theo ngày cont đi

- Hưng Yên nhận hàng đi hai ngày **26.10** và **27.10** thì quản lý thành hai kiện riêng ngay cả khi trùng số HĐ, công trình và số lượng.
- Trong `Tổng hợp.xlsx` → `chi tiết`: tên công trình sẽ có hậu tố ngày cont đi: `Công trình A T1 (26.10)`, `Công trình A T1 (27.10)`.
- Ngày cont đi đầy đủ được giữ ở cột ẩn AC; số container và mã kiện nguồn lần lượt ở AA và AB. Vẫn có thể tra cứu theo tên công trình gốc mà không bị nhầm do hậu tố ngày.
- Cả nhập theo ảnh Gemini đã duyệt và **nhập cont thủ công** đều không thay thế kiện khác ngày; không nhập kho tự động từ lịch dự kiến.
- Gặp nguồn cũ có khả năng trùng kiện nhưng chưa có mã cont hoặc ID nguồn, phần mềm yêu cầu kiểm tra trước khi ghi.

## HISA v1.6.0 – Giao diện điều hành và nhập cont thực tế

- Mở ứng dụng: trang **Tổng quan kho** hiển thị lịch xuất theo ngày, số hợp đồng sẵn sàng/thiếu vật tư/cần kiểm tra.
- **Hàng dự kiến xuất kho từ Gemini**: kiểm tra và lưu lịch, tích ô **Làm phiếu** ở từng hợp đồng cần xuất, bấm **Lập phiếu từ hợp đồng đã tích**. HISA đối chiếu đúng số HĐ + công trình + công ty, sau đó mở phiếu chờ cho anh kiểm tra và lưu. Không tự ghi đã xuất.
- **Hàng dự kiến về kho**: sau khi cont về thực tế, vào **Cont đã về kho (AI)**, chọn ngày thực nhận, tích các container, xem kiện nguồn từ trang Cont đi Hưng Yên, xác nhận ghi trang chi tiết của **Tổng hợp.xlsx**. Không tự ghi nhập khi chỉ mới có lịch.
- Giao diện WPF mới gồm thanh điều hướng chuyên nghiệp, bảng dữ liệu dễ đọc, các thẻ tình trạng, tìm kiếm và thao tác nhanh; không cần cài thêm Python/Node.
- Gemini API Key vẫn lưu an toàn trong Windows Credential Manager ở mục **Cấu hình & sao lưu**, có thể lưu/thay/xóa.

## Gemini AI – nhập khóa một lần, lưu sau cập nhật (v1.5.2)

- HISA **chỉ sử dụng Gemini**, bỏ GPT/OpenAI khỏi màn hình phân tích ảnh Zalo.
- Vào **Cấu hình & sao lưu → Gemini AI**, dán API Key, bấm **Lưu / thay Gemini API Key**. Khóa lưu trong Windows Credential Manager của tài khoản Windows hiện tại, không nằm trong thư mục cài đặt hoặc tệp Excel/JSON/backup và không bị xóa khi nâng cấp cùng tài khoản.
- Màn hình AI chỉ cần chọn ảnh Zalo rồi bấm **Phân tích ảnh với Gemini**. Đọc hai phần hàng dự kiến về Hưng Yên và lịch dự kiến xuất kho, tự cảnh báo dòng cần xác minh. Duyệt trước khi lưu, không tự ghi xuất/nhập kho.
- Để thu hồi khóa: vào **Cấu hình & sao lưu → Xóa Gemini API Key**, xác nhận. Chỉ khóa bị xóa, không xóa dữ liệu kho.
- Giao diện mới bổ sung quy trình bốn bước, thẻ số liệu tổng quan, màn hình cấu hình rõ ràng và thông báo lỗi dễ hiểu.
- **Lưu ý:** Khóa tồn tại qua cập nhật HISA nhưng không chuyển tự động sang tài khoản Windows hoặc máy tính khác. Nếu xóa tài khoản Windows thì phải nhập lại.
- Kết nối Gemini yêu cầu Internet và hạn mức API hợp lệ. Khóa chỉ được gửi đến Google qua HTTPS khi anh chủ động phân tích ảnh.

## Sẵn sàng xuất hàng theo ngày (v1.5.0 thử nghiệm)

- Mở HISA: Tổng quan hiện kế hoạch hôm nay nếu có, nếu không thì kế hoạch ngày mai. Khi chưa có lịch, giao diện hỏi nhập ảnh Zalo hoặc thêm hợp đồng phát sinh.
- Vào **AI lịch nhập – xuất kho**, đọc ảnh và duyệt. Vào **Sẵn sàng xuất hàng**, chọn ngày, bấm **Nạp lịch AI đã duyệt**. Chỉ lấy phần lịch xuất; không coi container dự kiến về là hàng đã nhập.
- Bổ sung hợp đồng phát sinh bằng tay, lý do **tùy chọn**, chọn **Kho thành phẩm** hoặc **Xuất trực tiếp khách**.
- Kiểm tra từng kiện Hưng Yên theo số hợp đồng, công trình, tên vật tư đầy đủ có quy cách (700/750 là hai dòng khác nhau), số lượng và đơn vị. Nếu dữ liệu chưa cập nhật, không suy đoán đủ hoặc thiếu.
- Nhập số lượng thực tế đã chuẩn bị, máy kéo phải có serial tương ứng mới báo sẵn sàng. Vật tư đã chuẩn bị vẫn giữ ở kho Hưng Yên **chờ đến lịch** và cần phiếu bàn giao được xác nhận riêng.
- Ghi nhận tại APP KHO/data/dispatch_readiness.json, không tự ghi Excel gốc, lịch sử xuất hoặc trừ tồn kho.
- Giới hạn thử nghiệm: chưa tự động đồng bộ file máy kéo/đầu cửa cabin độc lập do chưa có mẫu. Cần rà soát số lượng đã chuẩn bị khi có nhiều lần xuất cùng hợp đồng.

## AI đọc ảnh bảng lịch kho (v1.4.0 – giao diện cũ, đã thay bằng Gemini v1.5.2)

1. Mở **AI lịch nhập – xuất kho** trên thanh điều hướng; tải ảnh chụp bảng Excel từ Zalo về máy rồi chọn JPG/PNG/WEBP.
2. Nhập API Key OpenAI và Gemini (cung cấp bởi tài khoản dịch vụ API, không phải mật khẩu ChatGPT). Nhập cả hai để AI kiểm tra chéo; nếu một API lỗi, phần mềm có cảnh báo.
3. Bấm **GPT + Gemini · Phân tích ảnh**; xem **PHẦN 1 · NHẬP KHO** theo từng container và **PHẦN 2 · XUẤT KHO** riêng. Kiểm tra ngày nhập kho, ngày xuất container, mã hợp đồng, công trình, ghi chú và đơn vị.
4. Sửa bất kỳ hàng nào cần thiết, kiểm tra cảnh báo, chọn **Lưu kế hoạch đã duyệt**. Tệp JSON được lưu riêng tại Documents/HISA Kho Vat Tu/APP KHO/data/ai_schedules. Việc duyệt này **không cập nhật sổ xuất hoặc tồn kho**.
5. Bấm **Nạp các hợp đồng xuất vào kế hoạch** để chuyển mã sang màn hình lập phiếu chờ cũ, đối chiếu vật tư và xác nhận riêng.

Quy tắc nghiệp vụ: **Đã có LX = đã có lịch xuất**, không phải tên lái xe, không phải hàng đã xuất. Ô ghi chú trống = chưa xác nhận lịch xuất. Hợp đồng trùng nhưng khác công trình không được tự động gộp; khác nhau giữa hai AI được đưa vào danh sách kiểm tra. Không tự động ghi ngày về kho dựa trên lịch dự kiến. Ghi chú “Khách cần gấp” được giữ lại.

Chế độ AI yêu cầu Internet, API Key riêng và có thể tính phí theo nhà cung cấp. API Key chỉ được giữ trong bộ nhớ trong phiên chạy; không lưu file, không đưa vào bản sao lưu và không được nhúng trong bản phát hành công khai. Ảnh chỉ được gửi khi người dùng chủ động bấm phân tích. HISA không tự đọc tin nhắn Zalo hoặc yêu cầu đăng nhập Zalo.

## Bản sửa lỗi 1.2.1

Đã rà soát và sửa lỗi tải lại phiếu, đọc số lượng, hợp đồng bị bỏ chọn vẫn bị ghi xuất, thay thế các dòng Excel xen kẽ, serial rỗng, sao lưu và phân trang A5. Bản đóng gói đạt 220 kiểm tra. Xem chi tiết trong [AUDIT_REPORT.md](AUDIT_REPORT.md).

Ô **Xuất / in** ở từng dòng là danh sách vật tư được bàn giao. Hợp đồng không còn dòng nào được chọn sẽ không bị ghi nhận là đã xuất; toàn bộ kiện gốc vẫn lưu trong hồ sơ để đối chiếu. Số lượng chấp nhận `1,5` hoặc `1.5`; ô nhập không hợp lệ phải được sửa trước khi lưu hoặc in.

## Logo và serial máy kéo · phiên bản 1.2.0

Logo Hisa Elevator do người dùng cung cấp được giữ nguyên, nhúng vào thanh bên và trang Thông tin phần mềm. Biểu tượng của cửa sổ và file `.exe` dùng cùng logo, có các kích thước 16–256 pixel. File chạy đã chứa ảnh và icon; không cần giữ ảnh ở thư mục Downloads để sử dụng. Nguồn ảnh và bộ tạo icon C# được giữ ở `src\Hisa.App\Assets` và `tools\LogoBuilder`.

Khi phiếu có **máy kéo đang chọn** và bạn xác nhận **Đã xuất**, ứng dụng tự mở bảng **Serial máy kéo xuất kho** trước khi ghi xuất hàng. Bảng hiển thị số hợp đồng, công trình, model máy và số thứ tự từng máy. Nếu một dòng có số lượng 2 thì phải nhập 2 serial. Có thể dán nhiều serial theo thứ tự, mỗi dòng một serial, hoặc nhập trực tiếp từng ô.

- Không xác nhận xuất khi thiếu serial, trùng serial trong phiếu hoặc serial đã xuất theo phiếu khác đang Đã xuất. Cảnh báo ghi rõ phiếu/hợp đồng liên quan. Serial được giữ dưới dạng chữ, bao gồm số 0 đầu và dấu gạch nối.
- Phiếu chờ có thể nhập serial trước bằng **Serial máy kéo · nhập / sửa**. Dữ liệu chỉ được ghi khi lưu phiếu; đóng bảng bằng Quay lại không đổi phiếu. Những phiếu cũ không có serial vẫn đọc được; khi xuất hoặc lưu lại ở trạng thái Đã xuất, cần bổ sung serial máy kéo.
- Khi sửa số lượng/model hoặc bỏ dòng khỏi danh sách bàn giao, bảng serial được dựng lại theo đúng danh sách đang chọn. Không tự chuyển serial sang model khác.
- Trong **Phiếu bàn giao**, dùng **Xem serial máy kéo** hoặc tìm bằng serial ở ô tìm kiếm để tra cứu. Bản in phiếu, bản in báo cáo ngày và báo cáo Excel có kèm serial.
- `Thành phẩm xuất kho.xlsx` ghi serial theo từng hợp đồng ở cột Ghi chú. `XUẤT HÀNG\Sổ theo dõi xuất hàng.xlsx` có bảng **Serial máy kéo**, một dòng mỗi máy, cùng mã phiếu/ngày/trạng thái/công trình. Phiếu hủy được giữ trong bảng serial với đúng trạng thái để tra vết, và được gỡ khỏi danh sách xuất thực tế theo quy tắc hiện có.

## Các chức năng cập nhật 1.1.0

- **Thông tin phần mềm** trên thanh bên hiển thị đúng tên, người tạo, số điện thoại và email; có nút sao chép liên hệ.
- **Mẫu phiếu in → Tạo mẫu phiếu mới** tạo một mẫu có mã riêng. Có thể chọn ba bố cục, sửa nội dung, tên cột, chữ ký, khổ giấy, cỡ chữ và căn lề; **Sửa mẫu / căn lề** chỉnh mẫu đã lưu. Có thể tạo hoặc sửa mẫu ngay trên màn hình lập phiếu.
- **Phiếu bàn giao → Tạo phiếu / Sửa phiếu** cho chỉnh danh sách vật tư, đơn vị, số lượng, ghi chú, ngày và mẫu in. Xem trước/in trước khi lưu. Khi đổi hợp đồng hoặc bộ lọc, cần tải lại vật tư để tránh lưu nhầm danh sách cũ.
- Có đủ bốn trạng thái **Chờ xuất – Đã xuất – Tạm hoãn – Đã hủy**, chuyển bằng các nút trong danh sách hoặc ngay khi sửa phiếu. Tạm hoãn/hủy cần lý do; lịch sử thời điểm và lý do được lưu, có nút **Lịch sử trạng thái** để tra cứu.
- Ngay khi nhập số hợp đồng, vùng cảnh báo kiểm tra mã thiếu dữ liệu, đã xuất, đã bàn giao, đã có phiếu chờ, đang tạm hoãn hoặc đã hủy. **Xem toàn bộ cảnh báo** hiển thị công trình, mã phiếu, ngày và lý do. Trước khi lưu hoặc đánh dấu đã xuất, ứng dụng kiểm tra lại lịch sử hiện tại. Sửa phiếu không báo trùng với chính phiếu đó.
- Phiếu chờ/phiếu đã in chỉ được cảnh báo là **đã có phiếu bàn giao**; chỉ trạng thái **Đã xuất** hoặc lịch sử bàn giao phù hợp mới xác nhận đã xuất/bàn giao. Các công trình trùng số hợp đồng được xét riêng.

Các kiểm tra phiên bản sử dụng dữ liệu tạm và không ghi vào workbook thực tế.

Ứng dụng cửa sổ Windows viết bằng **C#, .NET 10 và WPF**. Dữ liệu Excel được đọc trực tiếp bằng Open XML; các thao tác ghi dùng ClosedXML. Chương trình không cần Python, máy chủ web hay Microsoft Excel để hoạt động.

## Mở phần mềm

Nhấp đúp **`publish\HISA Kho Vat Tu.exe`** trong thư mục HISA APP. Bản phát hành đã kèm .NET cho Windows 64 bit.

Trong **Cấu hình & sao lưu**, chọn một thư mục nguồn. Ứng dụng quét Excel trong thư mục đó và tự nhận diện `Tổng hợp.xlsx`, `KT tổng hợp.xlsx`, `Thành phẩm xuất kho.xlsx` trong thư mục nguồn hoặc các thư mục cha gần đó. Dữ liệu ứng dụng được lưu ngoài mã nguồn tại `APP KHO\data`; dữ liệu cũ được sao chép khi chuyển phiên bản và không bị xóa.

Vào **Cấu hình & sao lưu** để kiểm tra đường dẫn. Nếu sử dụng bản HISA cũ đồng thời, hai bản có thể cùng ghi các workbook chung; nên thoát bản cũ trước khi cập nhật dữ liệu hoặc xuất hàng bằng bản mới.

## Chức năng

- **Tổng quan kho:** nút truy cập theo kiện, theo hợp đồng; thống kê sáu nhóm vật tư; phiếu chờ, hoãn, đã xuất, hủy.
- **Tra cứu hợp đồng:** nhập một hoặc nhiều mã, mỗi dòng hoặc dấu phẩy/chấm phẩy một mã. Tìm chính xác; có tìm thêm theo công trình/công ty, ngày cont về và ngày xuất. Chọn nhiều nhóm hoặc từ khóa vật tư theo điều kiện khớp ít nhất một từ khóa/nhóm.
- **Kiện Hưng Yên:** mỗi khối HƯNG YÊN riêng trong Excel là một kiện. Hai khối giống số hợp đồng/ngày/công trình vẫn giữ thành hai kiện. Nhấp đúp để xem toàn bộ vật tư.
- **Tạo phiếu bàn giao:** nạp vật tư theo mã hợp đồng; chọn dòng in, sửa số lượng/ghi chú, thêm dòng, xem trước và lưu chờ hoặc ghi nhận đã xuất. Giữ đầy đủ danh sách vật tư của các kiện đã chọn trong hồ sơ phiếu, gồm cả dòng không in.
- **Kế hoạch xuất hàng:** nhập nhiều số hợp đồng một lần rồi tích từng công trình; mỗi công trình có một phiếu chờ và mã riêng. Mã thiếu dữ liệu được báo riêng; có thể chủ động chọn tạo phiếu trống để chờ bổ sung, không thể đánh dấu đã xuất khi chưa có vật tư.
- **Phiếu bàn giao:** lọc chờ, hoãn, đã xuất, hủy; sửa, in lại, chuyển từng phiếu sang đã xuất/hoãn/hủy hoặc đưa về chờ. Lý do và thời điểm được lưu. Khi hoãn, hợp đồng được gắn cảnh báo; khi trạng thái thay đổi, cảnh báo từ phiếu được cập nhật.
- **Cont đã nhập kho:** nhập nhiều mã và ngày cont về, đối chiếu số lượng/vật tư với KT. Mã khớp được ghi dù còn mã chưa có nguồn; ngày khác và các công trình khác được giữ nguyên. Nhập lại cùng hợp đồng/công trình/ngày thay thế đúng nhóm để tránh nhân đôi.
- **Đối chiếu KT:** đồng bộ ngày cont về và vật tư của các công trình có trong KT vào trang `chi tiết`; giữ các công trình khác và các trang không liên quan. Có bản sao lưu trước khi ghi.
- **Hoãn / hủy lấy hàng:** ghi trạng thái cho nhiều mã, kèm công trình và lý do. Cảnh báo được đưa vào tra cứu và kiểm tra trước khi lưu phiếu.
- **Mẫu phiếu in:** sửa hoặc sao chép mẫu nội bộ và mẫu riêng từng hợp đồng. Chỉnh nội dung, tên cột, chữ ký, tiền tố mã phiếu, A4/A5, chiều giấy, phông/cỡ chữ, lề và căn chỉnh. Bản in tự phân trang, lặp tiêu đề và có mã phiếu/số trang. Dùng **Microsoft Print to PDF** trong hộp thoại in nếu cần PDF.
- **Báo cáo ngày:** số phiếu chờ/hoãn/đã xuất/hủy, vật tư từng phiếu, tổng sáu nhóm, cảnh báo hợp đồng, phiếu hoãn còn chờ và lịch sử xuất theo sổ. Có xem trước/in và xuất Excel. Ngày báo cáo là ngày kế hoạch/ngày xuất của phiếu; trạng thái thể hiện hiện tại.
- **Sao lưu:** tạo ZIP chứa cấu hình, lịch sử, mẫu phiếu và các workbook chuẩn. Bản sao trước khi ứng dụng ghi Excel nằm trong `.hisa-backups` cạnh workbook.

## Quy tắc dữ liệu

Nguồn vật tư tra cứu/lập phiếu là **Tổng hợp.xlsx**. Trang `Cont đi Hưng Yên` lấy từ danh mục cont; trang `chi tiết` theo dõi ngày cont về và danh mục nhận thực tế. Khi một kiện có cả hai nguồn, danh sách đã nhập ở `chi tiết` được ưu tiên. Các công trình cùng mã hợp đồng nhưng khác tên/công ty vẫn có hồ sơ riêng. Mã có `(1)`, `(2)` được giữ phân biệt; tiền tố BG được bỏ, số 0 đầu/định dạng số được đối chiếu thống nhất; mã thập phân được giữ đúng giá trị số.

Khi **Đã xuất**, phần mềm cập nhật `Thành phẩm xuất kho.xlsx` theo mẫu có sẵn và `XUẤT HÀNG\Sổ theo dõi xuất hàng.xlsx`, gồm đơn, vật tư bàn giao, toàn bộ kiện và kế hoạch/trạng thái. Mỗi dòng do ứng dụng ghi có mã liên kết phiếu. Cập nhật lại không ghi trùng; hủy/đưa về chờ chỉ gỡ các dòng của phiếu liên quan. Các dòng lịch sử khác được giữ nguyên. Nếu Excel khóa file, phiếu vẫn được lưu, hiển thị cảnh báo chờ ghi sổ và tự thử lại.

Số **hợp đồng**, **công trình**, **kiện** và **dòng vật tư** là bốn chỉ tiêu riêng. Một hợp đồng có thể thuộc nhiều nhóm vật tư/trạng thái nên không cộng số ở các nhóm để tính tổng hợp đồng. Mã không có kiện Hưng Yên được báo riêng; lịch sử xuất không được dùng để dựng thêm vật tư.

## Tốc độ và tự cập nhật

Ứng dụng mở dữ liệu lưu nhanh trước, sau đó kiểm tra Excel trong nền. Bộ đọc chỉ lấy các trang/cột cần thiết, lưu chỉ mục theo hợp đồng và chỉ đọc lại các file cont đã thay đổi. Các bảng dùng ảo hóa dòng/cột. Mặc định kiểm tra nguồn mỗi 10 giây; thay đổi cont cập nhật trang cont, thay đổi KT cập nhật trang chi tiết. Lần mở đầu chỉ đọc workbook hiện có; không tự viết lại ngay khi khởi động. Có thể tắt từng loại đồng bộ trong cấu hình.

Kiểm tra trên bản sao dữ liệu thực tế khoảng 16.600 dòng: đọc và ghép dữ liệu khoảng 2 giây trên máy hiện tại; tốc độ thực tế còn phụ thuộc ổ đĩa, OneDrive và độ lớn workbook. Cập nhật/ghi Excel chạy nền, có chỉ báo tiến độ. Khi nguồn đọc lỗi/rỗng, ứng dụng giữ dữ liệu đã có và hiện cảnh báo thay vì xóa bảng tổng hợp.

Phím tắt: **Ctrl+F** tra cứu, **Ctrl+N** phiếu mới, **F5** cập nhật dữ liệu.

## Mã nguồn và đóng gói

Giữ toàn bộ thư mục `HISA APP` để tiếp tục sửa. Các phần chính:

| Tệp | Chức năng |
| --- | --- |
| `src\Hisa.App\MainWindow.xaml*`, `Theme.xaml` | Giao diện Windows và thao tác người dùng |
| `Models.cs` | Mô hình, chuẩn hóa số HĐ và từ khóa vật tư |
| `WarehouseService.cs` | Chỉ mục, tra cứu/báo cáo, lịch sử, đồng bộ nền |
| `ExcelStore.cs` | Đọc/ghi và đối chiếu workbook |
| `PrintService.cs`, `TemplateEditorWindow.cs` | Phân trang, xem trước/in và sửa mẫu |
| `SelfTests.cs`, `ExcelDiagnostics.cs` | Kiểm tra nghiệp vụ bằng dữ liệu tạm |
| `data` | Cấu hình, phiếu, mẫu, trạng thái và bộ nhớ đệm |

Máy sửa/biên dịch cần **.NET SDK 10**. Chạy `BUILD.ps1` để tạo lại bản tự chứa vào `publish`. Mở file `src\Hisa.App\Hisa.App.csproj` bằng Visual Studio hoặc IDE hỗ trợ C#.

Kiểm tra không đụng workbook thực tế:

```powershell
& '.\publish\HISA Kho Vat Tu.exe' --self-test --output "$env:TEMP\hisa-csharp-selftest.json"
```

Mở cửa sổ với dữ liệu thử riêng:

```powershell
& '.\publish\HISA Kho Vat Tu.exe' --demo
```

Kết quả kiểm tra và đo tốc độ bản phát hành được lưu trong `verification`.
