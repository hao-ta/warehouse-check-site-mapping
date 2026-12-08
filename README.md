# Huawei Warehouse Checker

Ứng dụng Windows kiểm hàng theo từng hộp từ sheet `SN LIST` hoặc bảng `Serial Number List` trong Packing List Excel. Dữ liệu được lưu trên máy để có thể đóng và mở lại ứng dụng giữa ca kiểm.

Đây là công cụ cộng đồng không chính thức, không liên kết hoặc được chứng thực bởi Huawei hay ELCOM.

## Giấy phép

Phần mềm được phát hành theo giấy phép MIT; xem tệp [LICENSE](./LICENSE).

## Mở ứng dụng

Bấm đúp `dist/HuaweiWarehouseChecker.exe` nếu bạn đã có bản đóng gói. Bản này chạy trên Windows 64-bit, không cần cài Python.

Nếu chạy từ mã nguồn, dùng `run_windows.bat` hoặc mở PowerShell tại thư mục dự án và chạy các lệnh sau. Máy cần Python 3.10 trở lên và có mạng khi cài thư viện.

```powershell
python -m venv .venv
& .\.venv\Scripts\python.exe -m pip install -r requirements.txt
& .\.venv\Scripts\python.exe main.py
```

Sau khi cài, bạn có thể dùng lệnh cuối để mở ứng dụng khi không có mạng.

## Đóng gói và kiểm thử

Sau khi cài thư viện, chạy các lệnh sau để tạo `dist/HuaweiWarehouseChecker.exe` và chạy bộ kiểm thử.

```powershell
& .\.venv\Scripts\python.exe -m pip install PyInstaller
& .\.venv\Scripts\python.exe build_windows.py
& .\.venv\Scripts\python.exe -m unittest discover -s tests
```

## Kiểm hàng

1. Bấm **Nạp Packing List** và chọn file `.xls` hoặc `.xlsx`. Mỗi file là một lô, kể cả khi có nhiều `P/L No.`. Nạp lại cùng file sẽ giữ tiến độ kiểm và đồng bộ SITE theo dữ liệu nguồn.
2. Bấm **Nạp mapping vị trí** và chọn file mapping chi tiết có `Packing List`/`HW SERIAL NO.` hoặc workbook kế hoạch có sheet `Shipment plan by site`. Với workbook kế hoạch, ứng dụng chỉ ghép `ELCOM` thuộc domain `DWDM` hoặc `Power for DWDM`, dùng contract và batch trong Packing List để tìm site; file nguồn không có BOX/SN riêng nên chỉ cập nhật SITE, giữ nguyên CASE/BOX. Nếu đã bắt đầu kiểm, các S/N đã có lượt quét vẫn giữ nguyên dữ liệu và vị trí cũ; mapping chỉ cập nhật S/N chưa kiểm.
3. Dùng **F2** quét S/N khi chưa mở hộp để tra vị trí (không ghi nhận đã nhận). Để kiểm nhận, nhấn **F3** và quét **Box Number**; mã quét phải khớp `BOX NAME` trong Excel. Nếu cần lọc kiện, chọn đúng cặp **SITE và CASE NO.** trước khi quét. Với dòng thiếu mã hộp, chọn kiện rồi bấm **Mở nhóm thiếu BOX NAME**.
4. Kiểm các dòng trong hộp theo bảng dưới đây. Box Name và SITE hiện ở thanh **Hộp đang kiểm**. Khi quét S/N, kết quả hiện tên hàng và thông tin đối chiếu bên dưới.
5. Khi chuyển hộp, nhấn **F3** và quét mã hộp mới. Nhấn **Esc** để hủy chuyển. Hộp đang kiểm dở giữ nguyên tiến độ để bạn quay lại sau.

| Hàng trong hộp | Cách kiểm |
|---|---|
| Có S/N, số lượng dự kiến bằng 1 | Quét S/N. Dùng **F2** để quay lại ô quét. |
| Có S/N, số lượng dự kiến khác 1 | Quét S/N rồi nhập số lượng thực nhận trong hộp thoại. Nếu hủy, có thể quét lại S/N trong hộp đó để nhập sau. |
| Chỉ có Part Number | Mở tab **Kiểm số lượng** và tìm đúng **Part Number** và **dòng Excel**. Sau khi đếm hoặc đo, bấm **Xác nhận đủ** ngay trên dòng nếu khớp. Nếu thiếu hoặc thừa, chọn dòng rồi bấm **Nhập số lượng thực tế**. |

Ví dụ, dự kiến **100 M** và đo được **100 M**, bấm **Xác nhận đủ**. Nếu chỉ đo được **98 M**, nhập **98**. Nhập **0** nếu không nhận được món nào. Khi cùng Part Number có nhiều dòng trong một hộp, kiểm riêng theo dòng Excel và đơn vị hiển thị.

S/N được đối chiếu nguyên văn trong hộp đang mở. Cùng một S/N có thể được ghi nhận riêng ở hai hộp nếu cả hai có trong Excel. Với S/N đã kiểm thực tế và xác định thiếu, chọn dòng ở tab **S/N trong hộp** rồi bấm **Xác nhận thiếu S/N**.

Với Packing List chỉ có bảng `Serial Number List` và không ghi CASE/BOX cho từng S/N, ứng dụng đưa các S/N vào **CASE 1** và nhóm không có mã hộp. Chọn kiện rồi bấm **Mở nhóm thiếu BOX NAME** để kiểm; nguồn không cung cấp thông tin để tách S/N theo từng hộp.

## Máy quét và báo cáo

- **Thử máy quét.** Dùng Honeywell ở chế độ **USB Keyboard (PC)** với phím kết thúc **Enter/CR**. Bật **Chế độ THỬ MÁY QUÉT** để xem mã gửi về. Tắt chế độ này trước khi kiểm thật. Bạn cũng có thể gõ mã và nhấn Enter.
- **Xem tiến độ.** Mở tab **Tiến độ theo hộp** để xem từng hộp, hoặc **Theo SITE và CASE** để xem từng kiện ở site tương ứng. Với lô đã nhập từ bản cũ, nạp lại đúng file Excel nguồn để bổ sung SITE và giữ tiến độ.
- **Xuất kết quả.** Bấm **Xuất báo cáo Excel**. Xem `BOX_PROGRESS` để theo dõi từng hộp, `NO_SERIAL` và `SERIAL_QTY` để đối chiếu số lượng, `MISSING` để xem S/N chưa quét.
- **Sao lưu.** Bấm **Thư mục dữ liệu** để tìm `warehouse.db`. Đóng ứng dụng trước khi sao chép file này. Nạp lại đúng file Excel nguồn sẽ mở tiến độ cũ, còn file nguồn đã sửa sẽ tạo lô mới.
