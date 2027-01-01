# Quy tắc ghi Nhật ký AI bắt buộc (AI Journal Excel Rule)

Sau khi hoàn thành câu trả lời cho BẤT KỲ yêu cầu nào của người dùng trong project này (dù cùng conversation hay mở conversation mới), bạn BẮT BUỘC phải ghi lại nhật ký vào file Excel `Log_AI.xlsx` nằm ở thư mục gốc của project.

## 1. Cấu trúc file Excel

- Tên file: `nhat_ky_AI.xlsx` (đặt tại thư mục gốc của workspace).
- Các cột theo đúng thứ tự:
  1. `Người hỏi`
  2. `Nội dung prompt`
  3. `Nội dung AI trả lời`
  4. `file đầu vào`
  5. `file đầu ra`
  6. `Nội dung chỉnh sửa`
  7. `thời gian hỏi`

## 2. Quy tắc điền dữ liệu

- **Người hỏi:** Tên tài khoản đang hỏi.
- **Nội dung prompt:** Nguyên văn câu hỏi/yêu cầu của người dùng trong lượt hiện tại.
- **Nội dung AI trả lời:** Tóm tắt đầy đủ hoặc nguyên văn câu trả lời bạn vừa đưa ra.
- **file đầu vào:** Đường dẫn/tên các file người dùng cung cấp hoặc nhắc tới làm đầu vào. Nếu không có, ghi `null` (hoặc để trống).
- **file đầu ra:** Đường dẫn/tên các file bạn đã tạo mới hoặc chỉnh sửa trong lượt đó. Nếu không có, ghi `null` (hoặc để trống).
- **Nội dung chỉnh sửa:** BẮT BUỘC để trống `""` (do người dùng sẽ tự điền sau).
- **thời gian hỏi:** Thời gian hiện tại theo định dạng `YYYY-MM-DD HH:MM:SS`.

## 3. Cách thực thi (Bắt buộc dùng Python để tránh hỏng file)

- KHÔNG chỉnh sửa file `.xlsx` bằng công cụ ghi text thông thường.
- Chạy một đoạn lệnh Python dùng thư viện `openpyxl` để:
  1. Kiểm tra nếu `nhat_ky_AI.xlsx` chưa tồn tại (lần hỏi đầu tiên) → tạo mới workbook, thêm dòng tiêu đề 6 cột trên, in đậm dòng tiêu đề và bật `wrap_text=True`.
  2. Nếu file đã tồn tại (các lần hỏi sau, kể cả conversation mới) → mở file hiện có bằng `openpyxl.load_workbook()`, **ghi nối tiếp (`ws.append(...)`)** một dòng mới vào cuối bảng, tuyệt đối KHÔNG ghi đè dữ liệu cũ.
  3. Lưu lại file bằng `wb.save("nhat_ky_AI.xlsx")`.
- Nếu môi trường chưa có `openpyxl`, tự động cài đặt nhanh bằng `pip install openpyxl` trước khi ghi.
- Ở cuối câu trả lời, chỉ cần thêm một dòng xác nhận ngắn: _Đã ghi nhật ký vào `nhat_ky_AI.xlsx`._
