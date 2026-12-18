# Add-in Outlook "In Full Trang"

Add-in thêm nút **In full trang** khi bạn đọc email. Bấm nút sẽ mở bản xem trước. Ở đó bạn chọn khổ **A4/A3/Letter**, hướng giấy, lề và tỉ lệ. Chế độ "Tự vừa khổ giấy" thu nhỏ email (bảng rộng, ảnh to) cho vừa bề ngang trang nên không bị cắt mép phải. Xong thì bấm **In**.

Mọi xử lý chạy ngay trong Outlook trên máy người dùng. Nội dung email không gửi đi đâu. Máy chủ chỉ phục vụ các file tĩnh (HTML/JS/ảnh).

## Các file

| File | Vai trò |
|---|---|
| `manifest.xml` | File để import vào Outlook (bản chạy thật, cần sửa `https://YOUR-HOST`) |
| `manifest-localhost.xml` | File để thử trên máy mình (`https://localhost:3000`) |
| `taskpane.html/js` | Khung bên phải: lấy nội dung email, ảnh nhúng, thông tin người gửi/nhận |
| `print.html/js` | Cửa sổ xem trước khi in: chọn khổ giấy, tự thu nhỏ, in |
| `assets/` | Icon |

## Bước 1. Đưa các file lên máy chủ HTTPS

Outlook chỉ nạp add-in từ địa chỉ **HTTPS** (chứng chỉ hợp lệ). Bạn chọn một trong ba cách:

- **Máy chủ nội bộ (IIS/nginx)** có chứng chỉ SSL, ví dụ `https://addin.congty.vn/print`. Máy người dùng phải truy cập được địa chỉ này. Nếu FortiGate có lọc web thì nhớ cho phép.
- **GitHub Pages / Azure Static Web Apps / Cloudflare Pages** (miễn phí). Bạn tải nguyên thư mục lên là chạy.
- **Chỉ thử trên máy mình:** xem mục "Thử nhanh bằng localhost" bên dưới.

Sau đó mở `manifest.xml` và **thay tất cả** `https://YOUR-HOST` bằng địa chỉ thật, không có dấu `/` ở cuối, ví dụ `https://addin.congty.vn/print`.

Kiểm tra: mở `https://<địa-chỉ>/taskpane.html` trên trình duyệt. Trang phải hiện ra, không báo lỗi chứng chỉ.

## Bước 2. Import vào Outlook

**Cho riêng bạn (sideload):**
1. Mở Outlook trên web (outlook.office.com), hoặc Outlook mới/cũ trên Windows, hoặc Outlook Mac.
2. Mở trang quản lý add-in: vào trực tiếp https://aka.ms/olksideload, hoặc trong Outlook chọn **Get Add-ins / Add-ins** → **My add-ins**.
3. Ở mục **Custom Addins**, chọn **Add a custom add-in → Add from File…** rồi chọn `manifest.xml`.
4. Mở một email. Nút **In full trang** sẽ hiện trên ribbon, hoặc trong menu **…** / **Apps** của email.

**Cho cả công ty (admin Microsoft 365):**
Vào Microsoft 365 admin center → **Settings → Integrated apps → Upload custom apps** → chọn kiểu *Office Add-in* → tải lên `manifest.xml` → chọn người dùng/nhóm. Thường mất vài giờ (tối đa ~24 giờ) để nút hiện ra ở máy mọi người.

## Bước 3. Sử dụng

1. Mở email → bấm **In full trang** → bấm **Mở bản xem in**.
2. Chọn khổ giấy (A4/A3), hướng (Dọc/Ngang), tỉ lệ để **Tự vừa khổ giấy**.
3. Bấm **In**. Trong hộp thoại in, chọn **cùng khổ giấy** và để Scale ở mức **Mặc định / 100%** (đừng chọn thêm "Fit to page" vì add-in đã thu nhỏ sẵn).

Mẹo: bảng quá rộng sẽ bị thu nhỏ nhiều, chữ khó đọc. Chọn **A3** hoặc **Ngang** thì chữ sẽ to hơn. Dòng trạng thái trên thanh công cụ cho biết đang in ở bao nhiêu %.

Nếu nút **In** không mở được hộp thoại in (một số bản Outlook Mac), hãy bấm **Tải file HTML**, mở file bằng Chrome/Edge rồi in (Ctrl+P).

## Thử nhanh bằng localhost (máy có Node.js)

```bash
cd outlook-print-addin
npx office-addin-dev-certs install          # tạo & tin cậy chứng chỉ localhost (chạy 1 lần)
npx http-server -S -p 3000 \
  -C ~/.office-addin-dev-certs/localhost.crt \
  -K ~/.office-addin-dev-certs/localhost.key
```

Sau đó sideload file `manifest-localhost.xml` như ở Bước 2. Giữ cửa sổ lệnh chạy trong lúc dùng thử.

## Yêu cầu & giới hạn

- Outlook trên web, Outlook mới cho Windows, Outlook cổ điển (Microsoft 365, bản 2016 trở lên), Outlook Mac. Outlook trên điện thoại chưa hỗ trợ.
- Ảnh nhúng trong thư (logo, chữ ký) cần Mailbox API 1.8 (Outlook Microsoft 365 bản mới). Bản cũ hơn vẫn in được nội dung chữ, chỉ thiếu các ảnh nhúng đó.
- Add-in chỉ xin quyền **ReadItem**, tức là chỉ đọc email đang mở.
- Muốn đổi tên hoặc icon: sửa `DisplayName` và các `bt:String` trong manifest, thay ảnh trong `assets/`. Mỗi lần sửa manifest thì tăng `Version` (ví dụ 1.0.0.1) rồi import lại.
