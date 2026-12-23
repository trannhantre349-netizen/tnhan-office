# TNhan Gỡ Khóa Sửa Office (V2)

Bộ **11 công cụ xử lý tài liệu Office cục bộ 100% trên trình duyệt** — không tải
file lên server, không lưu dữ liệu cá nhân dài hạn. Chạy như PWA offline sau khi
mở lần đầu.

## 11 công cụ

| Tab | Công cụ |
| --- | --- |
| Gỡ khóa &amp; Sheet ẩn | Gỡ `sheetProtection`/`workbookProtection`; mục con **Khôi phục mật khẩu** chỉ kiểm tra danh sách gợi ý do bạn cung cấp |
| Soi dung lượng | Báo cáo cấu trúc zip, phần lớn nhất, liên kết ngoài &amp; Power Query, gỡ external links/connections |
| Trích xuất ảnh | Xuất media gốc `.zip`, không đổi file gốc |
| Xóa Metadata | Gỡ trường metadata đã chọn |
| Nén ảnh | Nén ảnh nhúng khi nhẹ hơn bản gốc |
| Chuyển mã TV | Đổi `VNI-Times`/`TCVN3` ↔ Unicode |
| Sửa lỗi &amp; In ấn | Sửa lỗi phổ biến, in ấn, xóa dữ liệu ẩn Excel |
| Gửi an toàn | Xóa PII/comments/track changes trước khi chia sẻ |
| So sánh (Diff) | So sánh hai file OOXML |
| Gộp &amp; Xuất dữ liệu | Gộp file, xuất CSV/JSON, tách `.docx` theo Heading/ngắt trang |
| Hàng loạt | Xử lý lô file trong `.zip` |

Định dạng hỗ trợ: `.xlsx`, `.xlsm`, `.docx`, `.docm`, `.pptx`, `.pptm`.
Không hỗ trợ `.xls`, `.doc`, `.ppt` (OLE2 cũ).

## Cách dùng

1. Mở `index.html` (hoặc bản deploy tĩnh).
2. Kéo thả / chọn file hoặc `.zip` theo từng công cụ.
3. Xem báo cáo kiểm định rồi tải bản xử lý (`<ten>-<tien-to>.<ext>`).
4. Mở thử bản sao trên Office thật để kiểm chứng trước khi dùng bản chính.
5. Nút **Hướng dẫn** trên thanh công cụ mở sổ tay tổng hợp + bảng chọn nhanh.

## Dùng offline như app

- **Chrome/Edge**: mở site → menu ⋮ → *Cài đặt ứng dụng* (hoặc biểu tượng cài đặt
  trên thanh địa chỉ).
- **Safari iPhone/iPad**: *Chia sẻ → Thêm vào MH chính*.
- Sau khi cache xong, app hoạt động hoàn toàn offline. Khi có bản mới, nhấn
  `Ctrl + Shift + R` (hoặc đóng/mở lại app) để cập nhật.
- Tìm nhanh bằng `Ctrl + K`.

## Hệ sinh thái TNhan

| App | Vai trò |
| --- | --- |
| [TNhan Garden](https://trannhantre349-netizen.github.io/tnhan-garden/) | Nông trại số |
| [TNhan PDF](https://trannhantre349-netizen.github.io/tnhan-pdf/) | 17 công cụ PDF |
| [TNhan Rescue](https://trannhantre349-netizen.github.io/tnhan-rescue/) | Sổ tay cứu hộ & lệnh IT |
| [TNhan Lịch](https://trannhantre349-netizen.github.io/tnhan-lich/) | Lịch & sự kiện |

## Cấu trúc

```
index.html                 khung giao diện + CSP
css/style.css              giao diện sáng/tối, desktop + mobile
js/theme-init.js           đặt theme trước khi vẽ
js/office-*.js             các module xử lý OOXML thuần ZIP/XML
js/app.js                  UI: tab, kéo thả, tải file, toast, dialog hướng dẫn
manifest.webmanifest       khai báo PWA
service-worker.js          cache offline, CACHE = "tnhan-office-v20"
icons/icon.svg             icon SVG nội bộ
vendor/jszip.min.js        JSZip v3.10.2 (MIT hoặc GPLv3)
tests/                     check tĩnh + test CDP headless
```

## Kỹ thuật

- Zero-CDN, offline-first, Vanilla HTML/CSS/JS; CSP chặt qua `<meta>`
  (`connect-src 'self'`).
- Không `innerHTML`, `eval`, `new Function`, inline `style=""`, `on*=`.
- Gỡ khóa bằng cách **cắt thẻ trên chuỗi XML gốc** (không `XMLSerializer` ghi đè)
  để giữ nguyên namespace và định dạng.
- Sau khi sửa, mỗi entry XML được kiểm tra `parsererror` bằng `DOMParser` trước
  khi ghi lại vào ZIP.
- Mọi đường dẫn tương đối (`./`) nên deploy được ở subpath GitHub Pages
  `/tnhan-office/`.

## Thư viện

`vendor/jszip.min.js` — JSZip v3.10.2 (dual license MIT/GPLv3). Header license
giữ nguyên trong file; không kèm `node_modules`.
