# TNhan Gỡ Khóa Sửa Office (V1)

Công cụ web PWA chạy **cục bộ 100% trong RAM** trên trình duyệt: gỡ **khóa chỉnh sửa**
(*edit protection*) cho tài liệu OOXML.

## Phạm vi

| Hỗ trợ | Không hỗ trợ |
| --- | --- |
| `.xlsx`, `.xlsm` — gỡ `sheetProtection`, `workbookProtection`, `fileSharing` | File đặt **mật khẩu mở file (AES)** |
| `.docx`, `.docm` — gỡ `w:documentProtection` (Restrict Editing), `w:writeProtection`, `w:readOnlyRecommended` | Định dạng cũ `.xls`, `.doc` (OLE2) |

File gửi vào là file bạn có quyền quản lý. Công cụ **không phá mật khẩu mở file** và
không đọc/ghi dữ liệu ô, công thức, `sharedStrings`, media hay macro.

## Cách dùng

1. Mở `index.html` (hoặc bản deploy tĩnh).
2. Kéo thả / chọn 1 file `.xlsx`, `.xlsm`, `.docx`, `.docm`.
3. Xem danh sách khóa tìm thấy, bỏ chọn khóa muốn giữ.
4. Bấm **Gỡ khóa đã chọn & tải file** → nhận `<ten-goc>-mo-khoa.<ext>`.
5. Bấm **Làm mới** để xoá toàn bộ buffer và danh sách trong RAM.

## Cấu trúc

```
index.html                 khung giao diện + CSP
css/style.css              giao diện sáng/tối, desktop + mobile
js/theme-init.js           đặt theme trước khi vẽ
js/office-unlock.js        module thuần ZIP/XML (test được bằng Node)
js/app.js                  UI: kéo thả, checkbox, tải file, toast, làm mới
manifest.webmanifest       khai báo PWA
service-worker.js          cache offline, CACHE = "tnhan-office-v1"
icons/icon.svg             icon SVG nội bộ
vendor/jszip.min.js        JSZip v3.10.2 (MIT hoặc GPLv3)
```

## Kỹ thuật

- Zero-CDN, offline-first, Vanilla HTML/CSS/JS.
- CSP chặt qua `<meta>`: không `innerHTML`, không `eval`, không inline `style=""`, không `on*=`.
- Gỡ khóa bằng cách **cắt thẻ trên chuỗi XML gốc** (không `XMLSerializer` ghi đè) để giữ nguyên
  namespace và định dạng của Excel.
- `sheetProtection` chỉ bị gỡ **ngoài** khối `<sheetData>`, nên dữ liệu ô chuỗi literal vẫn nguyên vẹn.
- Sau khi sửa, mỗi entry XML được kiểm tra `parsererror` bằng `DOMParser` trước khi ghi lại vào ZIP.
- Mọi đường dẫn tương đối (`./`) nên deploy được ở subpath GitHub Pages `/tnhan-office/`.

## Thư viện

`jszip.min.js` lấy từ `D:\Code\tnhan-pdf\vendor\jszip.min.js` (JSZip v3.10.2, dual license MIT/GPLv3).
Header license được giữ nguyên trong file. Thư mục `vendor/` không kèm `node_modules`.
