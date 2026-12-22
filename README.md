# PDF sang Word

Công cụ Windows (tkinter) chuyển PDF sang DOCX, xử lý được **PDF có text**, **PDF scan ảnh** và **file lẫn cả hai loại trang**. Trang scan dùng Tesseract OCR tiếng Việt; trang có text lấy đúng tọa độ, font và bảng từ PDF.

## Tính năng

- Nhận diện **từng trang**: trang ít chữ / có text layer rác (font VNI, TCVN3, `cid:`) tự chuyển sang OCR.
- Hai chế độ xuất:
  - **Sát bản gốc**: mỗi dòng neo đúng vị trí trên trang, giữ bố cục, ảnh và dấu mộc.
  - **Dễ chỉnh sửa**: gộp dòng thành đoạn văn thường, dễ sửa trong Word.
- Nhận bảng, gộp ô, đọc lại từng ô bằng OCR; giữ tiếng Việt có dấu (chuẩn hóa NFC).
- **Tự kiểm tra cập nhật khi mở ứng dụng**: có bản mới trên GitHub Releases thì hỏi người dùng, tải bộ cài và cập nhật tại chỗ.
- **Hỏi mở kết quả sau khi chuyển xong**: một file thì mở ngay bằng Word, nhiều file thì mở thư mục chứa các file DOCX.
- Bản cài đặt cố định cấu hình: Dễ chỉnh sửa • Tesseract • 300 DPI • Tiếng Việt (giữ dấu).

## Yêu cầu

- Windows 10/11.
- Python 3.15 (khi chạy từ mã nguồn) và Tesseract 5.4 có `vie.traineddata` — bản cài đã đóng gói sẵn Tesseract.
- Đóng gói: PyInstaller + [Inno Setup 6](https://jrsoftware.org/isinfo.php).

## Chạy từ mã nguồn

```powershell
& 'C:\Python315\python.exe' -m pip install -r requirements.txt
& 'C:\Python315\python.exe' 'pdf_to_word_gui.py'
```

Khi chạy từ mã nguồn, tính năng tự cập nhật **không chạy** (chỉ bản cài mới tự cập nhật). Có thể tắt kiểm tra bằng `--no-update-check` hoặc biến môi trường `PDF2WORD_NO_UPDATE=1`.

## Tự cập nhật hoạt động thế nào

1. Khi mở bản cài, app gọi GitHub API `releases/latest` của repo này.
2. So sánh `tag_name` với `APP_VERSION` trong `version.py`.
3. Nếu mới hơn, hiện hộp thoại xác nhận.
4. Đồng ý → tải file `.exe` trong release về thư mục tạm, chạy bộ cài ở chế độ `/SILENT /CLOSEAPPLICATIONS`, app tự đóng để thay file; mục `[Run]` của bộ cài tự mở lại app sau khi cài xong.

Repo phải **public** để tải release không cần token. File cài đặt phải là asset `.exe` (ưu tiên tên có chữ `setup`) trong release mới nhất.

## Build bộ cài

```powershell
& 'C:\Python315\python.exe' 'build_setup.py'
```

Kết quả: `Installer\PDF_sang_Word_setup.exe` (~130 MB). Script tự đồng bộ phiên bản từ `version.py` sang `build/version_info.txt` và `setup.iss`.

## Phát hành phiên bản mới

```powershell
# 1. Sửa APP_VERSION trong version.py, ví dụ 1.1.1
# 2. Build lại
& 'C:\Python315\python.exe' 'build_setup.py'

# 3. Commit & push
git add .
git commit -m "v1.1.1"
git push

# 4. Tạo release và tải bộ cài lên (tag phải khớp APP_VERSION)
gh release create v1.1.1 "Installer\PDF_sang_Word_setup.exe" `
  --title "v1.1.1" --notes "Mô tả thay đổi"
```

Sau khi release được tạo, các máy đang dùng bản cũ sẽ thấy thông báo cập nhật ở lần mở tiếp theo.

## Cấu trúc chính

| File | Vai trò |
| --- | --- |
| `pdf_to_word_gui.py` | GUI, nhận diện trang, điều phối chuyển đổi, tự cập nhật |
| `layout_ocr.py` | Dựng DOCX từ bounding box, OCR bảng, kiểm tra kết quả |
| `flow_layout.py` | Bố cục chế độ Dễ chỉnh sửa |
| `docx_chuan.py` | Hậu xử lý DOCX thành văn bản thường |
| `updater.py` | Kiểm tra / tải bản cập nhật từ GitHub Releases |
| `version.py` | Nguồn phiên bản duy nhất |
| `build_setup.py`, `setup.iss`, `pdf_to_word.spec` | Đóng gói bộ cài |
| `AGENTS.md` | Ghi chú kỹ thuật chi tiết cho người phát triển |

## Tác giả

© 2026 Khanhnq • Máy tính gia khang • SDT 0362102648
