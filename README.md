# WindowsTrashRemover

Công cụ PowerShell dọn dẹp file tạm, cache trình duyệt, cache ứng dụng, crashpad, log hệ thống và các file rác an toàn trên Windows.

## Cấu trúc thư mục

- `Auto/` — Chế độ tự động dọn 9 mục an toàn & nhanh (`Run-Me.cmd`, `Clean-WindowsCache.ps1`).
- `Manual/` — Chế độ thủ công có menu chi tiết cho từng danh mục (`Run-Me.cmd`, `Clean-WindowsCache.ps1`).

## Cách sử dụng

1. Mở thư mục `Auto` hoặc `Manual`.
2. Chạy file `Run-Me.cmd` (script sẽ tự động yêu cầu quyền Administrator và mở bằng Windows Terminal nếu có).
3. Nếu muốn bỏ qua bước kiểm tra cập nhật khi chạy, truyền thêm tham số `-SkipUpdateCheck`:
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Clean-WindowsCache.ps1" -SkipUpdateCheck
   ```

## Cơ chế tự động kiểm tra & cập nhật (GitHub Releases)

Khi khởi chạy, script sẽ gọi GitHub API (`releases/latest`) của repository `Hieu-NM17/WindowsTrashRemover` để so sánh `$ScriptVersion` hiện tại với tag mới nhất:

- **Auto Mode**: Tự động tải bản mới nhất, kiểm tra tính hợp lệ (kích thước & cú pháp PowerShell), ghi đè file hiện tại và tự khởi chạy lại bản mới.
- **Manual Mode**: Thông báo phiên bản mới và hỏi xác nhận (`Y/N`) trước khi tải và cập nhật.
- Nếu máy không có mạng hoặc không kết nối được GitHub, script tự động bỏ qua và tiếp tục chạy bình thường.

## Cách phát hành phiên bản mới

Để các máy đang dùng tự nhận và tải bản cập nhật mới:

1. Cập nhật biến `$ScriptVersion` ở đầu file `Auto/Clean-WindowsCache.ps1` và `Manual/Clean-WindowsCache.ps1` (ví dụ: `"1.0.1"`).
2. Commit và push lên GitHub:
   ```powershell
   git add .
   git commit -m "Release v1.0.1"
   git push origin main
   ```
3. Tạo GitHub Release mới với tag tương ứng (ví dụ `v1.0.1`):
   ```powershell
   gh release create v1.0.1 --title "v1.0.1" --notes "Mo ta thay doi..."
   ```
