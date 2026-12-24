# TikTok LIVE Bulk Add Products

Ứng dụng Windows 64-bit dùng Microsoft Edge để thêm URL sản phẩm từ Excel vào bộ TikTok LIVE. Xem [hướng dẫn nhân viên](Huong-dan.txt) và [cách chạy dòng lệnh](README.txt).

## Phát triển trên Windows

Python 3.11, PowerShell và Microsoft Edge.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\.venv\Scripts\python.exe desktop.py
```

## Đóng gói

Kiểm tra VERSION và REPOSITORY trong updater.py rồi chạy ` .\release.ps1`. File thực thi nằm trong `dist\vX.Y.Z\TikTokLIVE.exe`.

Kho mã nguồn này là riêng tư. Chức năng kiểm tra bản mới hiện dùng API công khai của GitHub. Để nhân viên tải không cần đăng nhập, cấu hình REPOSITORY trỏ tới kho phát hành công khai riêng trước khi đóng gói. Tạo bản phát hành chính thức với tag vX.Y.Z khớp VERSION và đính kèm TikTokLIVE.exe.

Chỉ chia sẻ bản đóng gói và mẫu Excel trống. Phiên đăng nhập, danh sách sản phẩm, tiến độ và báo cáo là dữ liệu cục bộ.
