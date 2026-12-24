TikTok LIVE Product Set - Microsoft Edge

1. Cài Python 3.11+ và các thư viện:
   pip install -r requirements.txt

2. Đặt URL sản phẩm trong products.xlsx, mỗi dòng một URL. Chương trình tự bỏ
   trùng và bỏ qua URL lỗi để tiếp tục với URL kế tiếp.

3. Chạy thử tối đa 3 URL (chế độ mặc định và an toàn):
   python main.py --set-name "TÊN PRODUCT SET"

   Có thể chỉ định số URL thử:
   python main.py --set-name "TÊN PRODUCT SET" --limit 3

4. Chương trình mở đúng Microsoft Edge bằng msedge.exe và dùng hồ sơ riêng tại
   edge_profile. Nếu TikTok yêu cầu đăng nhập hoặc chọn bộ sản phẩm, mở đúng trang
   chỉnh sửa có bộ đếm N/100 rồi nhấn Enter trong Terminal.

5. Chỉ sau khi đã kiểm tra báo cáo của lần chạy thử và xác nhận chạy toàn bộ:
   python main.py --set-name "TÊN PRODUCT SET" --all

Tệp đầu ra:
- results.csv: nhật ký bất biến, ghi ngay sau từng URL.
- progress.json: checkpoint hiện tại để tiếp tục sau khi dừng/lỗi.
- report.csv: trạng thái mới nhất của toàn bộ URL (SUCCESS/FAILED/PENDING).

Lưu ý:
- URL đã SUCCESS sẽ không được thêm lại ở các lần chạy sau.
- URL FAILED cũng được bỏ qua khi tiếp tục; dùng --retry-failed nếu chủ động muốn thử lại.
- Nếu đã bấm thêm nhưng không xác nhận được bộ đếm tăng, chương trình ghi FAILED
  và không tự bấm lại trong cùng lần chạy để tránh sản phẩm trùng.
- Không chạy song song nhiều phiên trên cùng thư mục edge_profile.
- Không tự động vượt giới hạn 100 sản phẩm trong một Product Set.
