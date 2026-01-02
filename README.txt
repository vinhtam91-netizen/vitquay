# VitQuay Order UI (Web)

Một web UI đơn giản để nhập đơn trên Android/Web và tự động ghi vào file Excel `Nhat_ky_ban_hang_Vit_quay.xlsx` (sheet DON_HANG).

## Chạy tại máy tính (local)
1) Cài Python 3.10+
2) Mở Terminal tại thư mục này
3) Cài thư viện:
   pip install -r requirements.txt
4) Chạy server:
   uvicorn app:app --host 0.0.0.0 --port 8000
5) Mở trình duyệt:
   http://localhost:8000

Nếu muốn nhập từ điện thoại:
- Điện thoại và máy tính phải cùng Wi‑Fi
- Tìm IP máy tính (vd 192.168.1.20), rồi mở:
  http://192.168.1.20:8000

## Lấy file Excel đã cập nhật
- Bấm nút "Tải Excel hiện tại" hoặc mở:
  http://<host>:8000/download

## Lưu ý khi deploy online
- File Excel đang nằm trên server. Mỗi lần lưu đơn sẽ ghi trực tiếp vào file.
- Với 15 đơn/ngày thì ổn. Nếu nhiều người cùng nhập có thể cần DB + export thay vì ghi trực tiếp file.
