# Hướng dẫn gắn `SyncToSheet.gs` (Đồng bộ 1 chiều App → Google Sheet khóa cứng)

Thời gian thiết lập: khoảng **2 phút** cho mỗi phòng nhóm (`PN16 Tân Phú`, `PN02 Phú Thạnh`, `PN03 Tân Vĩnh Lộc`).

## Bước 1: Mở Apps Script trong Google Sheet
1. Mở file Google Sheet của phòng nhóm (ví dụ `DA02_PN16_TAN_PHU_2027`).
2. Vào menu **Tiện ích mở rộng (Extensions) → Apps Script**.
3. Xóa nội dung mẫu trong `Code.gs` và dán toàn bộ nội dung file [`SyncToSheet.gs`](./SyncToSheet.gs).

## Bước 2: Đặt mã bảo mật `SYNC_SECRET`
- Đổi giá trị `DEFAULT_SYNC_SECRET` thành mã riêng của bạn (ví dụ: `TANPHU_2027_SECRET_ABC`).
- *(Khuyên dùng)* Vào **Cài đặt dự án (Project Settings) → Thuộc tính tập lệnh (Script Properties)** và thêm:
  - **Thuộc tính**: `SYNC_SECRET`
  - **Giá trị**: *(mã bí mật bạn tự chọn)*

## Bước 3: Triển khai Web App URL
1. Bấm **Triển khai (Deploy) → Tùy chọn triển khai mới (New deployment)**.
2. Chọn loại: **Ứng dụng web (Web app)**.
3. Cấu hình:
   - **Thực thi dưới dạng (Execute as)**: `Tôi (Me)`
   - **Ai có quyền truy cập (Who has access)**: `Bất kỳ ai (Anyone)`
4. Bấm **Triển khai (Deploy)** và cấp quyền nếu Google hỏi.
5. Copy **URL ứng dụng web** (có dạng `https://script.google.com/macros/s/.../exec`).

## Bước 4: Dán vào App Điểm Danh PN 2027
1. Mở Web App → bấm nút **`PN16 · 2027`** ở thanh Header → chọn tab **`Đồng bộ Sheet`**.
2. Dán **Web App URL** và **`SYNC_SECRET`**.
3. Bấm **`Kiểm tra kết nối`** → thấy báo xanh là hoàn tất!
4. Sau đó bạn có thể khóa toàn bộ quyền chỉnh sửa trên Google Sheet (để mọi người ở chế độ **Viewer / Chỉ xem**). Mọi dữ liệu điểm danh từ App sẽ tự động chảy về các tab **`APP_SYNC_DIEM_DANH`**, **`APP_SYNC_TONG_TUAN`**, **`APP_SYNC_BIEN_DONG`**, **`APP_SYNC_SU_KIEN`** mà không bao giờ làm hỏng ô công thức.
