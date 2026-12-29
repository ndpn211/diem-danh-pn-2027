# Điểm Danh PN 2027 (Multi-Workspace · Chuẩn DA02)

Web app quản lý & điểm danh phòng nhóm năm **2027** theo kiến trúc **Đa phòng nhóm (Multi-workspace)**, giữ nguyên giao diện gọn gàng chuẩn GitHub của **Điểm Danh PN** và tích hợp đầy đủ chuẩn nghiệp vụ **`DA02_PN16_TAN_PHU_2027.xlsx` (V1.33)**.

## 1. Kiến trúc Đa phòng nhóm (Khu vực TÂY)

| Mã PN | Tên Phòng nhóm | Tiền tố mã | URL slug |
| --- | --- | --- | --- |
| **PN16** | **Tân Phú** *(mẫu gốc)* | `PNP-` | `?ws=PNTanPhu` |
| **PN02** | **Phú Thạnh** | `PNPT-` | `?ws=PNPhuThanh` |
| **PN03** | **Tân Vĩnh Lộc** | `PNTVL-` | `?ws=PNTanVinhLoc` |

- Hỗ trợ Admin **tạo thêm phòng nhóm mới** trực tiếp trong mục **DA02 2027 → Đa phòng nhóm**.
- Mọi dữ liệu (thành viên, điểm danh, báp-têm, mục tiêu, tổ nhỏ, biến động, sự kiện) đều tách riêng theo từng phòng nhóm.

## 2. Tính năng DA02 2027 mới

- **Lịch 52 tuần chuẩn Thứ 2 – Chủ nhật** (`src/utils/calendar2027.ts`): tháng/năm tính theo **Chủ nhật**, `WEEK_KEY` dạng `2027-01-W1` (`28/12/2026 - 03/01/2027`).
- **Tách riêng Đi tư gia (`ĐI TG`) & Được tư gia (`ĐƯỢC TG`)** (`src/utils/da02Attendance.ts`): quy tắc ưu tiên tự động — nếu cả 2 được chọn trong cùng tuần thì chỉ tính **`ĐI TG`**, không cộng trùng.
- **Mã định danh tự tăng & Tổ nhỏ** (`src/types/da02.ts`, `src/services/da02Store.ts`): `PNP-0001`, `PNPT-0001`, `PNTVL-0001`..., quản lý `ĐẶT TÊN TỔ NHỎ`.
- **Biến động DS & Chuyển phòng nhóm**: ghi nhận Tăng (*Báp-têm vào DS, Ngoài HT/chuyển HT đến, Chuyển PN đến*) và Giảm (*Qua đời, Rời HT/chuyển HT đi, Chuyển PN đi*). Khi Admin duyệt **`Chuyển PN đi`**, hệ thống tự động đồng bộ bản ghi **`Chuyển PN đến`** sang phòng nhóm đích.
- **Thống kê 2027**: tách cột **Số đủ tuần (chính thức)** và **Số tạm tính**, kèm checkbox **Xác nhận Nhóm TX (NTX)** theo từng tháng.
- **Tổng tháng, Đối chiếu DS đầu năm (31/12/2026) & Lịch Sự kiện 2027**.
- **Nhập / Xuất Excel (`exceljs`)** (`src/utils/da02Excel.ts`): xuất nhiều sheet chuẩn DA02 (`KHOI_TAO_PN_2027`, `ĐẶT TÊN TỔ NHỎ`, `TẠO MÃ ĐỊNH DANH`, `DS_EXPORT_2027`, `EXPORT_MASTER_2027`, `BC TUẦN TEST 2027`, `BC THÁNG TEST 2027`, `KHAI BÁO BIẾN ĐỘNG`, `SỰ KIỆN 2027`) và nhập trực tiếp file `DA02_PN16_TAN_PHU_2027.xlsx`.
- **Đồng bộ 1 chiều App → Google Sheet khóa cứng** ([`google-apps-script/SyncToSheet.gs`](./google-apps-script/SyncToSheet.gs)): bảo vệ tuyệt đối ô công thức, khóa Sheet ở chế độ Chỉ xem (Viewer) và tự động đẩy điểm danh tuần, tổng tuần, biến động, sự kiện về Google Sheet riêng của từng phòng nhóm. Xem [`HUONG_DAN_DONG_BO_SHEET.md`](./google-apps-script/HUONG_DAN_DONG_BO_SHEET.md).

## 3. Chạy & Build

```bash
npm install
npm run dev
npx tsc --noEmit && npm run build
```
