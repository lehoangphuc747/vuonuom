# Vườn Ươm Web — Thiết kế

Ngày: 2026-10-16 · Thay thế `Phieu-giao-hang-v22/v23.xlsm` (VBA) bằng web app.

## 1. Mục tiêu & phạm vi

- Một người dùng (chủ Hồng Phúc Farm), dùng trên nhiều thiết bị (điện thoại, máy tính), online.
- Giữ đủ chức năng bản VBA: phiếu giao hàng, hóa đơn, đặt trước, tồn kho, nhân công, đơn vị, vật tư, khoản chi, sổ Ba mẹ, báo cáo, in phiếu.
- **Làm lại logic công nợ / tồn kho / doanh thu** cho đúng (bản VBA tính sai — xem §4).
- Ngoài phạm vi: nhiều người dùng / phân quyền, offline, app native, hóa đơn điện tử.

## 2. Kiến trúc

| Thành phần | Lựa chọn |
|---|---|
| Framework | Astro 7 (bản mới nhất), `output: 'server'`, adapter `@astrojs/cloudflare` → chạy trên Cloudflare Workers (free) |
| Database | Cloudflare D1 (SQLite), truy cập qua Drizzle ORM; migrations bằng `drizzle-kit` + `wrangler d1 migrations` |
| UI | Trang Astro render server + HTML form thường; form nhiều dòng (phiếu giao, đặt trước) dùng `<script>` JS thường, không framework |
| CSS | Tailwind v4, mobile-first (tự co theo màn hình) |
| Validate | `zod` ở mọi API/form action |
| Đăng nhập | Cloudflare Access (Zero Trust free, OTP qua email) chắn toàn bộ domain. App không tự làm login. |
| Test | Vitest cho các hàm tính toán thuần (`src/lib/calc.ts`) |

Thư mục: `web/` trong repo này.

```
web/
  src/
    db/schema.ts        # Drizzle schema (nguồn sự thật của bảng)
    lib/calc.ts         # Hàm thuần: tổng tiền, còn nợ, tồn kho, báo cáo
    lib/calc.test.ts
    lib/lunar.ts        # Đổi dương → âm lịch (port từ VBA frmGiaoHang)
    lib/format.ts       # Định dạng tiền VNĐ, ngày dd/mm/yyyy
    pages/...           # Mỗi trang + API action đi kèm
    components/...      # OrderForm.tsx (Preact), Table, Money...
  migrations/
  wrangler.jsonc
```

Luồng: Trình duyệt → Cloudflare Access → Worker (Astro) → D1. Không có server riêng.

## 3. Dữ liệu

Quy ước: tiền = số nguyên VNĐ; ngày = text `YYYY-MM-DD`; mọi bảng có `id` (integer), `created_at`, `updated_at`. Số lượng là số thực (cho phép 0.5).

### Danh mục
- **`varieties`** (loại giống): `name` (unique), `unit` (ĐVT, mặc định "Thiên"), `default_price`, `active`.
- **`customers`**: `name`, `phone`, `address`, `note`. Tên không bắt buộc unique (có thể trùng tên), chọn khách theo `id`.

### Bán hàng
- **`orders`** — một bảng cho cả đặt trước và đã giao:
  - `status`: `preorder` | `delivered` | `cancelled`
  - `customer_id` (null = khách lẻ), `ship_name`, `ship_phone`, `ship_address` (chụp lại lúc tạo đơn, khách đổi SĐT sau không làm sai phiếu cũ)
  - `order_date` (ngày đặt), `delivery_date` (ngày giao / dự kiến giao)
  - `discount` (số tiền giảm, VNĐ) — UI cho nhập % hoặc số tiền, luôn lưu số tiền
  - `delivery_method`: `ship` | `pickup`; `note`
  - `cancelled_at`, `cancel_reason`
- **`order_items`**: `order_id`, `variety_id`, `qty`, `unit`, `price`. Thành tiền = `qty × price` (không lưu).
- **`payments`**: `order_id`, `date`, `amount` (>0), `method` (`cash` | `transfer`), `note`. Tiền cọc đặt trước = payment đầu tiên của đơn. Không giới hạn số lần.

### Kho
- **`stock_moves`**: `date`, `variety_id`, `qty` (dương = vào, âm = ra), `kind`: `import` (nhập/mua giống) | `propagate` (cắm/giâm thêm) | `adjust` (kiểm kê, hư hao), `note`.
  - Bán hàng **không** ghi vào đây — lượng bán tính từ `order_items` của đơn `delivered`.

### Chi phí
- **`expenses`** — gom Vật tư, Nhân công, Đơn vị, Khoản chi vào một bảng:
  - `category`: `supply` (vật tư) | `labor` (nhân công) | `contractor` (đơn vị khoán) | `other` (khoản chi khác)
  - `date`, `item` (tên/hạng mục), `qty`, `unit`, `price`, `total` (= qty×price nếu có qty, hoặc nhập thẳng), `vendor` (người bán / người làm, tùy chọn), `note`
- **`expense_payments`**: `expense_id`, `date`, `amount`, `note` — trả dần cho người bán / nhân công. Còn nợ = `total − Σ trả`.

### Cấu hình
- **`settings`** (key/value): tên farm, SĐT, địa chỉ, ngân hàng, mã ngân hàng VietQR, STK, chủ TK, lời cảm ơn. QR trên phiếu sinh từ `img.vietqr.io` kèm số tiền còn lại.

### Sổ Ba mẹ
- **`family_ledger`**: `date`, `kind`: `lend` (mình chi hộ / ba mẹ nợ thêm) | `collect` (ba mẹ thu hộ khoản của mình) | `repay` (ba mẹ trả), `item`, `qty`, `unit`, `price`, `amount`, `method`, `note`.
  - Số dư ba mẹ còn nợ = Σ`lend` + Σ`collect` − Σ`repay` (giữ đúng công thức sheet "Ba mẹ" cũ: V+W−X).

## 4. Logic tính toán (làm lại — tất cả trong `lib/calc.ts`, có test)

| Con số | Công thức | Bản VBA sai ở đâu |
|---|---|---|
| Tổng tiền hàng của đơn | Σ(qty × price) | — |
| Phải trả | Tổng tiền hàng − discount | — |
| Đã trả | Σ payments của đơn | VBA chỉ có 3 cột |
| Còn nợ của đơn | Phải trả − Đã trả | — |
| **Công nợ khách** | Σ Còn nợ các đơn `delivered` của khách | VBA cộng cột "Còn lại" theo tên, không cập nhật khi trả thêm |
| Tồn kho (theo loại giống) | Σ stock_moves.qty − Σ qty bán (đơn `delivered`) | VBA cộng nhầm cột "Thành tiền" nhân công vào số cây; tính cả đơn hủy |
| Có thể bán | Tồn kho − Σ qty đơn `preorder` | — |
| Doanh số kỳ | Σ Phải trả các đơn `delivered` có `delivery_date` trong kỳ | — |
| **Thực thu kỳ** | Σ payments có `date` trong kỳ | VBA cộng "Tổng tiền" + "TT lần 1" + "TT lần 2" → cộng trùng |
| Chi phí kỳ | Σ expenses.total có `date` trong kỳ, tách theo category | VBA lấy cột Đơn giá nhân công thay vì Thành tiền |
| Nợ phải trả (người bán/nhân công) | Σ(total − Σ expense_payments) | — |
| Lợi nhuận kỳ | Doanh số kỳ − Chi phí kỳ | VBA dùng doanh thu đã cộng trùng |

## 5. Quy tắc nghiệp vụ

1. **Khách lẻ** (không chọn khách): phải trả đủ 100% khi giao — giữ quy tắc VBA.
2. Chọn khách cũ → tự điền SĐT, địa chỉ, hiện **công nợ hiện tại**, gợi ý % giảm giá của đơn gần nhất.
3. **Thu nợ khách**: nhập một số tiền cho khách → tự chia vào các đơn còn nợ, đơn cũ nhất trước (FIFO), tạo các `payments` tương ứng. Vẫn có thể ghi trả cho từng đơn cụ thể.
4. Không cho trả vượt số còn nợ của đơn (báo lỗi, đề nghị ghi phần dư vào đơn khác).
5. **Đặt trước → Giao**: mở đơn `preorder`, sửa món nếu cần, bấm "Giao hàng" → `status = delivered`, `delivery_date = hôm nay` (sửa được). Tiền cọc giữ nguyên là payment.
6. Giao vượt tồn kho: **cảnh báo, không chặn** (số liệu kho có thể chưa nhập kịp).
7. **Hủy đơn**: chỉ khi đơn chưa có payment; có payment thì phải xóa payment trước (tránh mất dấu tiền). Hủy = đổi status, không xóa; khôi phục được.
8. Sửa đơn đã giao: cho sửa mọi trường; `updated_at` ghi lại.
9. Xóa thật chỉ áp dụng cho payment, stock_move, expense, ledger entry (bấm xác nhận).

## 6. Trang

| Đường dẫn | Chức năng | Thay form VBA |
|---|---|---|
| `/` | Tồn kho (có thể bán), tổng khách nợ, đơn đặt trước 7 ngày tới, nút tắt | frmMenuChinh, frmMenuKhac |
| `/giao-hang/moi` | Tạo phiếu (giao ngay), ngày âm lịch, thêm nhiều món | frmGiaoHang |
| `/dat-truoc`, `/dat-truoc/moi` | Danh sách đơn đặt trước (sắp theo ngày giao), tạo, sửa, "Giao hàng" | frmDatTruoc, frmTraCuuDatTruoc, frmMenuXuLyDatTruoc |
| `/hoa-don` | Tra cứu đơn: lọc khách / ngày / trạng thái / còn nợ | UserForm1, frmMenuSearch, frmMenuXuLy |
| `/hoa-don/[id]` | Chi tiết, sửa, thêm/xóa payment, hủy/khôi phục | frmSuahoadon |
| `/hoa-don/[id]/in` | Phiếu giao hàng in A5 (mẫu như sheet "Phieu Giao Hang": tên farm, bảng món, tổng/cọc/còn lại, chữ ký, QR + STK Vietcombank, footer). In hoặc "Lưu PDF" của trình duyệt | sheet Phieu Giao Hang + ExportAsFixedFormat |
| `/khach-hang`, `/khach-hang/[id]` | Danh sách + công nợ từng khách, lịch sử đơn, nút "Thu nợ" | (mới) |
| `/ton-kho` | Tồn theo loại giống, lịch sử stock_moves, nhập/cắm thêm/kiểm kê, xuất CSV | frmChinhSuaTonKho |
| `/chi-phi?loai=supply\|labor\|contractor\|other` | Một trang, 4 tab: Vật tư / Nhân công / Đơn vị / Khoản chi; thêm, sửa, trả dần | frmVatTu, frmNhanCong, frmNhapNhanCong, frmChonNhanCong, frmDonVi, frmNhapDonVi |
| `/ba-me` | Sổ Ba mẹ: 3 loại dòng, số dư | (mới) |
| `/bao-cao` | Chọn kỳ (tháng / năm / tùy chọn): các con số §4, biểu đồ tròn chi phí theo loại, biểu đồ cột doanh số theo tháng | frmThongKeBaoCao |
| `/cai-dat` | Loại giống (tên, ĐVT, giá mặc định), thông tin in phiếu (tên farm, SĐT, địa chỉ, ngân hàng, STK, chủ TK, ảnh QR) | (cấu hình cứng trong sheet) |

Bỏ: frmDangNhap, frmQuanLyDangNhap (Cloudflare Access thay), frmCalendar (dùng `<input type="date">`), frmLuaChonLuu, cơ chế auto-save/backup file (D1 tự lưu; backup bằng D1 Time Travel 30 ngày sẵn có).

Biểu đồ: Chart.js qua CDN chỉ trên `/bao-cao`.

## 7. Dữ liệu cũ

File xlsm gần như chưa có dữ liệu thật. Chỉ chuyển sheet **"Vật tư"** (≈36 dòng) → `expenses(category=supply)` + `expense_payments` (cột "Đã thanh toán"), bằng một script Python một lần sinh file SQL rồi `wrangler d1 execute`. Không viết importer tổng quát.

## 8. Lỗi & an toàn

- Mọi form validate bằng zod ở server; lỗi hiện ngay cạnh ô nhập, không mất dữ liệu đã gõ.
- Ghi đơn + món + payment trong một `db.batch()` (D1 chạy như transaction) → không có đơn nửa vời.
- Cloudflare Access chắn mọi request; Worker kiểm tra thêm header `Cf-Access-Authenticated-User-Email` khớp email chủ (biến môi trường) để chống truy cập thẳng `*.workers.dev`.
- Tắt route `*.workers.dev` công khai, chỉ dùng domain qua Access.

## 9. Kiểm thử

- `calc.test.ts`: tổng đơn, giảm giá, còn nợ, FIFO thu nợ, tồn kho (bỏ đơn hủy, trừ đơn đã giao, có thể bán trừ đặt trước), báo cáo kỳ (không cộng trùng), số dư Ba mẹ.
- `lunar.test.ts`: vài ngày đối chiếu lịch âm (Tết 2026 = 17/02/2026).
- Thử tay trên `wrangler dev` (D1 local) trước khi deploy: tạo đơn → in → thu nợ → hủy.

## 10. Thứ tự làm

1. Khung project, schema, migration, deploy rỗng + Cloudflare Access.
2. `calc.ts` + test.
3. Cài đặt (loại giống, thông tin in) + Khách hàng.
4. Giao hàng / Đặt trước / Hóa đơn / In phiếu.
5. Tồn kho.
6. Chi phí (4 tab) + Ba mẹ.
7. Báo cáo + trang chủ.
8. Chuyển dữ liệu Vật tư.
