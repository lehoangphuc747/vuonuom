# Gộp Sổ Ba mẹ vào Khách hàng — Plan

**Goal:** Bỏ trang `/ba-me` riêng. Mỗi khách hàng có thêm **"Sổ ghi nợ riêng"** (các khoản ngoài đơn hàng: cho nợ thêm / thu hộ / trả nợ). "Ba mẹ" trở thành một khách hàng bình thường.

**Repo:** `D:\Vibe Coding\VuonUom` (git). **App:** `web/` (Astro 7 + Cloudflare D1 + Drizzle). Đọc trước: `web/src/db/schema.ts`, `web/src/lib/calc.ts`, `web/src/lib/queries.ts`, `web/src/pages/ba-me.astro`, `web/src/pages/khach-hang/[id].astro`, `web/src/pages/khach-hang/index.astro`, `web/src/pages/index.astro`.

## Quy tắc nghiệp vụ

- Bảng `family_ledger` **giữ nguyên tên** (tránh đổi API backup), thêm cột `customer_id` (FK → customers).
- Loại dòng giữ nguyên: `lend` = "Ghi nợ thêm (mình chi hộ / cho nợ)", `collect` = "Khách thu hộ mình", `repay` = "Khách trả nợ".
- **Số dư sổ riêng** của khách = Σlend + Σcollect − Σrepay (dùng lại `familyBalance`).
- **Tổng nợ của khách** = nợ đơn hàng (`customerDebt`) + số dư sổ riêng.
- "Thu nợ (FIFO)" chỉ áp vào đơn hàng như cũ; trả nợ sổ riêng ghi bằng dòng `repay`.
- Không xóa được khách nếu còn đơn **hoặc** còn dòng sổ riêng.

## Task 1 — Schema + migration

1. `web/src/db/schema.ts`, bảng `familyLedger`: thêm `customerId: integer('customer_id').references(() => customers.id)` (nullable ở DB, app luôn ghi).
2. `cd web && npx drizzle-kit generate --name ledger_customer`, kiểm tra file SQL chỉ là `ALTER TABLE family_ledger ADD customer_id ...`.
3. `npx drizzle-kit generate --custom --name ledger_to_bame` và ghi nội dung:
```sql
INSERT INTO customers (name, phone, address, note)
SELECT 'Ba mẹ', '', '', 'Chuyển từ Sổ Ba mẹ'
WHERE EXISTS (SELECT 1 FROM family_ledger WHERE customer_id IS NULL)
  AND NOT EXISTS (SELECT 1 FROM customers WHERE name = 'Ba mẹ');
--> statement-breakpoint
UPDATE family_ledger SET customer_id = (SELECT id FROM customers WHERE name = 'Ba mẹ' ORDER BY id LIMIT 1) WHERE customer_id IS NULL;
```
4. `npx wrangler d1 migrations apply vuonuom --local`. Kiểm tra: `SELECT count(*) FROM family_ledger WHERE customer_id IS NULL` = 0.

## Task 2 — calc + test (TDD)

`web/src/lib/calc.ts` thêm:
```ts
export function customerTotalDebt(
  orders: OrderLike[], ledger: { customerId: number | null; kind: 'lend' | 'collect' | 'repay'; amount: number }[], customerId: number,
) {
  return customerDebt(orders, customerId) + familyBalance(ledger.filter((l) => l.customerId === customerId));
}
```
Thêm test vào `calc.test.ts`: đơn đã giao nợ 1.000 của khách 1 + sổ riêng khách 1 (lend 500, repay 200) + dòng của khách 2 (lend 9.999) → `customerTotalDebt(..., 1) === 1300`. `npx vitest run` phải pass.

## Task 3 — queries

`web/src/lib/queries.ts`:
- `customerOptions`: load thêm `family_ledger` (toàn bộ, gom theo customer). `debt` = `customerTotalDebt(...)`. Thêm field `ledger: number` (số dư sổ riêng) vào `CustomerOption`.

## Task 4 — Trang chi tiết khách `khach-hang/[id].astro`

- Card tổng trên cùng: 3 số **Nợ đơn hàng** · **Sổ ghi nợ riêng** · **Tổng còn nợ** (to, màu cam). Form "Thu nợ" giữ nguyên, chỉ áp vào nợ đơn hàng, giới hạn theo nợ đơn hàng.
- Section mới **"Sổ ghi nợ riêng"** (đặt dưới "Lịch sử đơn"): copy form và bảng từ `ba-me.astro` (ngày, loại, danh mục, SL, ĐVT, đơn giá, số tiền = SL×đơn giá nếu để trống, hình thức, ghi chú; nút Xóa có confirm). Ghi `customerId = id`. Dùng `_action` = `ledger-add` / `ledger-delete`. Lấy action bằng `f.getAll('_action').at(-1)` như code hiện tại.
- Nhãn loại: `lend` "Ghi nợ thêm", `collect` "Thu hộ mình", `repay` "Trả nợ" (repay hiện `−` màu xanh như cũ).
- Xóa khách: chặn nếu còn đơn **hoặc** còn dòng sổ riêng (thông báo nêu rõ).

## Task 5 — Danh sách, trang chủ, báo cáo, Ba mẹ cũ

- `khach-hang/index.astro`: cột "Còn nợ" dùng `debt` mới (đã gồm sổ riêng). Nếu `ledger !== 0`, hiện dòng nhỏ dưới tên: "Sổ riêng: x đ".
- `pages/index.astro`: bỏ ô **Sổ Ba mẹ** khỏi lưới chức năng. "Khách còn nợ" = tổng `debt` của mọi khách (load `customerOptions`).
- `pages/bao-cao.astro`: giữ "Khách còn nợ" là nợ đơn hàng, đổi nhãn thành "Khách còn nợ (đơn hàng)", và thêm 1 card "Sổ ghi nợ riêng (tổng)" = Σ `familyBalance` mọi dòng.
- Thay `pages/ba-me.astro` bằng redirect: tìm khách tên `Ba mẹ` → `Astro.redirect('/khach-hang/<id>')`, không có thì `/khach-hang`.
- `layouts/Layout.astro`: bỏ `'/ba-me'` khỏi danh sách đường dẫn của tab Trang chủ.
- `scripts/make_demo.py`: thêm khách `("Ba mẹ", "", "Đơn Dương")`, các dòng `family_ledger` ghi `customer_id = (SELECT id FROM customers WHERE name='Ba mẹ')`. Sinh lại `scripts/demo.sql`, nạp `--local`.
- `scripts/smoke.sh`: bỏ `/ba-me` khỏi `PAGES` (giờ là 302).

## Task 6 — Kiểm tra local

- `npx vitest run` pass, `npm run build` pass.
- Dev server đang chạy ở `http://localhost:4400` (không tự tắt hoặc mở). `BASE=http://localhost:4400 bash scripts/smoke.sh` toàn 200.
- `curl -s -o /dev/null -w "%{http_code} %{redirect_url}" http://localhost:4400/ba-me` → 302 tới `/khach-hang/<id Ba mẹ>`.
- Trang khách "Ba mẹ" hiện đủ 3 số và sổ riêng có dữ liệu demo. Thêm 1 dòng sổ riêng qua form (POST, gửi UTF-8 bằng `--data-urlencode` hoặc fetch), rồi tổng nợ thay đổi đúng.
- Commit (kết thúc message bằng `Co-Authored-By: DeepSeek V4.1 Flash via opencode <noreply@opencode.ai>`).

## Task 7 — Lên production

Chỉ 2 lệnh remote được phép:
```bash
cd web
npx wrangler d1 migrations apply vuonuom --remote
npm run build && npx wrangler deploy
```
Rồi `curl -s -o /dev/null -w "%{http_code}" https://vuonuom.lphc664.workers.dev/` phải là **302** (Access chặn, đúng).

## Cấm

- Không chạy `demo.sql` / `make_demo.py` với `--remote`. Không lệnh remote nào khác ngoài Task 7. Không xóa tài nguyên Cloudflare.
- Không sửa `wrangler.jsonc`, `middleware.ts`, `pages/api/backup.ts`.
- Không đổi expected của test cũ.
- Một lệnh fail 2 lần thì dừng và báo nguyên văn.

## Báo cáo cuối

Task nào xong + hash commit, mọi chỗ lệch plan, output `vitest` và smoke lần cuối, kết quả curl production.
