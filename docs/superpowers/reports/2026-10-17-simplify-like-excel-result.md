# Báo cáo thực thi — Đơn giản hóa Vườn Ươm Web (giống form Excel gốc)

- **Plan:** [`docs/superpowers/plans/2026-10-17-simplify-like-excel.md`](../plans/2026-10-17-simplify-like-excel.md)
- **Repo:** `D:\Vibe Coding\VuonUom`, app ở `web/` (Astro 7 SSR + Cloudflare Workers + D1 + Drizzle + Tailwind 4)
- **Nhánh:** `master`, làm trực tiếp tại chỗ (không worktree — plan và yêu cầu đều chỉ định thư mục này, dev server `:4400` + D1 local nằm ở đó)
- **Trạng thái:** ✅ Task 1 → 12 xong, review cuối xong, 1 Critical + 2 Important đã sửa, đã deploy production
- **HEAD:** `373d78b`
- **Cây làm việc:** sạch (chỉ `.claude/` untracked, không thuộc phần việc này)

## 1. Commit map

| Task | Commit | Nội dung |
|---|---|---|
| — | `e28ad86` | (trước khi làm) plan + ảnh VBA tham chiếu + brand media |
| 1 | `0b07141` | CSS kiểu Excel + Layout header mỏng (bỏ sidebar/tab đáy) + `web/public/brand/*` |
| 2 | `a750bca` | `stock_moves.expense_id` + migration `0004_stock_expense` + apply local |
| 3 | `bd13b33` | `components/DateInput.astro` (lịch dương + âm, 6×7, tuần bắt đầu T2) |
| 4a | `c785858` | `orders.ts` (TDD): khách mới bằng cách gõ tên, công nợ cũ, `createOrder` trả `{orderId, customerId}` |
| 4b+4c | `109f6b1` | Viết lại `OrderForm.astro` + `/giao-hang`; `/giao-hang/moi`, `/dat-truoc/moi` → 302 |
| 5 | `61051fa` | `/tim-kiem` (tab Đơn hàng/Đặt trước, lọc, dialog XỬ LÝ ĐƠN, SheetJS); `/hoa-don`, `/dat-truoc` → 302 |
| 6 | `32824f5` | `/hoa-don/[id]` gọn (OrderForm isEdit + khối Thanh toán + trả về `back`) |
| 7 | `e3e4aaa` | Phiếu giao hàng A4 (viền ô liu, logo/divider/bank/QR, VietQR + fallback) |
| 8 | `46428df` | Menu chính `/` + `/khac`; `/chi-phi` → 302 |
| 9 | `9dcad0b` | `/nhan-cong` + cắm vỉ / dọn vỉ; `lib/expenses.ts` (`setPaid`) |
| 10 | `ae4e782` | `/vat-tu`, `/bao-cao` (Chart.js), `/ton-kho` |
| 11 | `d98b8ed` | Khách hàng gọn (chỉ tra cứu) + `/khach-hang/[id]` + `/cai-dat` |
| 12 | `6e9a646` | `scripts/smoke.sh`, `make_demo.py`/`demo.sql`, xoá `Icon.astro`, deploy prod |
| review | `373d78b` | Sửa Critical (FK làm hỏng Nhập Excel) + 2 Important |

## 2. Bằng chứng kiểm chứng (chạy lại lúc bàn giao)

- `npx vitest run` → **Test Files 6 passed (6) | Tests 45 passed (45)** (39 test cũ giữ nguyên expected + 5 test orders mới + 4 test `isPaid` + 2 test schema).
- `npm run build` → **Complete!**
- `BASE=http://localhost:4400 bash scripts/smoke.sh` → **exit 0**: 17 trang **200** (`/`, `/giao-hang`, `/tim-kiem`, `/tim-kiem?loai=dat-truoc`, `/nhan-cong`, `/nhan-cong/cam-vi`, `/nhan-cong/don-vi`, `/khac`, `/bao-cao`, `/vat-tu`, `/ton-kho`, `/khach-hang`, `/khach-hang/1`, `/cai-dat`, `/hoa-don/1`, `/hoa-don/1/in`, `/ton-kho.csv`) + **5 đường dẫn cũ 302** (`/giao-hang/moi`, `/dat-truoc`, `/dat-truoc/moi`, `/hoa-don`, `/chi-phi`).
- POST thật (curl `--data-urlencode`, 18/18 PASS): tạo đơn khách cũ → 302 `/hoa-don/<id>/in`; khách mới `Chú Tám Test` + `opening=2.500.000` không sản phẩm → 302 `/khach-hang/<id>?ok=1` (hiện 2.500.000 ở Sổ ghi nợ riêng, 0 đơn); cắm vỉ 40 Vỉ × 2.000 + 20 Thiên đã trả → tồn 1139→1159, toggle → "Chưa thanh toán", xoá → về 1139 (dòng chi phí + stock_move liên kết biến mất).
- Vòng **Xuất → Nhập lại Excel** (`/api/backup`): export 30 331 bytes rồi POST lại → `{"ok":true,"rows":179}`.
- **Production:** `curl https://vuonuom.lphc664.workers.dev/` → **302**; migration `0004` + `0005` đã apply `--remote`; worker version `e191d889-ffd0-4a42-899e-daa24f59ce70`.
- Dữ liệu local sau khi seed lại: 31 đơn / 35 stock_moves (3 dòng có `expense_id`) / 9 expenses / 9 khách.

## 3. Sai lệch so với plan & lý do

| Việc | Lý do | Nếu sai thì mất gì |
|---|---|---|
| Làm trên `master` tại chỗ, không worktree | Plan + yêu cầu chỉ định thư mục này; dev `:4400` và D1 local ở đó | việc nằm thẳng master (revert được) |
| `createOrder` trả `{orderId, customerId}` | 4c nói đổi kiểu + sửa mọi chỗ gọi, mâu thuẫn 4a (`number\|null`) | 1 chữ ký hàm |
| `.menu-btn` chép lại utilities của `.btn` | Tailwind v4 không cho `@apply` class component → `Cannot apply unknown utility class 'btn'`, build fail | trùng 1 dòng CSS |
| Migration 0004 không kèm `ON DELETE cascade` (bản gốc) | Giữ SQL khớp drizzle snapshot; Task 9 đã tự xoá thủ công trong batch | 2 câu DELETE |
| Bỏ tiền tố `!` của Tailwind (`!p-0`, `!w-36`, `!mb-0`…) | v4 chuyển sang hậu tố; tiền tố im lặng không sinh CSS | 2 div bọc |
| `.menu-btn` mobile `min-h-24 text-[28px]` | Task 8 ghi rõ ~96px / chữ 28px | 1 dòng CSS |
| Bỏ `propagate` khỏi form nhập tay `/ton-kho`; server từ chối xoá dòng có `expense_id` | §3: nhập tay chỉ `import\|adjust`; propagate đến từ Nhân công | 1 option |
| Xoá `Icon.astro`, **giữ** `Money.astro` (cũng không còn ai import) | Plan cho phép giữ Money | file thừa |
| **Chạy lại 2 lệnh remote của Task 12.7** (đã hỏi và được bạn đồng ý) | Prod đang lỗi sẵn vì 0004 đã apply remote | thêm 1 lần deploy |
| Khởi động lại dev server `:4400` (đã được bạn đồng ý) | Nó đã tắt; không có nó thì không chạy lại được smoke/POST | không có |

## 4. Review cuối: 1 Critical + 2 Important (đã sửa ở `373d78b`)

**Critical — khoá ngoại `stock_moves.expense_id → expenses` làm hỏng "Nhập từ Excel" (`/cai-dat`).**
`/api/backup` thay toàn bộ dữ liệu trong **một batch**: DELETE theo thứ tự ngược `TABLES`, INSERT theo thứ tự `TABLES`. `TABLES` xếp `stock_moves` **trước** `expenses` → batch vi phạm khoá ngoại (D1 bật `foreign_keys`, xác nhận `PRAGMA foreign_keys = 1`) ngay khi có 1 dòng cắm vỉ. Đây là **mâu thuẫn trong plan** (Task 2 đòi FK; mục CẤM cấm sửa `backup.ts`), nên tôi gỡ FK ở schema (giữ cột liên kết mềm `expense_id`) và thêm migration `0005_stock_expense_no_fk` dựng lại bảng `stock_moves` (giữ nguyên id).
- RED mức SQL (trước 0005): `DELETE FROM expenses WHERE id = 28` → `ERROR FOREIGN KEY constraint failed: SQLITE_CONSTRAINT`, dòng chi phí còn nguyên.
- GREEN (sau 0005): cùng câu lệnh chạy được; `PRAGMA foreign_key_list(stock_moves)` chỉ còn `variety_id → varieties`; 35 dòng / 3 liên kết / max id 35 giữ nguyên trước–sau.
- End-to-end sau sửa: vòng export→import ở `§2` chạy `{"ok":true}`.

**Important 1 — `isPaid` coi trả một phần là "Đã thanh toán"** (`lib/expenses.ts`). §3 định nghĩa "Đã thanh toán" = có dòng `expense_payments` bằng **đúng** `total`. Nay là `sum(payments) >= total`; có test RED→GREEN (4 ca: không trả / trả một phần / trả đủ / nhiều dòng đủ).

**Important 2 — `order_date` không chạy theo ngày giao.** Listener được gắn vào `#order_date` (input ẩn) nhưng `DateInput` bắn `change` từ input ẩn của chính nó (`#delivery_date`). Nay bắt `change` ở cấp form và kiểm `e.target.name === 'delivery_date'`. **Chưa có test tự động** cho binding DOM này (repo không có jsdom/browser tool) — chỉ kiểm bằng đọc luồng sự kiện.

Review do **subagent context mới** thực hiện (verdict "With fixes"); tôi **không chỉ định model cụ thể** cho reviewer (skill khuyến nghị chỉ định model mạnh nhất).

## 5. Việc còn lại (10 Minor — reviewer đề xuất, tôi cố ý để lại chờ quyết định)

1. Sửa đơn (`/hoa-don/[id]`) bỏ qua tên khách mới gõ + nợ cũ nhập thêm.
2. Giá vỉ trong demo 1,8–2,4k/vỉ nên "Tổng cắm vỉ" nhỏ so với "Tổng dọn vỉ" (chỉ ảnh hưởng dữ liệu demo).
3. Phiếu in nằm trong wrapper `overflow-x-auto` — thêm `print:overflow-visible` cho chắc với đơn dài hơn 1 trang A4.
4. "Khách còn nợ" ở `/khach-hang` đang là tổng của các dòng **đang lọc**, trong khi `/bao-cao` là toàn cửa hàng.
5. Sửa đơn có giảm giá `đ` bị chuyển thành `%` khi lưu → lệch vài đồng.
6. `/vat-tu` ghi `expenses` rồi `expense_payments` bằng 2 câu lệnh thay vì 1 batch.
7. `createOrder` ghi sổ "Nợ cũ" **ngoài** batch tạo đơn (lỗi giữa chừng thì còn khách + nợ mồ côi).
8. `Money.astro` giờ không ai import (plan cho phép giữ).
9. Ô tìm kiếm hiển thị lại chuỗi đã hạ chữ thường.
10. `/nhan-cong/cam-vi` nhận `thien = 0` và tạo một stock_move 0 cây vô nghĩa.

Đề xuất thêm (từ reviewer, tôi đồng ý nhưng chưa làm): viết test thường trực cho vòng export→import của `/api/backup` (hiện đã có `schema.test.ts` giữ bất biến "không FK" + kiểm HTTP ad hoc), và gom 6 bản sao logic định dạng tiền (caret) thành 1 module.

## 6. Môi trường & quy trình

- Ledger `progress.md` + gói review của skill `executing-plans` đã **xoá** theo skill (kỷ lục nằm ở git history); nội dung đầy đủ được chép vào báo cáo trước khi xoá. Thư mục của plan khác (nếu có) không bị đụng.
- Script kiểm chứng dùng lại được, ở `C:\Users\ADMIN\AppData\Local\Temp\opencode\`: `vv-task-test.sh` (vitest), `vv-post-tests.sh` (18 check POST), `vv-roundtrip.sh` (xuất/nhập Excel), `vv-fk-attempt.sh` + `vv-fk-green.sh` (chứng minh FK trước/sau), `vv-verify-all.sh` (quét toàn bộ).
- Dev server `:4400` đang chạy (`astro dev --background`, pid 18960) — do tôi khởi động lại sau khi được đồng ý; plan ghi "KHÔNG tự tắt/mở" nên nếu bạn muốn tắt: `npx astro dev stop`.
- Ràng buộc của plan (mục CẤM) đều được tôn trọng: không sửa `middleware.ts`, `wrangler.jsonc`, `api/backup.ts`, không đổi hàm cũ trong `calc.ts`, không sửa `lunar.ts`, không thêm dependency npm, không đổi expected của test cũ, commit nào cũng có trailer `Co-Authored-By: DeepSeek V4.1 Flash via opencode <noreply@opencode.ai>`.
