# Sidebar trái trên desktop — Plan

**Goal:** Trên máy tính (biến thể Tailwind `desk` = ≥1024px rộng và ≥600px cao), thanh điều hướng thành **sidebar dọc bên trái**. Điện thoại/tablet giữ nguyên thanh 5 tab dưới đáy.

**Repo:** `D:\Vibe Coding\VuonUom`, app `web/` (Astro 7, Tailwind 4). Đọc trước: `web/src/layouts/Layout.astro`, `web/src/components/Icon.astro`, `web/src/styles/global.css` (token màu `accent, bg, bg2, fill, label, label2, sep, bar`; biến thể `desk`), `web/src/components/OrderForm.astro` (prop `fit`), `web/src/pages/hoa-don/index.astro` (dùng `Layout fit`).

## Thiết kế

- Sidebar `desk:` cố định trái, rộng `w-56` (224px), cao full màn hình, nền `bg-bar backdrop-blur-xl`, viền phải `border-sep`, padding 12px.
- Trên cùng sidebar: tên app "Vườn Ươm" (font-semibold, 17px) + nút thu gọn.
- **Nút nổi bật** ngay dưới tên: "＋ Thêm đơn" (`btn btn-primary w-full`, icon `plus`) → `/giao-hang/moi`.
- Nhóm **"Hằng ngày"** (tiêu đề nhỏ `text-[11px] uppercase text-label2`): Trang chủ (`home`, `/`), Hóa đơn (`receipt`), Đặt trước (`calendar`), Khách hàng (`people`).
- Nhóm **"Quản lý"**: Tồn kho (`box`, `/ton-kho`), Chi phí (`wallet`, `/chi-phi`), Báo cáo (`chart`, `/bao-cao`), Cài đặt (`gear`, `/cai-dat`).
- Mỗi mục: `flex items-center gap-3 rounded-lg px-3 min-h-10 text-[15px]`; đang chọn = `bg-accent/12 text-accent font-semibold`; còn lại `text-label hover:bg-fill`. Có `aria-current="page"` khi đang chọn.
- Quy tắc "đang chọn": mục có đường dẫn trùng prefix (`/hoa-don`, `/dat-truoc`, `/khach-hang`, `/ton-kho`, `/chi-phi`, `/bao-cao`, `/cai-dat`); `/` chỉ khi đúng `/`; `/giao-hang` làm nút "Thêm đơn" đậm hơn (ring-2 ring-accent/40).
- **Thu gọn:** nút ở đầu sidebar bật/tắt class `collapsed` trên `<html>`; lưu `localStorage['sidebar'] = '1'|'0'` (bọc try/catch). Khi thu gọn: sidebar `w-16`, ẩn chữ (chỉ icon, `title` = tên mục để hover thấy), ẩn tiêu đề nhóm. Đọc localStorage trong `<script is:inline>` ở `<head>` để không nhấp nháy.
- Nội dung chính: `desk:pl-56` (hoặc `desk:pl-16` khi `collapsed`). Các trang `fit` vẫn vừa đúng 1 màn hình: body `desk:h-dvh` flex, main `desk:flex-1 desk:min-h-0` như hiện tại, chỉ không còn thanh trên nữa.
- **Mobile (< desk):** giữ nguyên thanh dưới 5 tab hiện có (Trang chủ, Hóa đơn, Thêm, Đặt trước, Khách hàng). Sidebar `hidden desk:flex`; thanh dưới `desk:hidden`.
- In ấn: sidebar `print:hidden`.
- Trang chủ: trên desktop đã có sidebar đủ chức năng nên **lưới icon chức năng** ẩn trên desktop (`desk:hidden`), vẫn hiện trên điện thoại.

## Task 1 — Layout.astro
Viết lại phần `<nav>` thành 2 khối (sidebar desk + bottom bar mobile) theo thiết kế. Giữ mọi prop hiện có (`title`, `fit`). Không đổi `global.css` trừ khi cần thêm biến thể cho `collapsed` (vd `@custom-variant collapsed (:where(html.collapsed) &);`).

## Task 2 — Trang chủ
`web/src/pages/index.astro`: thêm `desk:hidden` vào section lưới chức năng.

## Task 3 — Kiểm tra
- `npx vitest run` pass, `npm run build` pass.
- Dev server đang chạy ở `http://localhost:4400` (không tự tắt hoặc mở; nếu lỗi bộ đệm Vite "file does not exist ... deps_ssr" thì báo, đừng tự xử lý). `BASE=http://localhost:4400 bash scripts/smoke.sh` toàn 200.
- Kiểm tra bằng HTML trả về: `/` có sidebar chứa đủ 9 link + nút Thêm đơn; `/giao-hang/moi` và `/hoa-don` vẫn có cấu trúc fit (body có class `desk:h-dvh`).
- Commit, message kết thúc bằng `Co-Authored-By: DeepSeek V4.1 Flash via opencode <noreply@opencode.ai>`.

## Task 4 — Production
```bash
cd web && npm run build && npx wrangler deploy
```
Sau đó `curl -s -o /dev/null -w "%{http_code}" https://vuonuom.lphc664.workers.dev/` phải là 302.

## Cấm
Không sửa logic dữ liệu (`lib/`, `db/`, `pages/api/`), `middleware.ts`, `wrangler.jsonc`. Không lệnh remote nào khác ngoài `wrangler deploy`. Một lệnh fail 2 lần thì dừng và báo nguyên văn.

## Báo cáo cuối
Task xong + hash commit, chỗ lệch plan, output vitest/smoke, curl production.
