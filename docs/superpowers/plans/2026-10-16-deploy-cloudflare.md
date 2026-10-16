# Deploy Vườn Ươm lên Cloudflare (Free) — Plan

**Mục tiêu:** đưa `web/` lên Cloudflare Workers + D1 thật. Chỉ email chủ đăng nhập được (Cloudflare Access, mã OTP qua email).

**Hiện trạng (16/10/2026):** wrangler 4.151 đã đăng nhập. `wrangler deploy --dry-run` qua: gói 972 KiB, gzip 243 KiB (giới hạn free là 3 MiB). Bindings: `DB` (D1), `ASSETS`; adapter tự thêm `SESSION` (KV) và `IMAGES`.

**Chi phí:** 0đ. Workers free: 100k request/ngày. D1 free: 5 GB, 5 triệu lượt đọc/ngày. Access free: tối đa 50 người.

---

## Quyết định cần chủ app chọn

**A. Dùng địa chỉ miễn phí `vuonuom.<tên-tài-khoản>.workers.dev`** (không cần tên miền)
- Bật Cloudflare Access ngay trên workers.dev (Worker → Settings → Domains & Routes → workers.dev → "Enable Cloudflare Access").

**B. Dùng tên miền riêng** (vd `vuonuom.tenmien.com`, tên miền phải đã nằm trên Cloudflare)
- Gắn Custom Domain, tắt workers.dev, tạo Access application cho tên miền.

Mặc định đề xuất: **A** (không tốn tiền mua tên miền). Đổi sang B lúc nào cũng được.

---

## Bước 0 — Dọn cấu hình trước khi deploy (làm trên máy)

1. `astro.config.mjs`: `cloudflare({ imageService: 'passthrough' })` để bỏ binding `IMAGES`, vì app không dùng xử lý ảnh. `SESSION` KV để nguyên, wrangler tự tạo lúc deploy, free.
2. `wrangler.jsonc`:
   - Phương án A: `"workers_dev": true`.
   - Phương án B: giữ `false`, thêm `"routes": [{ "pattern": "vuonuom.tenmien.com", "custom_domain": true }]`.
3. Chạy `npm run build && npx wrangler deploy --dry-run` để kiểm tra lại.
4. Commit.

## Bước 1 — Tạo database D1 thật

```bash
cd web
npx wrangler d1 create vuonuom
```
- Chép `database_id` in ra vào `wrangler.jsonc`, thay `local-placeholder`.
- Commit.

## Bước 2 — Tạo bảng + dữ liệu mặc định trên D1 thật

```bash
npx wrangler d1 migrations apply vuonuom --remote
npx wrangler d1 execute vuonuom --remote --command "SELECT key FROM settings"
```
Kỳ vọng: 8 dòng settings + loại giống Makoto.

Chuyển 3 dòng Vật tư thật từ Excel:
```bash
npx wrangler d1 execute vuonuom --remote --file=scripts/vattu.sql
```

⚠️ **KHÔNG** chạy `scripts/demo.sql` với `--remote`, vì file đó xóa hết đơn hàng.

## Bước 3 — Khai báo email chủ (lớp bảo vệ thứ 2)

```bash
npx wrangler secret put OWNER_EMAIL
# nhập email đăng nhập, vd lehoangphuc7477@gmail.com
```
Middleware chỉ cho request có header `Cf-Access-Authenticated-User-Email` khớp email này. Request không qua Access → 403.

## Bước 4 — Deploy

```bash
npm run build
npx wrangler deploy
```
Ghi lại URL in ra.

Ngay sau deploy, mở URL → **phải thấy 403 Forbidden**. Đây là đúng: chưa bật Access thì chưa có header email.

## Bước 5 — Bật Cloudflare Access (trên dashboard, chủ app tự bấm)

1. dash.cloudflare.com → **Zero Trust**. Lần đầu sẽ hỏi chọn team name và gói **Free**; có thể phải nhập thẻ nhưng không bị trừ tiền.
2. **Settings → Authentication → Login methods**: kiểm tra có **One-time PIN**.
3. Gắn Access cho app:
   - **Phương án A:** Workers & Pages → `vuonuom` → Settings → Domains & Routes → workers.dev → **Enable Cloudflare Access** → Manage → sửa policy: Include → Emails → lehoangphuc7477@gmail.com và hoahongphuc0803@gmail.com.
   - **Phương án B:** Zero Trust → Access → Applications → Add → Self-hosted → domain `vuonuom.tenmien.com` → policy Allow, Include Emails = 2 email trên.
4. Session duration: 1 tháng, để điện thoại không phải đăng nhập lại liên tục.

## Bước 6 — Kiểm tra sau khi lên mạng

- [ ] Mở URL bằng trình duyệt ẩn danh → ra trang đăng nhập Cloudflare → nhập email → nhận mã → vào được Trang chủ.
- [ ] Nhập email khác → không nhận được mã / bị từ chối.
- [ ] `curl -I <URL>` (không đăng nhập) → bị chuyển hướng 302 tới trang login Access hoặc 403, **không** ra nội dung.
- [ ] Tạo 1 đơn thử → in phiếu → hủy đơn.
- [ ] Cài đặt → Xuất Excel → mở được file.
- [ ] Mở trên điện thoại → menu dưới đáy, form dùng được. Thêm vào màn hình chính (Safari: Chia sẻ → Thêm vào MH chính).

## Bước 7 — Sao lưu & cập nhật về sau

- **Sao lưu tự động:** D1 Time Travel giữ 30 ngày, khôi phục bằng `npx wrangler d1 time-travel restore vuonuom --timestamp=<thời điểm>`.
- **Sao lưu tay:** Cài đặt → Xuất Excel, hàng tuần.
- **Cập nhật code:** `npm run build && npx wrangler deploy`.
- **Đổi cấu trúc bảng:** `npx drizzle-kit generate` → `npx wrangler d1 migrations apply vuonuom --remote` → deploy.

## Rollback

- Code lỗi: `npx wrangler rollback` (về bản deploy trước).
- Dữ liệu lỗi: Time Travel restore (Bước 7), hoặc nhập lại file Excel đã xuất.
