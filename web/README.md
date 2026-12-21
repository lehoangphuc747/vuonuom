# VuonUom web — tự deploy lên tài khoản Cloudflare của bạn

Cần: Node 22+, một tài khoản Cloudflare (gói miễn phí đủ dùng). Mọi lệnh chạy trong thư mục `web/`.

## 1. Cài và đăng nhập

```sh
npm install
npx wrangler login
```

## 2. Tạo database D1 của riêng bạn

```sh
npx wrangler d1 create vuonuom
```

Lệnh in ra `database_id`. Mở `wrangler.jsonc`, thay `database_id` bằng id đó.
Đổi luôn `"name"` (tên worker) nếu muốn địa chỉ khác.

## 3. Tạo bảng

```sh
npx wrangler d1 migrations apply vuonuom --remote
```

Migration `0001_seed.sql` có sẵn tên vườn, số điện thoại, tài khoản ngân hàng mẫu: sau khi deploy,
vào trang **Cài đặt** sửa lại thông tin của bạn.

## 4. Deploy

```sh
npm run build
npx wrangler deploy
```

Web chạy ở `https://<tên-worker>.<tài-khoản>.workers.dev`.

## 5. Chặn người lạ (bắt buộc)

Nếu không đặt `OWNER_EMAIL`, web **mở cho tất cả mọi người**. Để khóa:

1. Cloudflare Zero Trust → Access → Applications → thêm ứng dụng Self-hosted cho địa chỉ workers.dev ở trên,
   chính sách cho phép email của bạn.
2. Trong `wrangler.jsonc`, sửa `vars`: `ACCESS_TEAM` = tên team Zero Trust (phần trước `.cloudflareaccess.com`),
   `ACCESS_AUD` = Application Audience (AUD) Tag của ứng dụng vừa tạo.
3. Đặt danh sách email được vào (phân cách bằng dấu phẩy):
   ```sh
   npx wrangler secret put OWNER_EMAIL
   ```
4. Deploy lại (bước 4).

## Chạy thử ở máy

```sh
npx wrangler d1 migrations apply vuonuom --local
npm run dev
```

Dữ liệu local nằm trong `.wrangler/`, không ảnh hưởng dữ liệu thật. Test: `npm test`.

## Nạp dữ liệu thật trong repo vào local

Thư mục `backup/` có bản xuất dữ liệu (vd. `vuonuom-2026-12-21.sql`). Muốn chạy local với dữ liệu đó:

1. `git pull` để lấy bản mới nhất.
2. Xóa database local cũ: xóa thư mục `web/.wrangler/state/v3/d1` (dừng `npm run dev` trước).
   File SQL đã có sẵn lệnh tạo bảng nên **không** chạy `migrations apply --local` trước.
3. Trong `web/`:
   ```sh
   npx wrangler d1 execute vuonuom --local --file ../backup/vuonuom-2026-12-21.sql
   ```
4. Kiểm: `npx wrangler d1 execute vuonuom --local --command "select count(*) from customers"`, rồi `npm run dev`.

Lỗi `no such table` khi nạp nghĩa là file xuất mới chưa được sắp lại (Cloudflare xuất bảng theo thứ tự bất kỳ):
đưa các lệnh `CREATE TABLE` lên đầu file rồi nạp lại.

## Sao lưu

```sh
npx wrangler d1 export vuonuom --remote --output ../backup/vuonuom-$(date +%F).sql
```

Thư mục `backup/` không được đưa lên git (có dữ liệu khách hàng).
