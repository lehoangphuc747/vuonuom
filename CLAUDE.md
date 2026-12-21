# VuonUom — hướng dẫn cho Claude

Quản lý vườn: bán hàng, đặt trước, giao hàng, tồn kho, công nhân, cắm vỉ.

File hướng dẫn chính của dự án là file này (`CLAUDE.md`). `web/AGENTS.md` chỉ trỏ về đây; mọi quy định mới ghi vào đây.

## Luật làm việc (mọi người và mọi agent)
- **Sao lưu trước khi đụng dữ liệu thật**: trước mọi lệnh ghi `--remote` (sửa dữ liệu, `migrations apply --remote`),
  chạy `wrangler d1 export vuonuom --remote --output ../backup/vuonuom-<ngày>-<việc>.sql`. Kéo dữ liệu thật về local
  thì sao lưu `.wrangler/state` trước. `backup/` có dữ liệu khách hàng, không bao giờ commit.
- **Luôn commit**: xong mỗi việc nhỏ là commit (Conventional Commits) và push; chỉ `git add` file mình sửa.
  Không để thay đổi nằm lâu chưa commit.
- **Commit message phải chi tiết**: dòng đầu ngắn theo Conventional Commits, sau đó phần thân viết dài bằng tiếng Việt,
  gạch đầu dòng: đã đổi gì (file/trang/hàm nào), vì sao đổi, ảnh hưởng tới dữ liệu hay cách dùng ra sao,
  đã kiểm bằng cách nào và còn gì chưa kiểm. Đọc lại sau vài tháng phải hiểu mà không cần mở diff.
- **Luôn cập nhật file này**: thêm quy định nghiệp vụ, lệnh, cấu hình hay bài học cần nhớ thì sửa `CLAUDE.md`
  trong cùng commit với code.
- Người mới tự deploy lên tài khoản Cloudflare riêng: xem `web/README.md` và mục "Người mới tham gia" bên dưới.

## Người mới tham gia (thiết lập lại cho tài khoản mới)
Khi người mới hỏi cách cài hay deploy, hướng dẫn họ từng bước theo `web/README.md`, chạy giúp nếu họ cho phép:
1. `git clone` repo, vào `web/`, `npm install` (máy họ thường có `npm`; máy gốc thì gọi `node node_modules/...`).
2. `npx wrangler login` bằng tài khoản Cloudflare **của họ**.
3. `npx wrangler d1 create vuonuom` → chép `database_id` mới vào `web/wrangler.jsonc`; đổi `"name"` nếu muốn địa chỉ khác.
4. `npx wrangler d1 migrations apply vuonuom --remote` rồi `npm run build` và `npx wrangler deploy`.
5. Khóa web: tạo ứng dụng Cloudflare Access cho địa chỉ workers.dev, sửa `ACCESS_TEAM`/`ACCESS_AUD` trong
   `wrangler.jsonc`, `npx wrangler secret put OWNER_EMAIL`, deploy lại. Chưa làm bước này thì ai cũng vào được.
6. Vào trang Cài đặt sửa tên vườn, số điện thoại, tài khoản ngân hàng (seed `0001_seed.sql` là thông tin vườn gốc).
7. Chạy thử ở máy: `npx wrangler d1 migrations apply vuonuom --local`, `npm run dev`, `npm test`.

Lưu ý khi giúp người mới:
- `wrangler.jsonc` trong repo là của vườn gốc (`database_id`, `ACCESS_*`). Người mới đổi trên máy họ, **không commit
  đè** các giá trị đó lên repo chung; muốn commit việc khác thì bỏ file này ra (`git add` từng file).
- Không cho người mới quyền vào database thật của vườn gốc; dữ liệu khách hàng không chia sẻ qua git.
- Cộng tác qua GitHub: chủ repo mời họ làm collaborator, họ làm trên nhánh riêng và mở PR (hoặc push thẳng nếu chủ repo đồng ý).

## Cấu trúc
- `web/` — ứng dụng chính (Astro + Cloudflare, Drizzle/D1, vitest). Hướng dẫn riêng cho agent: `web/AGENTS.md`.
- `vba-src/`, `vba-patch/` — bản Excel VBA cũ (tham chiếu, không phải nơi phát triển chính).

## Lệnh
Chạy trong `web/`. Máy này không có `npm`/`npx` trong PATH, gọi thẳng bằng `node`:
- Test: `node node_modules/vitest/vitest.mjs run`
- Build: `node node_modules/astro/bin/astro.mjs build`
- Deploy: build rồi `node node_modules/wrangler/bin/wrangler.js deploy` (worker `vuonuom.lphc664.workers.dev`). Chỉ deploy khi user bảo.
- Dev server: cấu hình `vuonuom-web` trong `.claude/launch.json` (cổng 4400). Lần đầu khởi động chậm vì project nằm trên ổ NTFS gắn ngoài.

## Dữ liệu
- Local dev dùng D1 giả lập trong `web/.wrangler/` (dữ liệu thử, không phải dữ liệu thật). Tìm không ra đơn ở local thường là do dữ liệu local cũ, không phải lỗi.
- Dữ liệu thật: `wrangler d1 execute vuonuom --remote`. Đọc thì được; ghi chỉ khi user yêu cầu rõ (vd. sửa một giá trị trong `settings`).
- Web thật có Cloudflare Access chắn, không mở được để kiểm tra; kiểm ở local.

## Quy định nghiệp vụ
- **Cắm vỉ**: 5 vỉ = 1 thiên. Số thiên không nhập tay, luôn tính từ số vỉ (`thienFromVi` trong `web/src/lib/expenses.ts`). Hiện chỉ có giống Makoto.
- **Cây mô mẹ**: nhập chung trong phiếu cắm vỉ; tiền công tính trên tổng số vỉ, tồn kho chỉ cộng phần cây bán. Không có cột riêng: số vỉ mô mẹ suy ra từ tổng vỉ và số thiên trong `stock_moves` (`motherVi`).
- **Đợt chờ xuất**: cắm vỉ đủ 14 ngày mới xuất được (`DAYS_TO_READY`, `waitingBatches` trong `web/src/lib/calc.ts`). Cột "Có thể bán" và lúc lên đơn chưa trừ cây đang chờ.
- **Lấy giống vườn khác** (`/lay-giong`): cộng tồn, ghi nợ vườn, trừ vào lời của kỳ; không nhập vào hóa đơn. Tồn chỉ có một số chung mỗi giống, không tách hàng nhà và hàng mua vì đơn không ghi nguồn; lời tính theo tháng, không theo đơn.
- **Lời/lỗ** (`periodReport().profit`): tiền khách đã trả trong kỳ (thanh toán đơn + trả nợ cũ trong sổ riêng) trừ mọi khoản chi trong kỳ. Đơn khách còn nợ chưa tính lời.
- **Số lượng**: tối đa 2 số lẻ, dấu phẩy thập phân kiểu Việt Nam (`toQty`, `fmtQty`). Tồn chỉ tính dòng có đơn vị Thiên (`isPlantItem`).
- Trạng thái thanh toán của khoản chi: "Đã thanh toán" khi tổng `expense_payments` đủ `total` (`isPaid`/`setPaid`).

## Quy ước
- Tiếng Việt cho UI và thông báo lỗi; commit message theo Conventional Commits.
- Ghi chú ngắn, chỉ ghi "vì sao" khi code không tự nói được.
- File trên ổ NTFS có thể báo "đã sửa" chỉ vì khác ký tự xuống dòng (CRLF); không commit những file đó kèm việc khác.

## Giao diện
- Nút quay lại: các trang menu và trang con (Nhân công, Khác, Vật tư, Khách hàng, Cài đặt) chỉ có nút "Quay lại" ở dưới, `Layout back={false}`; không dùng chữ "Hủy"/"Thoát"/"Đóng" cho việc rời trang.
- Icon: chép thẳng SVG của lucide vào markup (ghi `<!-- lucide: tên -->`), không cài thư viện. Không dùng emoji làm icon.
- Màu: dùng màu nguyên khối như các nút (`bg-xl-*`), không dùng viền màu trên đầu thẻ; tránh hồng chói.
- Lọc theo ngày: chọn ngày là tải lại luôn (form `change` → `requestSubmit()`), không thêm nút "Xem".
- Điện thoại (< 768px): không để trang tràn ngang. Bảng nhiều cột thì ẩn cột phụ bằng `max-sm:hidden` và gộp thông tin vào cột chính; ô bảng không xuống dòng (`.tbl td` trong `global.css`). `resizeCols` tắt trên màn hẹp. Kiểm bằng khung 375px, đo `scrollWidth` của trang.

## Phiếu giao hàng (`web/src/pages/hoa-don/[id]/in.astro`)
- In/lưu PDF luôn vừa 1 trang A4: trước khi in, script đo phiếu rồi thu nhỏ qua biến `--pz`. Thêm nội dung thì kiểm lại phần đo này.
- PDF gửi khách là bản màu, có thể được in lại trắng đen: chữ phải đủ đậm khi chuyển xám, nền màu nhạt (`bg-brand-peach`).
- Ô nổi bật là số khách phải trả: "TỔNG" khi có nợ cũ, ngược lại là "CÒN LẠI". QR VietQR và dòng "Bằng chữ" (`vndWords` trong `lib/format.ts`) dùng cùng số đó.
- Logo giữ đúng tỉ lệ (`h-auto w-full object-contain`); khi đổi bố cục phải xem lại logo có bị méo không.
