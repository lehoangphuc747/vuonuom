# Đợt: feedback của Phúc (20/10) — 2 việc nhỏ

Bối cảnh: Phúc dùng thử web, hỏi "bố mẹ đang nợ 200 tr thì điền vào sao" trên form Đặt trước, và muốn thấy
số **thiên còn lại** ngay trong form đơn. Làm trong `web/` (Astro + Drizzle/D1, vitest). Đọc `CLAUDE.md` và `web/AGENTS.md` trước.
Tra bản đồ graphify trước khi đọc file: `graphify explain "stockByVariety()"`, `graphify query "OrderForm" --budget 800`
(chưa có `graphify-out/` thì `graphify update .`). Chỉ đọc đúng đoạn cần, không đọc cả file.

## Luật cấm
- Không viết lại cả file, không heredoc ghi đè file có sẵn; sửa bằng Edit/patch nhỏ.
- Không xoá hay nới phép kiểm, test; không commit "debug"; không sửa file ngoài danh sách.
- `git add` đúng file mình sửa (repo đang có nhiều file `vba-*` bị sửa dở, **không** đụng, không `git add -A`).
- Commit + push từng việc, message Conventional Commits, tiếng Việt cho UI và thông báo.
- Ghi chú ngắn, chỉ ghi "vì sao".

## Việc 1 — Hiện số thiên còn lại trong form đơn
Hiện `OrderForm` không cho biết tồn kho. Cần: khi chọn loại giống, thấy "Tồn: X thiên · đã đặt trước: Y · còn bán được: Z".
- `web/src/lib/queries.ts`: thêm `varietyStock(d, orders)` trả `Record<varietyId, {onHand, reserved, available}>`,
  dựa trên `stockByVariety` (`web/src/lib/calc.ts:51`) với `stock_moves` đọc từ DB. Không tính lại công thức.
- `web/src/components/OrderForm.astro`: thêm prop `stock`; dòng chữ nhỏ ngay dưới ô chọn loại giống (`#e-variety`),
  cập nhật khi đổi loại giống (JS có sẵn trong file, gần dòng 150). Nếu số lượng nhập (`#e-qty`) > `available` thì
  chữ đỏ "Vượt số còn bán được" — **chỉ cảnh báo, không chặn lưu**.
- Truyền `stock` ở cả hai nơi dùng form: `web/src/pages/giao-hang/index.astro` và `web/src/pages/hoa-don/[id].astro`.
- Chỉ số lượng loại giống đơn vị Thiên mới hiện (các giống khác bỏ qua dòng này).
- Test: thêm test cho `varietyStock` (hoặc hàm thuần tách ra) vào `web/src/lib/calc.test.ts`/file test gần nhất; ca có đơn delivered + preorder.

## Việc 2 — Công nợ cũ cho khách đã có, và nút Đặt trước dễ hiểu hơn
Hiện ô "Công nợ cũ" chỉ nhập được với **khách mới**; khách đã có thì khóa, người dùng không biết ghi nợ cũ ở đâu
(thật ra ở trang khách → "Sổ ghi nợ riêng"). Nút "Đặt trước" bị khóa với "Khách lẻ" mà không giải thích.
- `OrderForm.astro`: khi chọn khách đã có, dưới ô "Công nợ cũ" hiện link nhỏ "Ghi thêm nợ cũ" → `/khach-hang/{id}#so-ghi-no`.
  Link cập nhật theo khách đang chọn (đoạn JS ~dòng 250). Khách lẻ / khách mới thì ẩn link.
- Khi nút Đặt trước bị khóa (khách lẻ) hiện dòng "Chọn hoặc nhập tên khách để đặt trước" cạnh nút.
- `web/src/pages/khach-hang/[id].astro`: thêm `id="so-ghi-no"` cho section "Sổ ghi nợ riêng"; đổi nhãn option `lend`
  từ "Ghi nợ thêm" thành "Ghi nợ cũ / nợ thêm". Không đổi logic lưu.
- Không đổi luật nghiệp vụ trong `orders.ts`.

## Cách test
Trong `web/`: `npm test` và `npm run build` phải qua. Chạy `npm run dev`, mở `/giao-hang`, chọn một loại giống,
chụp ảnh màn hình thấy dòng tồn kho; chọn khách cũ thấy link ghi nợ; chọn khách lẻ thấy dòng giải thích Đặt trước.

## Báo cáo
Ghi `docs/plans/2026-10-24-feedback-phuc-bao-cao.json` đúng khuôn:
`{"status":"done|blocked","commits":[],"files_changed":[],"tests":{"command":"","exit":0,"log":""},"screenshots":[],"unsure":[]}`
Điểm chưa chắc ghi vào `unsure`. Gặp điểm cần người (khởi động lại app, quyết định nghiệp vụ) thì kết thúc lượt.
