# VuonUom — hướng dẫn cho Claude

Quản lý vườn: bán hàng, đặt trước, giao hàng, tồn kho, công nhân, cắm vỉ.

## Cấu trúc
- `web/` — ứng dụng chính (Astro + Cloudflare, Drizzle/D1, vitest). Hướng dẫn riêng cho agent: `web/AGENTS.md`.
- `vba-src/`, `vba-patch/` — bản Excel VBA cũ (tham chiếu, không phải nơi phát triển chính).

## Lệnh
Chạy trong `web/`:
- `npm test` — vitest
- `npm run build` — astro build

## Quy định nghiệp vụ
- **Cắm vỉ**: 5 vỉ = 1 thiên. Số thiên không nhập tay, luôn tính từ số vỉ (`thienFromVi` trong `web/src/lib/expenses.ts`). Hiện chỉ có giống Makoto.
- Trạng thái thanh toán của khoản chi: "Đã thanh toán" khi tổng `expense_payments` đủ `total` (`isPaid`/`setPaid`).

## Quy ước
- Tiếng Việt cho UI và thông báo lỗi; commit message theo Conventional Commits.
- Ghi chú ngắn, chỉ ghi "vì sao" khi code không tự nói được.
