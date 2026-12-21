# Todo: Gom công nợ khách

## Task 1: Hàm `debtTimeline` (XS)
Hàm thuần trong `web/src/lib/calc.ts` trả các dòng `{date, label, orderId?, ledgerId?, plus, minus, balance}` đã sắp theo ngày.
- [ ] Gồm đơn đã giao (+payable), payments (−), ledger lend/collect (+), repay (−); bỏ đặt trước/hủy
- [ ] `balance` dòng cuối == `customerTotalDebt` (test với dữ liệu kiểu Bố Mẹ: nợ cũ + 4 đơn + 1 lần trả)
- [ ] Cùng ngày: nợ cũ trước, rồi đơn, rồi trả tiền
**Kiểm:** `node node_modules/vitest/vitest.mjs run src/lib/calc.test.ts`
**Phụ thuộc:** không. **File:** `web/src/lib/calc.ts`, `web/src/lib/calc.test.ts`

## Task 2: Trang khách: một số, một nút trả tiền (S)
`web/src/pages/khach-hang/[id].astro`
- [ ] Thay 3 ô bằng một ô "Còn nợ"
- [ ] Form "Khách trả tiền": ô số tiền trống, bắt buộc, `confirm('Ghi khách trả X đ?')`; dùng lại action `collect`
- [ ] Form sổ riêng chỉ còn "Ghi nợ thêm" (bỏ "Trả nợ"); thông báo sau khi thu không nhắc "nợ cũ/đơn hàng"
**Kiểm:** build; local: thu 24.000.000 → còn nợ giảm đúng 24.000.000, bấm Lưu với ô trống bị chặn
**Phụ thuộc:** không

## Task 3: Bảng sổ nợ chung (S)
`web/src/pages/khach-hang/[id].astro`, `web/src/pages/khach-hang/index.astro`
- [ ] Một bảng Ngày / Nội dung / Tăng / Giảm / Còn nợ từ `debtTimeline`, mới nhất ở trên; dòng đơn/thanh toán bấm mở đơn, dòng sổ riêng có nút Xóa
- [ ] Đơn đặt trước hiện riêng phía dưới (ghi "chưa tính nợ")
- [ ] Danh sách khách bỏ chữ phụ "Sổ riêng: …"
**Kiểm:** local dữ liệu thử; khung 375px không tràn ngang (`scrollWidth`)
**Phụ thuộc:** Task 1, 2

## Checkpoint A (sau Task 1–3)
- [ ] Toàn bộ test pass, build sạch
- [ ] Số "Còn nợ" ở trang khách == danh sách khách == "Nợ hiện tại" khi lên đơn
- [ ] User xem bản local rồi mới commit + deploy

## Task 4 (tùy chọn): Phiếu in chỉ tính nợ trước đơn (XS)
`web/src/pages/hoa-don/[id]/in.astro`: "Công nợ cũ" = số dư `debtTimeline` ngay trước dòng đơn này, không gồm đơn ghi sau.
- [ ] TỔNG = công nợ cũ + còn lại của đơn; QR và "Bằng chữ" theo cùng số; vẫn vừa 1 trang A4
**Phụ thuộc:** Task 1. Chỉ làm khi user đồng ý.
