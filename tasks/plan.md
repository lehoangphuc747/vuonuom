# Kế hoạch: Gom hiển thị công nợ khách thành một số và một sổ

## Tổng quan
Trang khách hàng đang tách nợ làm 3 ô (Nợ đơn hàng / Sổ ghi nợ riêng / Tổng) và 2 chỗ ghi tiền (Thu nợ, Trả nợ trong sổ riêng).
Người dùng (Bố Mẹ) bị rối và từng bấm Thu nợ với số điền sẵn = toàn bộ nợ. Mục tiêu: một số "Còn nợ", một nút
"Khách trả tiền" (ô trống + hỏi xác nhận), một bảng sổ nợ chung theo ngày có số dư sau mỗi dòng.

## Quyết định
- **Không đổi database, không migration.** Dữ liệu và luật trừ giữ nguyên (`allocateCollection`: trừ nợ cũ trước, rồi đơn cũ → mới).
  Chỉ đổi phần hiển thị và form.
- Sổ chung tính bằng một hàm thuần mới trong `web/src/lib/calc.ts` (`debtTimeline`), có test; số dư cuối phải bằng `customerTotalDebt`.
- Dòng sổ: đơn đã giao (+ phải trả, theo ngày giao), thanh toán của đơn (−, theo ngày trả), sổ riêng lend/collect (+), repay (−).
  Đơn đặt trước/đã hủy không vào sổ.
- Bỏ lựa chọn "Trả nợ" trong form sổ riêng; trả tiền chỉ qua một nút. Giữ "Ghi nợ thêm".

## Task list
Xem `tasks/todo.md`.

## Rủi ro
| Rủi ro | Mức | Cách giảm |
|---|---|---|
| Số dư cuối sổ lệch với số ở danh sách khách / lên đơn | Cao | Test: cuối `debtTimeline` == `customerTotalDebt` |
| Mất chỗ xóa dòng sổ riêng / xóa thanh toán khi gom bảng | TB | Dòng sổ riêng giữ nút Xóa; dòng đơn/thanh toán bấm mở `/hoa-don/[id]` |
| Bảng nhiều cột tràn ngang trên điện thoại | TB | Ẩn cột phụ `max-sm:hidden`, kiểm khung 375px |

## Câu hỏi mở
- Đơn #4 (12.786.000) và #7 (10.000.000) dòng "VNĐ" có trùng với nợ cũ 361.539.000 không? (hỏi Bố Mẹ; không sửa dữ liệu khi chưa có trả lời)
- Phiếu in: "Công nợ cũ" có nên chỉ tính nợ trước đơn đó không? (Task 4, làm nếu đồng ý)
