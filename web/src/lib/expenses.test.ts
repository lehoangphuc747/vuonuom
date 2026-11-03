import { describe, it, expect } from 'vitest';
import { isPaid, motherVi, thienFromVi } from './expenses';

// §3 của plan: "Đã thanh toán" = có 1 dòng expense_payments bằng ĐÚNG total;
// "Chưa thanh toán" = không có dòng nào. Trả một phần vẫn là chưa thanh toán.
const e = (total: number, amounts: number[]) => ({ total, payments: amounts.map((amount) => ({ amount })) });

describe('isPaid', () => {
  it('không có thanh toán → chưa thanh toán', () => {
    expect(isPaid(e(75_530, []))).toBe(false);
  });
  it('trả một phần → chưa thanh toán', () => {
    expect(isPaid(e(75_530, [37_765]))).toBe(false);
  });
  it('trả đủ total → đã thanh toán', () => {
    expect(isPaid(e(75_530, [75_530]))).toBe(true);
  });
  it('nhiều dòng cộng lại đủ total → đã thanh toán', () => {
    expect(isPaid(e(75_530, [50_000, 25_530]))).toBe(true);
  });
});

describe('thienFromVi', () => {
  it('5 vỉ = 1 thiên', () => {
    expect(thienFromVi(5)).toBe(1);
    expect(thienFromVi(1517)).toBe(303.4);
  });
});

describe('motherVi', () => {
  it('lấy lại số vỉ mô mẹ từ tổng vỉ và số thiên trong tồn kho', () => {
    expect(motherVi(1362, thienFromVi(1362 - 646))).toBe(646);
    expect(motherVi(100, thienFromVi(100))).toBe(0);
  });
});
