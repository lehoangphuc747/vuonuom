import { describe, it, expect } from 'vitest';
import {
  orderTotals, customerDebt, allocateFifo, allocateCollection, stockByVariety, periodReport,
  waitingBatches, vendorBalances, totalVendorDebt, monthlySales, monthlyFlow, familyBalance, expenseDue, lastDiscountPct, customerTotalDebt, allCustomerDebt, debtTimeline, type OrderLike,
} from './calc';

const o = (p: Partial<OrderLike> & { id: number }): OrderLike => ({
  customerId: 1, status: 'delivered', deliveryDate: '2026-03-01', discount: 0, items: [], payments: [], ...p,
});

describe('orderTotals', () => {
  it('tính tổng, giảm giá, đã trả, còn nợ', () => {
    const t = orderTotals(o({ id: 1, discount: 100_000,
      items: [{ varietyId: 1, qty: 10, price: 190_000 }, { varietyId: 1, qty: 0.5, price: 100_000 }],
      payments: [{ date: '2026-03-01', amount: 500_000 }, { date: '2026-03-05', amount: 300_000 }] }));
    expect(t).toEqual({ gross: 1_950_000, payable: 1_850_000, paid: 800_000, due: 1_050_000 });
  });
});

describe('customerDebt', () => {
  const orders = [
    o({ id: 1, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
    o({ id: 2, items: [{ varietyId: 1, qty: 1, price: 2_000 }], payments: [{ date: '2026-03-02', amount: 500 }] }),
    o({ id: 3, status: 'cancelled', items: [{ varietyId: 1, qty: 1, price: 9_000 }] }),
    o({ id: 4, status: 'preorder', items: [{ varietyId: 1, qty: 1, price: 9_000 }] }),
    o({ id: 5, customerId: 2, items: [{ varietyId: 1, qty: 1, price: 7_000 }] }),
  ];
  it('chỉ cộng đơn đã giao của đúng khách', () => expect(customerDebt(orders, 1)).toBe(2_500));
  it('không truyền khách → tổng tất cả', () => expect(customerDebt(orders)).toBe(9_500));
});

describe('allocateFifo', () => {
  const orders = [
    o({ id: 2, deliveryDate: '2026-02-01', items: [{ varietyId: 1, qty: 1, price: 3_000 }] }),
    o({ id: 1, deliveryDate: '2026-01-01', items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
    o({ id: 3, deliveryDate: '2026-03-01', items: [{ varietyId: 1, qty: 1, price: 5_000 }] }),
  ];
  it('trả đơn cũ nhất trước', () => {
    expect(allocateFifo(orders, 2_500)).toEqual({
      allocations: [{ orderId: 1, amount: 1_000 }, { orderId: 2, amount: 1_500 }], leftover: 0 });
  });
  it('trả dư → leftover', () => expect(allocateFifo(orders, 10_000).leftover).toBe(1_000));
});

describe('allocateCollection', () => {
  const orders = [
    o({ id: 2, deliveryDate: '2026-02-01', items: [{ varietyId: 1, qty: 1, price: 3_000 }] }),
    o({ id: 1, deliveryDate: '2026-01-01', items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
  ];
  it('trừ nợ cũ (sổ ghi nợ) trước, rồi đơn cũ → mới', () => {
    const r = allocateCollection(orders, 500, 1_200);
    expect(r.ledger).toBe(500);
    expect(r.allocations).toEqual([{ orderId: 1, amount: 700 }]);
    expect(r.leftover).toBe(0);
  });
  it('không có nợ cũ → như allocateFifo', () => {
    expect(allocateCollection(orders, 0, 2_500)).toEqual({ ledger: 0, ...allocateFifo(orders, 2_500) });
  });
  it('sổ ghi nợ âm (khách dư tiền) không bị cộng vào khoản thu', () => {
    expect(allocateCollection(orders, -300, 1_000).ledger).toBe(0);
  });
  it('thu vượt tổng nợ → leftover', () => {
    expect(allocateCollection(orders, 500, 10_000).leftover).toBe(10_000 - 500 - 4_000);
  });
});

describe('stockByVariety', () => {
  it('nhập − đã giao, bỏ đơn hủy, đặt trước là giữ chỗ', () => {
    const s = stockByVariety(
      [{ varietyId: 1, qty: 100 }, { varietyId: 1, qty: 20 }, { varietyId: 1, qty: -5 }],
      [
        o({ id: 1, items: [{ varietyId: 1, qty: 30, price: 1, unit: 'Thiên' }] }),
        o({ id: 2, status: 'cancelled', items: [{ varietyId: 1, qty: 50, price: 1, unit: 'Thiên' }] }),
        o({ id: 3, status: 'preorder', items: [{ varietyId: 1, qty: 10, price: 1, unit: 'Thiên' }] }),
      ]);
    expect(s.get(1)).toEqual({ onHand: 85, reserved: 10, available: 75 });
  });
  it('bỏ dòng tính bằng tiền', () => {
    const s = stockByVariety([], [o({ id: 1, items: [
      { varietyId: 1, qty: 290, price: 1, unit: 'Thiên' },
      { varietyId: 4, qty: 1, price: 1, unit: 'VNĐ' },
      { varietyId: 5, qty: 1, price: 1, unit: 'đồng' },
    ] })]);
    expect(s.get(1)?.onHand).toBe(-290);
    expect(s.has(4)).toBe(false);
    expect(s.has(5)).toBe(false);
  });
});

describe('lấy giống vườn khác', () => {
  it('đơn 150 thiên: lời = bán − tiền giống, còn nợ vườn đến khi trả', () => {
    const p = { from: '2026-11-01', to: '2026-11-30' };
    const sale = o({ id: 1, deliveryDate: '2026-11-03', discount: 0, items: [{ varietyId: 1, qty: 150, price: 200_000, unit: 'Thiên' }], payments: [{ date: '2026-11-03', amount: 30_000_000 }] });
    const buy = { category: 'purchase' as const, date: '2026-11-03', total: 19_800_000, payments: [{ amount: 5_000_000 }] };
    const r = periodReport(p, [sale], [buy]);
    expect(r.sales).toBe(30_000_000);
    expect(r.profit).toBe(10_200_000);
    expect(r.vendorDebt).toBe(14_800_000);
  });
});

describe('periodReport', () => {
  it('lời chỉ tính tiền đã thu (cả khách trả nợ cũ), không tính đơn còn nợ', () => {
    const p = { from: '2026-11-01', to: '2026-11-30' };
    const owed = o({ id: 1, deliveryDate: '2026-11-02', items: [{ varietyId: 1, qty: 1, price: 50_000 }] });
    const ledger = [{ date: '2026-11-12', kind: 'repay' as const, amount: 24_000 }, { date: '2026-10-28', kind: 'lend' as const, amount: 361_000 }];
    const r = periodReport(p, [owed], [{ category: 'supply', date: '2026-11-05', total: 4_000, payments: [] }], [], ledger);
    expect(r.sales).toBe(50_000);
    expect(r.debtCollected).toBe(24_000);
    expect(r.profit).toBe(20_000);
  });

  it('không cộng trùng doanh thu', () => {
    const orders = [
      o({ id: 1, deliveryDate: '2026-03-10', discount: 1_000, items: [{ varietyId: 1, qty: 1, price: 10_000 }],
        payments: [{ date: '2026-02-20', amount: 4_000 }, { date: '2026-03-10', amount: 5_000 }] }),
      o({ id: 2, status: 'preorder', deliveryDate: '2026-04-01', items: [{ varietyId: 1, qty: 1, price: 8_000 }],
        payments: [{ date: '2026-03-15', amount: 2_000 }] }),
    ];
    const expenses = [
      { category: 'supply' as const, date: '2026-03-01', total: 3_000, payments: [{ amount: 1_000 }] },
      { category: 'labor' as const, date: '2026-03-31', total: 1_000, payments: [] },
      { category: 'other' as const, date: '2026-04-01', total: 99_000, payments: [{ amount: 99_000 }] },
    ];
    const r = periodReport({ from: '2026-03-01', to: '2026-03-31' }, orders, expenses);
    expect(r.sales).toBe(9_000);
    expect(r.cashIn).toBe(7_000);
    expect(r.expenseByCategory).toEqual({ supply: 3_000, labor: 1_000, contractor: 0, other: 0, purchase: 0 });
    expect(r.expenseTotal).toBe(4_000);
    // Lời theo tiền đã thu: 7.000 − 4.000; phần khách còn nợ không tính.
    expect(r.profit).toBe(3_000);
    expect(r.customerDebt).toBe(0);
    expect(r.payables).toBe(3_000);
  });
});

describe('monthlySales', () => {
  it('12 tháng, chỉ đơn đã giao trong năm', () => {
    const m = monthlySales(2026, [
      o({ id: 1, deliveryDate: '2026-01-05', items: [{ varietyId: 1, qty: 1, price: 100 }] }),
      o({ id: 2, deliveryDate: '2026-01-20', items: [{ varietyId: 1, qty: 1, price: 50 }] }),
      o({ id: 3, deliveryDate: '2025-12-31', items: [{ varietyId: 1, qty: 1, price: 999 }] }),
    ]);
    expect(m).toHaveLength(12);
    expect(m[0]).toBe(150);
    expect(m[11]).toBe(0);
  });
});

describe('customerTotalDebt', () => {
  it('nợ đơn hàng + số dư sổ riêng của đúng khách', () => {
    const orders = [o({ id: 1, customerId: 1, items: [{ varietyId: 1, qty: 1, price: 1_000 }] })];
    const ledger = [
      { customerId: 1, kind: 'lend' as const, amount: 500 },
      { customerId: 1, kind: 'repay' as const, amount: 200 },
      { customerId: 2, kind: 'lend' as const, amount: 9_999 },
    ];
    expect(customerTotalDebt(orders, ledger, 1)).toBe(1_300);
  });
});

describe('debtTimeline', () => {
  it('gộp nợ cũ, đơn đã giao, tiền trả; số dư cuối = customerTotalDebt; bỏ đặt trước', () => {
    const orders = [
      o({ id: 2, customerId: 1, deliveryDate: '2026-11-02', items: [{ varietyId: 1, qty: 296, price: 180_000 }] }),
      o({ id: 4, customerId: 1, deliveryDate: '2026-11-02', items: [{ varietyId: 1, qty: 1, price: 12_786_000 }], payments: [{ date: '2026-11-12', amount: 1_000_000 }] }),
      o({ id: 13, customerId: 1, status: 'preorder', deliveryDate: '2026-11-08', items: [{ varietyId: 1, qty: 1, price: 50_000_000 }] }),
    ];
    const ledger = [
      { id: 1, customerId: 1, date: '2026-10-28', kind: 'lend' as const, item: 'Nợ cũ', amount: 361_539_000 },
      { id: 5, customerId: 1, date: '2026-11-12', kind: 'repay' as const, item: 'Thu nợ', amount: 24_000_000 },
    ];
    const t = debtTimeline(orders, ledger);
    expect(t.map((r) => r.label)).toEqual(['Nợ cũ', 'Đơn #2', 'Đơn #4', 'Trả tiền đơn #4', 'Thu nợ']);
    expect(t.at(-1)!.balance).toBe(customerTotalDebt(orders, ledger, 1));
    expect(t.at(-1)!.balance).toBe(361_539_000 + 53_280_000 + 12_786_000 - 1_000_000 - 24_000_000);
  });
});

describe('allCustomerDebt', () => {
  it('cộng nợ mọi đơn đã giao (kể cả khách lẻ) + toàn bộ sổ ghi nợ riêng', () => {
    const orders = [
      o({ id: 1, customerId: 1, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
      o({ id: 2, customerId: null, items: [{ varietyId: 1, qty: 1, price: 400 }] }),
    ];
    const ledger = [
      { customerId: 1, kind: 'lend' as const, amount: 500 },
      { customerId: 2, kind: 'repay' as const, amount: 100 },
    ];
    expect(allCustomerDebt(orders, ledger)).toBe(1_800);
  });
});

describe('khác', () => {
  it('familyBalance = lend + collect − repay', () =>
    expect(familyBalance([{ kind: 'lend', amount: 20 }, { kind: 'collect', amount: 5 }, { kind: 'repay', amount: 8 }])).toBe(17));
  it('expenseDue', () => expect(expenseDue({ category: 'supply', date: '2026-01-01', total: 10, payments: [{ amount: 4 }] })).toBe(6));
  it('lastDiscountPct lấy đơn gần nhất của khách', () => {
    const orders = [
      o({ id: 1, deliveryDate: '2026-01-01', discount: 50, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
      o({ id: 2, deliveryDate: '2026-02-01', discount: 100, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
    ];
    expect(lastDiscountPct(orders, 1)).toBe(10);
    expect(lastDiscountPct(orders, 99)).toBe(0);
  });
});

describe('monthlyFlow', () => {
  it('cộng tiền thu/chi theo tháng, đúng kỳ, bỏ đơn đã hủy', () => {
    const orders = [
      o({ id: 1, payments: [{ date: '2026-01-31', amount: 100 }, { date: '2026-02-10', amount: 50 }] }),
      o({ id: 2, status: 'cancelled', payments: [{ date: '2026-02-11', amount: 999 }] }),
    ];
    const expenses = [{ category: 'labor' as const, date: '2026-02-20', total: 30, payments: [] }];
    const ledger = [{ date: '2026-02-12', kind: 'repay' as const, amount: 7 }, { date: '2026-02-13', kind: 'lend' as const, amount: 900 }];
    const r = monthlyFlow({ from: '2026-01-31', to: '2026-03-01' }, orders, expenses, ledger);
    expect(r).toEqual({ months: ['2026-01', '2026-02', '2026-03'], cashIn: [100, 57, 0], expense: [0, 30, 0] });
  });
});

// ---- Luồng công nợ end-to-end (mô phỏng đúng cách trang khách ghi dữ liệu) ----
type Ledger = { customerId: number | null; kind: 'lend' | 'collect' | 'repay'; amount: number };
type World = { orders: OrderLike[]; ledger: Ledger[] };

// Giống action "collect" ở trang khách: chia khoản thu → ghi thanh toán đơn + 1 dòng repay vào sổ.
function collect(w: World, customerId: number, amount: number, date = '2026-10-24'): World {
  const own = w.orders.filter((x) => x.customerId === customerId);
  const bal = familyBalance(w.ledger.filter((l) => l.customerId === customerId));
  const { ledger, allocations, leftover } = allocateCollection(own, bal, amount);
  if (amount <= 0 || leftover > 0) throw new Error('không hợp lệ');
  return {
    orders: w.orders.map((x) => {
      const a = allocations.find((y) => y.orderId === x.id);
      return a ? { ...x, payments: [...x.payments, { date, amount: a.amount }] } : x;
    }),
    ledger: ledger > 0 ? [...w.ledger, { customerId, kind: 'repay', amount: ledger }] : w.ledger,
  };
}
const debtOf = (w: World, c: number) => customerTotalDebt(w.orders, w.ledger, c);

describe('luồng công nợ', () => {
  it('ca của Phúc: nợ cũ 200tr + đơn 10tr đã cọc 3tr, rồi thu 5tr', () => {
    let w: World = {
      orders: [o({ id: 1, items: [{ varietyId: 1, qty: 1, price: 10_000_000 }], payments: [{ date: '2026-10-01', amount: 3_000_000 }] })],
      ledger: [{ customerId: 1, kind: 'lend', amount: 200_000_000 }],
    };
    expect(debtOf(w, 1)).toBe(207_000_000);
    w = collect(w, 1, 5_000_000);
    expect(debtOf(w, 1)).toBe(202_000_000);
    expect(familyBalance(w.ledger)).toBe(195_000_000);              // nợ cũ trừ trước
    expect(orderTotals(w.orders[0]).due).toBe(7_000_000);           // đơn chưa bị đụng
    w = collect(w, 1, 202_000_000);                                  // tất toán
    expect(debtOf(w, 1)).toBe(0);
    expect(orderTotals(w.orders[0]).due).toBe(0);
    expect(() => collect(w, 1, 1)).toThrow();                        // hết nợ: không thu thêm
  });

  it('khách này trả không ảnh hưởng nợ khách khác', () => {
    let w: World = {
      orders: [
        o({ id: 1, customerId: 1, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
        o({ id: 2, customerId: 2, items: [{ varietyId: 1, qty: 1, price: 5_000 }] }),
      ],
      ledger: [{ customerId: 2, kind: 'lend', amount: 700 }],
    };
    w = collect(w, 1, 1_000);
    expect(debtOf(w, 1)).toBe(0);
    expect(debtOf(w, 2)).toBe(5_700);
    expect(allCustomerDebt(w.orders, w.ledger)).toBe(5_700);
  });

  it('tính chất: mỗi lần thu, tổng nợ giảm đúng bằng số thu; không đơn nào âm; sổ không âm', () => {
    let seed = 12345;
    const rnd = (n: number) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed % n; };
    for (let round = 0; round < 200; round++) {
      let w: World = {
        orders: Array.from({ length: 1 + rnd(5) }, (_, i) => {
          const price = (1 + rnd(50)) * 1_000;
          return o({ id: i + 1, deliveryDate: `2026-0${1 + rnd(9)}-1${rnd(9)}`, items: [{ varietyId: 1, qty: 1, price }],
            payments: rnd(2) ? [{ date: '2026-01-01', amount: rnd(price) }] : [] });
        }),
        ledger: rnd(2) ? [{ customerId: 1, kind: 'lend', amount: (1 + rnd(100)) * 1_000 }] : [],
      };
      while (debtOf(w, 1) > 0) {
        const total = debtOf(w, 1);
        const amount = 1 + rnd(total);
        const next = collect(w, 1, amount);
        expect(debtOf(next, 1)).toBe(total - amount);
        expect(next.orders.every((x) => orderTotals(x).due >= 0)).toBe(true);
        expect(familyBalance(next.ledger)).toBeGreaterThanOrEqual(0);
        w = next;
      }
      expect(debtOf(w, 1)).toBe(0);
    }
  });
});

describe('waitingBatches', () => {
  it('chỉ giữ đợt cắm chưa đủ 14 ngày', () => {
    const b = waitingBatches([
      { date: '2026-11-03', varietyId: 1, qty: 143.2, kind: 'propagate' },
      { date: '2026-10-20', varietyId: 1, qty: 50, kind: 'propagate' },
      { date: '2026-11-03', varietyId: 1, qty: 110, kind: 'import' },
    ], '2026-11-03');
    expect(b.map((x) => [x.qty, x.ready, x.daysLeft])).toEqual([[143.2, '2026-11-17', 14]]);
  });
});

describe('vendorBalances', () => {
  const buy = (vendorId: number, total: number, paid = 0) => ({ category: 'purchase' as const, date: '2026-11-03', total, vendorId, payments: paid ? [{ amount: paid }] : [] });
  it('trừ tiền trả trước; dư ở vườn này không bù nợ vườn khác', () => {
    const b = vendorBalances([buy(1, 6_000_000), buy(2, 5_000_000, 1_000_000)], [{ vendorId: 1, amount: 10_000_000 }, { vendorId: 3, amount: 500_000 }]);
    expect(b.get(1)).toBe(-4_000_000);
    expect(b.get(2)).toBe(4_000_000);
    expect(b.get(3)).toBe(-500_000);
    expect(totalVendorDebt(b)).toBe(4_000_000);
  });
});
