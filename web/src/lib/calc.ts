export type Status = 'preorder' | 'delivered' | 'cancelled';
export type Category = 'supply' | 'labor' | 'contractor' | 'other' | 'purchase';

export interface OrderLike {
  id: number;
  customerId: number | null;
  status: Status;
  deliveryDate: string;
  discount: number;
  items: { varietyId: number; qty: number; price: number; unit?: string }[];
  payments: { date: string; amount: number }[];
}
export interface ExpenseLike { category: Category; date: string; total: number; vendorId?: number | null; payments: { amount: number }[] }
export interface VendorPaymentLike { vendorId: number; amount: number }
export interface LedgerLike { date: string; kind: 'lend' | 'collect' | 'repay'; amount: number }
export interface Period { from: string; to: string }

export const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
export const lineTotal = (i: { qty: number; price: number }) => Math.round(i.qty * i.price);

export function orderTotals(o: Pick<OrderLike, 'discount' | 'items' | 'payments'>) {
  const gross = sum(o.items.map(lineTotal));
  const payable = gross - o.discount;
  const paid = sum(o.payments.map((p) => p.amount));
  return { gross, payable, paid, due: payable - paid };
}

export function customerDebt(orders: OrderLike[], customerId?: number) {
  return sum(
    orders
      .filter((o) => o.status === 'delivered' && (customerId === undefined || o.customerId === customerId))
      .map((o) => orderTotals(o).due),
  );
}

export function allocateFifo(orders: OrderLike[], amount: number) {
  const open = orders
    .filter((o) => o.status === 'delivered')
    .map((o) => ({ o, due: orderTotals(o).due }))
    .filter((x) => x.due > 0)
    .sort((a, b) => a.o.deliveryDate.localeCompare(b.o.deliveryDate) || a.o.id - b.o.id);
  const allocations: { orderId: number; amount: number }[] = [];
  let leftover = amount;
  for (const { o, due } of open) {
    if (leftover <= 0) break;
    const a = Math.min(due, leftover);
    allocations.push({ orderId: o.id, amount: a });
    leftover -= a;
  }
  return { allocations, leftover };
}

/**
 * Chia 1 khoản thu của khách: nợ cũ trong sổ ghi nợ riêng trước (đó là nợ có từ trước đơn),
 * phần còn lại trừ các đơn đã giao từ cũ đến mới. `leftover` > 0 = thu vượt tổng nợ.
 */
export function allocateCollection(orders: OrderLike[], ledgerBalance: number, amount: number) {
  const ledger = Math.min(Math.max(ledgerBalance, 0), amount);
  const { allocations, leftover } = allocateFifo(orders, amount - ledger);
  return { ledger, allocations, leftover };
}

// Chỉ dòng đơn vị Thiên (Makoto) mới là cây; Tiền Mượn, Tiền Điện... không tính vào số Thiên hay tồn kho.
export const isPlantItem = (it: { unit?: string }) => (it.unit ?? '').trim().toLowerCase() === 'thiên';

export function stockByVariety(moves: { varietyId: number; qty: number }[], orders: OrderLike[]) {
  const m = new Map<number, { onHand: number; reserved: number; available: number }>();
  const get = (id: number) => {
    let v = m.get(id);
    if (!v) m.set(id, (v = { onHand: 0, reserved: 0, available: 0 }));
    return v;
  };
  for (const mv of moves) get(mv.varietyId).onHand += mv.qty;
  for (const o of orders)
    for (const it of o.items.filter(isPlantItem)) {
      if (o.status === 'delivered') get(it.varietyId).onHand -= it.qty;
      else if (o.status === 'preorder') get(it.varietyId).reserved += it.qty;
    }
  for (const v of m.values()) v.available = v.onHand - v.reserved;
  return m;
}

// Cắm vỉ xong 14 ngày mới xuất được cho khách.
export const DAYS_TO_READY = 14;

/** Các đợt cắm chưa đủ ngày xuất, ngày sớm nhất trước. */
export function waitingBatches<M extends { date: string; varietyId: number; qty: number; kind: string }>(moves: M[], now: string) {
  return moves
    .filter((m) => m.kind === 'propagate' && m.qty > 0)
    .map((m) => {
      const ready = new Date(Date.parse(`${m.date}T00:00:00Z`) + DAYS_TO_READY * 86400_000).toISOString().slice(0, 10);
      return { ...m, ready, daysLeft: Math.round((Date.parse(ready) - Date.parse(now)) / 86400_000) };
    })
    .filter((b) => b.daysLeft > 0)
    .sort((a, b) => a.ready.localeCompare(b.ready));
}

export const expenseDue = (e: ExpenseLike) => e.total - sum(e.payments.map((p) => p.amount));

const inPeriod = (d: string, p: Period) => d >= p.from && d <= p.to;

/** Số dư từng vườn: dương là còn nợ, âm là đã trả dư. */
export function vendorBalances(expenses: ExpenseLike[], vendorPayments: VendorPaymentLike[]) {
  const m = new Map<number, number>();
  const add = (id: number, n: number) => m.set(id, (m.get(id) ?? 0) + n);
  for (const e of expenses) if (e.category === 'purchase') add(e.vendorId ?? 0, expenseDue(e));
  for (const x of vendorPayments) add(x.vendorId, -x.amount);
  return m;
}

// Tiền dư ở vườn này không bù được nợ vườn khác.
export const totalVendorDebt = (balances: Map<number, number>) => sum([...balances.values()].filter((n) => n > 0));

export function periodReport(p: Period, orders: OrderLike[], expenses: ExpenseLike[], vendorPayments: VendorPaymentLike[] = [], ledger: LedgerLike[] = []) {
  const sales = sum(
    orders.filter((o) => o.status === 'delivered' && inPeriod(o.deliveryDate, p)).map((o) => orderTotals(o).payable),
  );
  const cashIn = sum(
    orders
      .filter((o) => o.status !== 'cancelled')
      .flatMap((o) => o.payments)
      .filter((x) => inPeriod(x.date, p))
      .map((x) => x.amount),
  );
  // Khách trả nợ cũ (sổ ghi nợ riêng) cũng là tiền bán hàng thu về.
  const debtCollected = sum(ledger.filter((l) => l.kind === 'repay' && inPeriod(l.date, p)).map((l) => l.amount));
  const expenseByCategory: Record<Category, number> = { supply: 0, labor: 0, contractor: 0, other: 0, purchase: 0 };
  for (const e of expenses) if (inPeriod(e.date, p)) expenseByCategory[e.category] += e.total;
  const expenseTotal = sum(Object.values(expenseByCategory));
  return {
    sales, cashIn, debtCollected, expenseByCategory, expenseTotal,
    // Lời tính trên tiền khách đã trả, không tính phần khách còn nợ.
    profit: cashIn + debtCollected - expenseTotal,
    customerDebt: customerDebt(orders),
    payables: sum(expenses.map(expenseDue)),
    vendorDebt: totalVendorDebt(vendorBalances(expenses, vendorPayments)),
  };
}

export function monthlySales(year: number, orders: OrderLike[]) {
  const m = Array<number>(12).fill(0);
  for (const o of orders) {
    if (o.status !== 'delivered' || !o.deliveryDate.startsWith(`${year}-`)) continue;
    m[Number(o.deliveryDate.slice(5, 7)) - 1] += orderTotals(o).payable;
  }
  return m;
}

// Dòng tiền từng tháng trong kỳ: tiền thu theo ngày thanh toán, chi theo ngày chi.
// Lọc theo ngày trong kỳ (không chỉ theo tháng) để tháng đầu/cuối lệch kỳ không bị cộng dư.
export function monthlyFlow(p: Period, orders: OrderLike[], expenses: ExpenseLike[], ledger: LedgerLike[] = []) {
  const months: string[] = [];
  for (let m = p.from.slice(0, 7); m <= p.to.slice(0, 7); ) {
    months.push(m);
    const [y, mo] = m.split('-').map(Number);
    m = mo === 12 ? `${y + 1}-01` : `${y}-${String(mo + 1).padStart(2, '0')}`;
  }
  const idx = new Map(months.map((m, i) => [m, i]));
  const cashIn = months.map(() => 0);
  const expense = months.map(() => 0);
  for (const l of ledger) {
    const i = idx.get(l.date.slice(0, 7));
    if (l.kind === 'repay' && i !== undefined && inPeriod(l.date, p)) cashIn[i] += l.amount;
  }
  for (const o of orders)
    for (const x of o.status === 'cancelled' ? [] : o.payments) {
      const i = idx.get(x.date.slice(0, 7));
      if (i !== undefined && inPeriod(x.date, p)) cashIn[i] += x.amount;
    }
  for (const e of expenses) {
    const i = idx.get(e.date.slice(0, 7));
    if (i !== undefined && inPeriod(e.date, p)) expense[i] += e.total;
  }
  return { months, cashIn, expense };
}

export function familyBalance(entries: { kind: 'lend' | 'collect' | 'repay'; amount: number }[]) {
  return sum(entries.map((e) => (e.kind === 'repay' ? -e.amount : e.amount)));
}

export function customerTotalDebt(
  orders: OrderLike[],
  ledger: { customerId: number | null; kind: 'lend' | 'collect' | 'repay'; amount: number }[],
  customerId: number,
) {
  return customerDebt(orders, customerId) + familyBalance(ledger.filter((l) => l.customerId === customerId));
}

// Tổng "khách còn nợ" toàn cửa hàng: mọi đơn đã giao (kể cả khách lẻ, customer_id NULL)
// + số dư của tất cả sổ ghi nợ riêng. Không dùng tổng `customerOptions[].debt` vì nó
// bỏ sót nợ của đơn không gắn khách và sẽ lệch với báo cáo.
export function allCustomerDebt(
  orders: OrderLike[],
  ledger: { kind: 'lend' | 'collect' | 'repay'; amount: number }[],
) {
  return customerDebt(orders) + familyBalance(ledger);
}

export function lastDiscountPct(orders: OrderLike[], customerId: number) {
  const last = orders
    .filter((o) => o.customerId === customerId && o.status !== 'cancelled')
    .sort((a, b) => b.deliveryDate.localeCompare(a.deliveryDate) || b.id - a.id)[0];
  if (!last) return 0;
  const { gross } = orderTotals(last);
  return gross > 0 ? Math.round((last.discount / gross) * 10000) / 100 : 0;
}

export interface TimelineRow { date: string; label: string; note: string; orderId?: number; ledgerId?: number; paymentId?: number; plus: number; minus: number; balance: number }

/**
 * Sổ nợ chung của 1 khách theo ngày: đơn đã giao (+), tiền trả của đơn (−), sổ ghi nợ riêng (+/−).
 * Cùng ngày: dòng sổ riêng trước, rồi đơn, rồi tiền trả. Số dư dòng cuối = `customerTotalDebt`.
 */
export function debtTimeline(
  orders: (OrderLike & { payments: { date: string; amount: number; id?: number; note?: string }[] })[],
  ledger: { id: number; date: string; kind: 'lend' | 'collect' | 'repay'; item: string; amount: number; note?: string }[],
): TimelineRow[] {
  const rows: (Omit<TimelineRow, 'balance'> & { rank: number; seq: number })[] = [];
  for (const l of ledger) {
    const minus = l.kind === 'repay';
    rows.push({ date: l.date, label: l.item || (minus ? 'Trả nợ' : 'Ghi nợ'), note: l.note ?? '', ledgerId: l.id, plus: minus ? 0 : l.amount, minus: minus ? l.amount : 0, rank: minus ? 2 : 0, seq: l.id });
  }
  for (const o of orders.filter((x) => x.status === 'delivered')) {
    const t = orderTotals(o);
    rows.push({ date: o.deliveryDate, label: `Đơn #${o.id}`, note: '', orderId: o.id, plus: t.payable, minus: 0, rank: 1, seq: o.id });
    for (const p of o.payments) rows.push({ date: p.date, label: `Trả tiền đơn #${o.id}`, note: p.note ?? '', orderId: o.id, paymentId: p.id, plus: 0, minus: p.amount, rank: 2, seq: p.id ?? 0 });
  }
  rows.sort((a, b) => a.date.localeCompare(b.date) || a.rank - b.rank || a.seq - b.seq);
  let balance = 0;
  return rows.map(({ rank: _r, seq: _s, ...r }) => ({ ...r, balance: (balance += r.plus - r.minus) }));
}
