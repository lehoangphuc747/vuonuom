import { asc, desc } from 'drizzle-orm';
import * as s from '../db/schema';
import type { DB } from './db';
import { customerTotalDebt, familyBalance, lastDiscountPct, stockByVariety } from './calc';

export type OrderFull = typeof s.orders.$inferSelect & {
  items: (typeof s.orderItems.$inferSelect)[];
  payments: (typeof s.payments.$inferSelect)[];
};
export type ExpenseFull = typeof s.expenses.$inferSelect & { payments: (typeof s.expensePayments.$inferSelect)[] };
export type CustomerOption = { id: number; name: string; phone: string; address: string; debt: number; ledger: number; lastDiscountPct: number };
export type VarietyStock = Record<number, { onHand: number; reserved: number; available: number }>;

function groupBy<T, K>(xs: T[], key: (x: T) => K) {
  const m = new Map<K, T[]>();
  for (const x of xs) {
    const k = key(x);
    const arr = m.get(k);
    if (arr) arr.push(x); else m.set(k, [x]);
  }
  return m;
}

// ponytail: tải toàn bộ đơn rồi lọc trong JS — 1 người dùng, vài nghìn dòng là ổn.
// Khi > ~20k đơn thì chuyển sang lọc bằng SQL theo kỳ/khách.
export async function loadOrders(d: DB): Promise<OrderFull[]> {
  const [rows, items, pays] = await Promise.all([
    d.select().from(s.orders).orderBy(desc(s.orders.deliveryDate), desc(s.orders.id)),
    d.select().from(s.orderItems).orderBy(asc(s.orderItems.id)),
    d.select().from(s.payments).orderBy(asc(s.payments.date), asc(s.payments.id)),
  ]);
  return buildOrders(rows, items, pays);
}

function buildOrders(rows: (typeof s.orders.$inferSelect)[], items: (typeof s.orderItems.$inferSelect)[], pays: (typeof s.payments.$inferSelect)[]): OrderFull[] {
  const ib = groupBy(items, (i) => i.orderId);
  const pb = groupBy(pays, (p) => p.orderId);
  return rows.map((o) => ({ ...o, items: ib.get(o.id) ?? [], payments: pb.get(o.id) ?? [] }));
}

export async function loadExpenses(d: DB): Promise<ExpenseFull[]> {
  const [rows, pays] = await Promise.all([
    d.select().from(s.expenses).orderBy(desc(s.expenses.date), desc(s.expenses.id)),
    d.select().from(s.expensePayments).orderBy(asc(s.expensePayments.date)),
  ]);
  const pb = groupBy(pays, (p) => p.expenseId);
  return rows.map((e) => ({ ...e, payments: pb.get(e.id) ?? [] }));
}

export async function loadSettings(d: DB) {
  const rows = await d.select().from(s.settings);
  return Object.fromEntries(rows.map((r) => [r.key, r.value])) as Record<string, string>;
}

export async function customerOptions(d: DB, orders: OrderFull[]): Promise<CustomerOption[]> {
  const [cs, ledger] = await Promise.all([
    d.select().from(s.customers).orderBy(asc(s.customers.name)),
    d.select().from(s.familyLedger).orderBy(asc(s.familyLedger.id)),
  ]);
  return buildCustomers(cs, ledger, orders);
}

function buildCustomers(cs: (typeof s.customers.$inferSelect)[], ledger: (typeof s.familyLedger.$inferSelect)[], orders: OrderFull[]): CustomerOption[] {
  return cs.map((c) => ({
    id: c.id, name: c.name, phone: c.phone, address: c.address,
    debt: customerTotalDebt(orders, ledger, c.id),
    ledger: familyBalance(ledger.filter((l) => l.customerId === c.id)),
    lastDiscountPct: lastDiscountPct(orders, c.id),
  }));
}

// Mọi dữ liệu mà form đơn cần, trong MỘT lượt gọi D1 (batch) thay vì 3–4 lượt nối tiếp.
export async function loadFormData(d: DB) {
  const [rows, items, pays, cs, ledger, moves, varieties] = await d.batch([
    d.select().from(s.orders).orderBy(desc(s.orders.deliveryDate), desc(s.orders.id)),
    d.select().from(s.orderItems).orderBy(asc(s.orderItems.id)),
    d.select().from(s.payments).orderBy(asc(s.payments.date), asc(s.payments.id)),
    d.select().from(s.customers).orderBy(asc(s.customers.name)),
    d.select().from(s.familyLedger).orderBy(asc(s.familyLedger.id)),
    d.select().from(s.stockMoves).orderBy(asc(s.stockMoves.id)),
    d.select().from(s.varieties).orderBy(asc(s.varieties.name)),
  ]);
  const orders = buildOrders(rows, items, pays);
  const stock: VarietyStock = {};
  for (const [varietyId, x] of stockByVariety(moves, orders)) stock[varietyId] = x;
  return { orders, customers: buildCustomers(cs, ledger, orders), varieties, moves, stock };
}

// Tồn kho theo giống cho form đơn, dùng đúng công thức của trang Tồn kho.
export async function varietyStock(d: DB, orders: OrderFull[]): Promise<VarietyStock> {
  const moves = await d.select().from(s.stockMoves).orderBy(asc(s.stockMoves.id));
  const out: VarietyStock = {};
  for (const [varietyId, x] of stockByVariety(moves, orders)) out[varietyId] = x;
  return out;
}
