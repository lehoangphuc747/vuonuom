import { eq, sql } from 'drizzle-orm';
import * as s from '../db/schema';
import type { DB } from './db';
import { orderTotals } from './calc';
import { toInt, toQty, today } from './format';

export type OrderInput = {
  status: 'preorder' | 'delivered';
  customerId: number | null;
  newCustomer: boolean;
  shipName: string; shipPhone: string; shipAddress: string;
  orderDate: string; deliveryDate: string;
  deliveryMethod: 'ship' | 'pickup';
  note: string;
  discountMode: 'pct' | 'vnd';
  discountValue: string;
  discount: number;
  deposit: number;
  depositMethod: 'cash' | 'transfer';
  /** Nợ cũ ghi thêm cho khách (khách mới hoặc khách đã có) — vào sổ ghi nợ riêng, không phải doanh thu. */
  opening: number;
  items: { varietyId: number; qty: number; unit: string; price: number }[];
};

const str = (f: FormData, k: string) => String(f.get(k) ?? '').trim();

export function parseOrderForm(f: FormData, status: 'preorder' | 'delivered', isEdit: boolean) {
  const errors: string[] = [];
  const vIds = f.getAll('variety_id'), qtys = f.getAll('qty'), units = f.getAll('unit'), prices = f.getAll('price');
  const items = vIds
    .map((v, i) => ({ varietyId: toInt(v), qty: toQty(qtys[i]), unit: String(units[i] ?? '').trim(), price: toInt(prices[i]) }))
    .filter((it) => it.varietyId > 0 && it.qty > 0);
  const rawCustomer = str(f, 'customer_id');
  const shipName = str(f, 'ship_name');
  const legacyNew = rawCustomer === 'new';
  const typedId = toInt(rawCustomer);
  const nameIsWalkIn = !shipName || shipName.toLowerCase() === 'khách lẻ';
  const newCustomer = legacyNew || (typedId <= 0 && !nameIsWalkIn);
  const customerId = !newCustomer && typedId > 0 ? typedId : null;
  const isWalkIn = customerId === null && !newCustomer;
  const opening = isEdit ? 0 : toInt(f.get('opening'));
  const discountMode = str(f, 'discount_mode') === 'vnd' ? 'vnd' : 'pct';
  const discountValue = str(f, 'discount_value');
  const { gross } = orderTotals({ discount: 0, items, payments: [] });
  const discount = discountMode === 'pct' ? Math.round((gross * toQty(discountValue)) / 100) : toInt(discountValue);
  const deposit = toInt(f.get('deposit'));
  const payable = gross - discount;
  const d0 = today();

  const input: OrderInput = {
    status, customerId, newCustomer, shipName,
    shipPhone: str(f, 'ship_phone'), shipAddress: str(f, 'ship_address'),
    orderDate: str(f, 'order_date') || d0, deliveryDate: str(f, 'delivery_date') || d0,
    deliveryMethod: str(f, 'delivery_method') === 'pickup' ? 'pickup' : 'ship',
    note: str(f, 'note'), discountMode, discountValue, discount, deposit,
    depositMethod: str(f, 'deposit_method') === 'transfer' ? 'transfer' : 'cash',
    opening,
    items,
  };

  // Khách mới + công nợ cũ + không có sản phẩm = chỉ lưu khách và nợ cũ (hợp lệ).
  const onlyOpening = opening > 0 && !isEdit;
  if (items.length === 0 && !onlyOpening) errors.push('Phải có ít nhất 1 loại giống với số lượng > 0.');
  if (opening < 0) errors.push('Công nợ cũ không được âm.');
  if (opening > 0 && isWalkIn) errors.push('Chọn hoặc nhập tên khách để ghi nợ cũ (khách lẻ không có công nợ).');
  if (newCustomer && !shipName) errors.push('Nhập tên khách mới.');
  if (discount < 0 || discount > gross) errors.push('Giảm giá không được lớn hơn tổng tiền hàng.');
  if (status === 'preorder' && isWalkIn) errors.push('Đặt trước phải chọn hoặc nhập khách hàng.');
  if (!isEdit) {
    if (deposit > payable) errors.push('Tiền cọc / đã trả không được lớn hơn số phải trả.');
    if (status === 'delivered' && isWalkIn && items.length > 0 && deposit !== payable) errors.push('Khách lẻ phải thanh toán đủ 100%.');
  }
  return { input, errors };
}

async function resolveCustomer(d: DB, input: OrderInput) {
  if (!input.newCustomer) return input.customerId;
  const [c] = await d.insert(s.customers)
    .values({ name: input.shipName, phone: input.shipPhone, address: input.shipAddress })
    .returning({ id: s.customers.id });
  return c.id;
}

const orderRow = (input: OrderInput, customerId: number | null) => ({
  status: input.status, customerId,
  shipName: input.shipName, shipPhone: input.shipPhone, shipAddress: input.shipAddress,
  orderDate: input.orderDate, deliveryDate: input.deliveryDate, deliveryMethod: input.deliveryMethod,
  note: input.note, discount: input.discount,
});

export type OrderResult = { orderId: number | null; customerId: number | null };

export async function createOrder(d: DB, input: OrderInput): Promise<OrderResult> {
  const customerId = await resolveCustomer(d, input);
  // Nợ cũ ghi thêm → sổ ghi nợ riêng của khách.
  if (input.opening > 0 && customerId)
    await d.insert(s.familyLedger).values({
      customerId, date: input.deliveryDate, kind: 'lend', item: 'Nợ cũ', amount: input.opening,
    });
  // Chỉ lưu khách + nợ cũ, không có sản phẩm → không tạo đơn.
  if (input.items.length === 0) return { orderId: null, customerId };
  // Một batch = một transaction D1. Món & cọc trỏ vào đơn vừa chèn qua max(id).
  // ponytail: max(id) an toàn vì chỉ 1 người dùng; nhiều người ghi đồng thời thì đổi sang id sinh trước.
  const newId = sql`(SELECT max(id) FROM orders)`;
  const stmts: any[] = [
    d.insert(s.orders).values(orderRow(input, customerId)),
    ...input.items.map((it) => d.insert(s.orderItems).values({ ...it, orderId: newId })),
  ];
  if (input.deposit > 0)
    stmts.push(d.insert(s.payments).values({
      orderId: newId, date: input.orderDate, amount: input.deposit, method: input.depositMethod,
      note: input.status === 'preorder' ? 'Tiền cọc' : 'Thanh toán khi giao',
    }));
  await d.batch(stmts as [any, ...any[]]);
  const [row] = await d.select({ id: sql<number>`max(id)` }).from(s.orders);
  return { orderId: row.id, customerId };
}

export async function updateOrder(d: DB, id: number, input: OrderInput) {
  const customerId = await resolveCustomer(d, input);
  await d.batch([
    d.update(s.orders).set({ ...orderRow(input, customerId), updatedAt: sql`(datetime('now'))` }).where(eq(s.orders.id, id)),
    d.delete(s.orderItems).where(eq(s.orderItems.orderId, id)),
    ...input.items.map((it) => d.insert(s.orderItems).values({ ...it, orderId: id })),
  ] as [any, ...any[]]);
}
