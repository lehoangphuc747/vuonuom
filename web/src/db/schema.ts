import { sqliteTable, integer, real, text } from 'drizzle-orm/sqlite-core';
import { sql } from 'drizzle-orm';

const id = () => integer('id').primaryKey({ autoIncrement: true });
const createdAt = () => text('created_at').notNull().default(sql`(datetime('now'))`);
const updatedAt = () => text('updated_at').notNull().default(sql`(datetime('now'))`);

export const varieties = sqliteTable('varieties', {
  id: id(),
  name: text('name').notNull().unique(),
  unit: text('unit').notNull().default('Thiên'),
  defaultPrice: integer('default_price').notNull().default(0),
  active: integer('active', { mode: 'boolean' }).notNull().default(true),
  createdAt: createdAt(), updatedAt: updatedAt(),
});

export const customers = sqliteTable('customers', {
  id: id(),
  name: text('name').notNull(),
  phone: text('phone').notNull().default(''),
  address: text('address').notNull().default(''),
  note: text('note').notNull().default(''),
  createdAt: createdAt(), updatedAt: updatedAt(),
});

export type OrderStatus = 'preorder' | 'delivered' | 'cancelled';

export const orders = sqliteTable('orders', {
  id: id(),
  status: text('status', { enum: ['preorder', 'delivered', 'cancelled'] }).notNull(),
  customerId: integer('customer_id').references(() => customers.id),
  shipName: text('ship_name').notNull().default(''),
  shipPhone: text('ship_phone').notNull().default(''),
  shipAddress: text('ship_address').notNull().default(''),
  orderDate: text('order_date').notNull(),
  deliveryDate: text('delivery_date').notNull(),
  discount: integer('discount').notNull().default(0),
  deliveryMethod: text('delivery_method', { enum: ['ship', 'pickup'] }).notNull().default('ship'),
  note: text('note').notNull().default(''),
  cancelledAt: text('cancelled_at'),
  cancelReason: text('cancel_reason').notNull().default(''),
  createdAt: createdAt(), updatedAt: updatedAt(),
});

export const orderItems = sqliteTable('order_items', {
  id: id(),
  orderId: integer('order_id').notNull().references(() => orders.id, { onDelete: 'cascade' }),
  varietyId: integer('variety_id').notNull().references(() => varieties.id),
  qty: real('qty').notNull(),
  unit: text('unit').notNull(),
  price: integer('price').notNull(),
});

export const payments = sqliteTable('payments', {
  id: id(),
  orderId: integer('order_id').notNull().references(() => orders.id, { onDelete: 'cascade' }),
  date: text('date').notNull(),
  amount: integer('amount').notNull(),
  method: text('method', { enum: ['cash', 'transfer'] }).notNull().default('cash'),
  note: text('note').notNull().default(''),
  createdAt: createdAt(),
});

export const stockMoves = sqliteTable('stock_moves', {
  id: id(),
  date: text('date').notNull(),
  varietyId: integer('variety_id').notNull().references(() => varieties.id),
  qty: real('qty').notNull(),
  kind: text('kind', { enum: ['import', 'propagate', 'adjust'] }).notNull(),
  note: text('note').notNull().default(''),
  // Liên kết mềm tới expenses (công cắm vỉ). Cố ý KHÔNG đặt khóa ngoại: khóa ngoại
  // sẽ làm hỏng batch "thay toàn bộ dữ liệu" của /api/backup (xem schema.test.ts).
  expenseId: integer('expense_id'),
  createdAt: createdAt(),
});

export type ExpenseCategory = 'supply' | 'labor' | 'contractor' | 'other' | 'purchase';

export const expenses = sqliteTable('expenses', {
  id: id(),
  category: text('category', { enum: ['supply', 'labor', 'contractor', 'other', 'purchase'] }).notNull(),
  date: text('date').notNull(),
  item: text('item').notNull(),
  qty: real('qty'),
  unit: text('unit').notNull().default(''),
  price: integer('price'),
  total: integer('total').notNull(),
  vendor: text('vendor').notNull().default(''),
  // Liên kết mềm tới vendors, cố ý không đặt khóa ngoại như stock_moves.expense_id.
  vendorId: integer('vendor_id'),
  note: text('note').notNull().default(''),
  createdAt: createdAt(), updatedAt: updatedAt(),
});

export const vendors = sqliteTable('vendors', {
  id: id(),
  name: text('name').notNull(),
  phone: text('phone').notNull().default(''),
  address: text('address').notNull().default(''),
  bankAccount: text('bank_account').notNull().default(''),
  note: text('note').notNull().default(''),
  createdAt: createdAt(),
});

// Tiền trả cho vườn không gắn với phiếu nào, kể cả trả trước khi lấy hàng.
export const vendorPayments = sqliteTable('vendor_payments', {
  id: id(),
  vendorId: integer('vendor_id').notNull(),
  date: text('date').notNull(),
  amount: integer('amount').notNull(),
  note: text('note').notNull().default(''),
  createdAt: createdAt(),
});

export const expensePayments = sqliteTable('expense_payments', {
  id: id(),
  expenseId: integer('expense_id').notNull().references(() => expenses.id, { onDelete: 'cascade' }),
  date: text('date').notNull(),
  amount: integer('amount').notNull(),
  note: text('note').notNull().default(''),
  createdAt: createdAt(),
});

export const familyLedger = sqliteTable('family_ledger', {
  id: id(),
  customerId: integer('customer_id').references(() => customers.id),
  date: text('date').notNull(),
  kind: text('kind', { enum: ['lend', 'collect', 'repay'] }).notNull(),
  item: text('item').notNull().default(''),
  qty: real('qty'),
  unit: text('unit').notNull().default(''),
  price: integer('price'),
  amount: integer('amount').notNull(),
  method: text('method').notNull().default(''),
  note: text('note').notNull().default(''),
  createdAt: createdAt(),
});

export const settings = sqliteTable('settings', {
  key: text('key').primaryKey(),
  value: text('value').notNull(),
});
