import { eq } from 'drizzle-orm';
import * as s from '../db/schema';
import type { DB } from './db';
import { today } from './format';

/**
 * Trạng thái thanh toán của 1 khoản chi: "Đã thanh toán" = có đúng 1 dòng
 * `expense_payments` bằng `total`; "Chưa thanh toán" = không có dòng nào.
 * Dùng chung cho cắm vỉ / dọn vỉ / vật tư.
 */
export async function setPaid(d: DB, expenseId: number, paid: boolean) {
  const [row] = await d.select({ total: s.expenses.total }).from(s.expenses).where(eq(s.expenses.id, expenseId));
  const stmts: any[] = [d.delete(s.expensePayments).where(eq(s.expensePayments.expenseId, expenseId))];
  if (paid && row) stmts.push(d.insert(s.expensePayments).values({ expenseId, date: today(), amount: row.total }));
  await d.batch(stmts as [any, ...any[]]);
}

export const isPaid = (e: { payments: { amount: number }[] }) => e.payments.length > 0;
