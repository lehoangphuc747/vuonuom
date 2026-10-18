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

// Quy định: 5 vỉ = 1 thiên (hiện chỉ có giống Makoto).
export const VI_PER_THIEN = 5;
export const thienFromVi = (vi: number) => vi / VI_PER_THIEN;

/**
 * Trạng thái thanh toán của 1 khoản chi (theo §3 của plan): "Đã thanh toán" khi
 * tổng các dòng `expense_payments` đã bằng `total`; trả một phần vẫn là chưa.
 * Dùng chung cho cắm vỉ / dọn vỉ / vật tư.
 */
export const isPaid = (e: { total: number; payments: { amount: number }[] }) =>
  e.payments.length > 0 && e.payments.reduce((a, p) => a + p.amount, 0) >= e.total;
