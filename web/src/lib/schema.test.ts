import { describe, it, expect } from 'vitest';
import { getTableConfig } from 'drizzle-orm/sqlite-core';
import { stockMoves } from '../db/schema';

const tableName = (t: unknown) => (t as { [k: symbol]: string })[Symbol.for('drizzle:Name')];

// `/api/backup` (POST) thay toàn bộ dữ liệu trong 1 batch: DELETE theo thứ tự ngược
// TABLES, INSERT theo thứ tự TABLES. TABLES xếp `stock_moves` TRƯỚC `expenses`, nên
// nếu `stock_moves.expense_id` là khóa ngoại trỏ về `expenses` thì batch đó vi phạm
// khóa ngoại (D1 bật foreign_keys) → xuất/nhập Excel hỏng ngay khi có 1 dòng cắm vỉ.
// Vì vậy `expense_id` phải là cột số liên kết mềm, KHÔNG phải khóa ngoại.
describe('stock_moves.expense_id', () => {
  it('là liên kết số thường, không phải khóa ngoại (giữ được nhập lại từ Excel)', () => {
    const toExpenses = getTableConfig(stockMoves).foreignKeys
      .some((fk) => tableName(fk.reference().foreignTable) === 'expenses');
    expect(toExpenses).toBe(false);
  });

  it('vẫn giữ khóa ngoại tới varieties', () => {
    const toVarieties = getTableConfig(stockMoves).foreignKeys
      .some((fk) => tableName(fk.reference().foreignTable) === 'varieties');
    expect(toVarieties).toBe(true);
  });
});
