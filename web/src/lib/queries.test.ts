import { describe, it, expect } from 'vitest';
import { varietyStock, type OrderFull } from './queries';
import type { DB } from './db';

// varietyStock chỉ cần select().from().orderBy() trả stock_moves.
const fakeDb = (moves: { varietyId: number; qty: number }[]) =>
  ({ select: () => ({ from: () => ({ orderBy: async () => moves }) }) }) as unknown as DB;

describe('varietyStock', () => {
  it('tồn = nhập − đã giao, đặt trước giữ chỗ', async () => {
    const orders = [
      { status: 'delivered', items: [{ varietyId: 1, qty: 30, unit: 'Thiên' }] },
      { status: 'preorder', items: [{ varietyId: 1, qty: 10, unit: 'Thiên' }] },
    ] as unknown as OrderFull[];
    const stock = await varietyStock(fakeDb([{ varietyId: 1, qty: 100 }]), orders);
    expect(stock[1]).toEqual({ onHand: 70, reserved: 10, available: 60 });
  });
});
