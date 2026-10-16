import type { APIRoute } from 'astro';
import { desc } from 'drizzle-orm';
import { db } from '../lib/db';
import * as s from '../db/schema';

const esc = (v: unknown) => `"${String(v ?? '').replace(/"/g, '""')}"`;

export const GET: APIRoute = async () => {
  const d = db();
  const [moves, vs] = await Promise.all([
    d.select().from(s.stockMoves).orderBy(desc(s.stockMoves.date)),
    d.select().from(s.varieties),
  ]);
  const vname = new Map(vs.map((v) => [v.id, v.name]));
  const lines = [['Ngày', 'Loại giống', 'Loại', 'Số lượng', 'Ghi chú'], ...moves.map((m) => [m.date, vname.get(m.varietyId), m.kind, m.qty, m.note])];
  // BOM để Excel đọc đúng tiếng Việt
  return new Response('﻿' + lines.map((l) => l.map(esc).join(',')).join('\r\n'), {
    headers: { 'Content-Type': 'text/csv; charset=utf-8', 'Content-Disposition': 'attachment; filename="lich-su-ton-kho.csv"' },
  });
};
