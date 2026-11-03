import type { APIRoute } from 'astro';
import { env } from 'cloudflare:workers';

// Thứ tự cha → con: nhập theo thứ tự này, xóa theo thứ tự ngược lại (khóa ngoại).
export const TABLES = [
  'settings', 'varieties', 'customers', 'orders', 'order_items', 'payments',
  'stock_moves', 'expenses', 'expense_payments', 'family_ledger', 'vendors', 'vendor_payments',
] as const;
// File sao lưu cũ chưa có các bảng này.
const OPTIONAL: readonly string[] = ['vendors', 'vendor_payments'];

const json = (data: unknown, status = 200) =>
  new Response(JSON.stringify(data), { status, headers: { 'Content-Type': 'application/json; charset=utf-8' } });

export const GET: APIRoute = async () => {
  const out: Record<string, unknown[]> = {};
  for (const t of TABLES) out[t] = (await env.DB.prepare(`SELECT * FROM ${t}`).all()).results;
  return json(out);
};

// Thay TOÀN BỘ dữ liệu bằng nội dung gửi lên, trong một batch (lỗi thì không đổi gì).
export const POST: APIRoute = async ({ request }) => {
  let data: Record<string, Record<string, unknown>[]>;
  try {
    data = await request.json();
  } catch {
    return json({ error: 'File không đọc được.' }, 400);
  }
  const missing = TABLES.filter((t) => !OPTIONAL.includes(t) && !Array.isArray(data[t]));
  if (missing.length) return json({ error: `File thiếu sheet: ${missing.join(', ')}` }, 400);

  const stmts: D1PreparedStatement[] = [...TABLES].reverse().map((t) => env.DB.prepare(`DELETE FROM ${t}`));
  for (const t of TABLES) {
    const cols = new Set(
      ((await env.DB.prepare(`PRAGMA table_info(${t})`).all()).results as { name: string }[]).map((c) => c.name),
    );
    for (const [i, row] of (data[t] ?? []).entries()) {
      const keys = Object.keys(row).filter((k) => row[k] !== '' && row[k] !== null && row[k] !== undefined);
      const bad = keys.find((k) => !cols.has(k));
      if (bad) return json({ error: `Sheet "${t}" dòng ${i + 2}: cột lạ "${bad}".` }, 400);
      if (!keys.length) continue;
      stmts.push(
        env.DB.prepare(`INSERT INTO ${t} (${keys.join(', ')}) VALUES (${keys.map(() => '?').join(', ')})`)
          .bind(...keys.map((k) => row[k] as string | number)),
      );
    }
  }
  try {
    await env.DB.batch(stmts);
  } catch (e) {
    return json({ error: `Nhập thất bại, dữ liệu cũ giữ nguyên. Chi tiết: ${(e as Error).message}` }, 400);
  }
  return json({ ok: true, rows: stmts.length - TABLES.length });
};
