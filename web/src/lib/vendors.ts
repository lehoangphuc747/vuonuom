import { eq } from 'drizzle-orm';
import * as s from '../db/schema';
import type { DB } from './db';

// Cùng một vườn dù gõ khác chữ hoa/thường hay thừa khoảng trắng.
export const vendorKey = (name: string) => name.trim().replace(/\s+/g, ' ').toLowerCase();

export const findVendor = <T extends { name: string }>(list: T[], name: string) =>
  list.find((v) => vendorKey(v.name) === vendorKey(name));

/** Lấy vườn theo tên, chưa có thì tạo mới. */
export async function vendorIdByName(d: DB, name: string) {
  const hit = findVendor(await d.select().from(s.vendors), name);
  if (hit) return hit.id;
  const [v] = await d.insert(s.vendors).values({ name: name.trim().replace(/\s+/g, ' ') }).returning({ id: s.vendors.id });
  return v.id;
}

export const vendorById = async (d: DB, id: number) =>
  (await d.select().from(s.vendors).where(eq(s.vendors.id, id)))[0];
