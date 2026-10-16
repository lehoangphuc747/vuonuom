# Vườn Ươm Web Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Web app quản lý vườn ươm (giao hàng, đặt trước, hóa đơn, công nợ, tồn kho, chi phí, sổ Ba mẹ, báo cáo, in phiếu) thay file Excel VBA.

**Architecture:** Một project Astro SSR chạy trên Cloudflare Workers, dữ liệu ở D1 qua Drizzle. Mỗi trang Astro tự xử lý POST của form mình (không có tầng API riêng), mọi phép tính tiền/kho nằm trong `src/lib/calc.ts` (hàm thuần, có test). JS phía trình duyệt chỉ dùng cho form nhiều dòng và tự điền khách.

**Tech Stack:** Astro 7, @astrojs/cloudflare 14, Cloudflare D1, drizzle-orm 0.45 / drizzle-kit 0.31, Tailwind 4, zod 4, vitest 5, wrangler 4. Chart.js 4 qua CDN.

**Spec:** `docs/superpowers/specs/2026-10-16-vuonuom-web-design.md` — đọc trước khi làm.

## Global Constraints

- Thư mục project: `D:\Vibe Coding\VuonUom\web`. Repo git ở `D:\Vibe Coding\VuonUom`.
- Toàn bộ chữ trên giao diện là **tiếng Việt có dấu đầy đủ**.
- Tiền = số nguyên VNĐ. Ngày = text `YYYY-MM-DD`. Hiển thị tiền `1.200.000`, ngày `dd/mm/yyyy`.
- Không thêm dependency ngoài danh sách Tech Stack. Không Preact/React — JS thường trong `<script>` của Astro.
- Đọc binding Cloudflare bằng `import { env } from 'cloudflare:workers'`. Nếu bản adapter cài về không hỗ trợ, đọc `node_modules/@astrojs/cloudflare/README.md` và dùng cách nó chỉ — sửa duy nhất trong `src/lib/db.ts` và `src/middleware.ts`.
- **Chỉ chạy local** (`--local`). KHÔNG chạy `wrangler login`, `wrangler deploy`, `wrangler d1 create`, hay bất kỳ lệnh nào chạm tài khoản Cloudflare. Task 13 (deploy) để người khác làm.
- Mọi task kết thúc bằng: `npx vitest run` pass + `npm run build` pass + commit.
- Nếu một bước không chạy đúng như plan (API thư viện khác), sửa tối thiểu cho chạy, ghi lại lý do trong commit message. Không tự ý mở rộng phạm vi.
- Commit message kết thúc bằng dòng: `Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>`

## File Structure

```
.gitignore
web/
  astro.config.mjs
  wrangler.jsonc
  drizzle.config.ts
  package.json
  migrations/                     # sinh bởi drizzle-kit + 1 file seed
  scripts/smoke.sh                # curl kiểm tra các trang
  scripts/import_vattu.py         # chuyển sheet "Vật tư" cũ
  src/
    env.d.ts
    middleware.ts                 # chặn email không phải chủ
    styles/global.css
    layouts/Layout.astro
    db/schema.ts                  # nguồn sự thật của bảng
    lib/db.ts                     # db() → Drizzle client
    lib/calc.ts  + calc.test.ts   # toàn bộ phép tính tiền/kho/báo cáo
    lib/lunar.ts + lunar.test.ts  # dương → âm lịch
    lib/format.ts + format.test.ts# tiền, ngày, parse số
    lib/queries.ts                # load dữ liệu từ D1 thành dạng calc dùng
    lib/orders.ts                 # parse + lưu form đơn hàng
    components/OrderForm.astro    # form tạo/sửa đơn (giao ngay & đặt trước)
    components/Money.astro
    pages/
      index.astro
      giao-hang/moi.astro
      dat-truoc/index.astro
      dat-truoc/moi.astro
      hoa-don/index.astro
      hoa-don/[id].astro
      hoa-don/[id]/in.astro
      khach-hang/index.astro
      khach-hang/[id].astro
      ton-kho.astro
      ton-kho.csv.ts
      chi-phi.astro
      ba-me.astro
      bao-cao.astro
      cai-dat.astro
```

---

### Task 1: Khung project + git

**Files:**
- Create: `.gitignore`, `web/*` (scaffold), `web/src/styles/global.css`, `web/src/layouts/Layout.astro`, `web/src/pages/index.astro`

**Interfaces:**
- Produces: `Layout.astro` với prop `title: string`; các class CSS `btn`, `btn-primary`, `btn-danger`, `input`, `card`, `tbl` dùng ở mọi trang sau.

- [ ] **Step 1: git init ở thư mục gốc**

```bash
cd "D:/Vibe Coding/VuonUom"
git init
```

Tạo `D:\Vibe Coding\VuonUom\.gitignore`:

```
node_modules/
dist/
.wrangler/
.astro/
*.xlsm
Backup/
.dev.vars
```

- [ ] **Step 2: Scaffold Astro cho Cloudflare Workers**

```bash
cd "D:/Vibe Coding/VuonUom"
npm create cloudflare@latest web -- --framework=astro --platform=workers --no-deploy --no-git
```

Nếu prompt hỏi template → chọn "Empty"/"minimal"; hỏi TypeScript → "strict". Sau đó:

```bash
cd web
npx astro add tailwind --yes
npm i drizzle-orm zod
npm i -D drizzle-kit vitest
```

- [ ] **Step 3: Cấu hình `astro.config.mjs`**

Đảm bảo có `output: 'server'` và adapter cloudflare (scaffold thường đã có). Nội dung mong muốn:

```js
// @ts-check
import { defineConfig } from 'astro/config';
import cloudflare from '@astrojs/cloudflare';
import tailwindcss from '@tailwindcss/vite';

export default defineConfig({
  output: 'server',
  adapter: cloudflare(),
  vite: { plugins: [tailwindcss()] },
});
```

Giữ nguyên các option khác scaffold tạo ra nếu có (vd `platformProxy`).

- [ ] **Step 4: Thêm D1 binding vào `wrangler.jsonc`**

Giữ nội dung scaffold, thêm/sửa:

```jsonc
{
  "name": "vuonuom",
  "workers_dev": false,
  "d1_databases": [
    { "binding": "DB", "database_name": "vuonuom", "database_id": "local-placeholder", "migrations_dir": "migrations" }
  ]
}
```

Rồi chạy `npx wrangler types` để sinh type `Env` (có `DB: D1Database`).

- [ ] **Step 5: CSS chung `src/styles/global.css`**

```css
@import "tailwindcss";

@layer components {
  .btn { @apply inline-flex items-center justify-center gap-1 rounded-lg border border-stone-300 bg-white px-3 py-2 text-sm font-medium hover:bg-stone-100 active:bg-stone-200; }
  .btn-primary { @apply border-green-700 bg-green-700 text-white hover:bg-green-800; }
  .btn-danger { @apply border-red-600 bg-white text-red-700 hover:bg-red-50; }
  .input { @apply w-full rounded-lg border border-stone-300 bg-white px-3 py-2 text-base focus:border-green-700 focus:outline-none; }
  .label { @apply mb-1 block text-sm font-medium text-stone-600; }
  .card { @apply rounded-xl border border-stone-200 bg-white p-4 shadow-sm; }
  .tbl { @apply w-full text-sm; }
  .tbl th { @apply border-b border-stone-200 px-2 py-2 text-left font-semibold text-stone-600; }
  .tbl td { @apply border-b border-stone-100 px-2 py-2 align-top; }
  .err { @apply rounded-lg border border-red-300 bg-red-50 p-3 text-sm text-red-800; }
}
```

- [ ] **Step 6: `src/layouts/Layout.astro`**

```astro
---
import '../styles/global.css';
interface Props { title: string }
const { title } = Astro.props;
const nav: [string, string][] = [
  ['/', 'Trang chủ'], ['/giao-hang/moi', 'Giao hàng'], ['/dat-truoc', 'Đặt trước'],
  ['/hoa-don', 'Hóa đơn'], ['/khach-hang', 'Khách hàng'], ['/ton-kho', 'Tồn kho'],
  ['/chi-phi', 'Chi phí'], ['/ba-me', 'Ba mẹ'], ['/bao-cao', 'Báo cáo'], ['/cai-dat', 'Cài đặt'],
];
const path = Astro.url.pathname;
const active = (h: string) => (h === '/' ? path === '/' : path.startsWith(h.split('/').slice(0, 2).join('/')));
---
<!doctype html>
<html lang="vi">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>{title} · Vườn Ươm</title>
  </head>
  <body class="min-h-screen bg-stone-50 text-stone-900">
    <nav class="overflow-x-auto bg-green-800 text-white print:hidden">
      <div class="flex gap-1 whitespace-nowrap px-2 py-2 text-sm">
        {nav.map(([h, l]) => <a href={h} class:list={['rounded px-3 py-2', active(h) && 'bg-green-950']}>{l}</a>)}
      </div>
    </nav>
    <main class="mx-auto max-w-5xl p-4 print:max-w-none print:p-0">
      <h1 class="mb-4 text-xl font-bold print:hidden">{title}</h1>
      <slot />
    </main>
  </body>
</html>
```

- [ ] **Step 7: Trang chủ tạm `src/pages/index.astro`**

```astro
---
import Layout from '../layouts/Layout.astro';
---
<Layout title="Trang chủ"><p class="card">Đang xây dựng.</p></Layout>
```

- [ ] **Step 8: Thêm script test vào `package.json`**

Trong `"scripts"` thêm `"test": "vitest run"`.

- [ ] **Step 9: Kiểm tra build + dev**

```bash
npm run build
```
Expected: build thành công, không lỗi.

Chạy `npx astro dev --port 4321` ở background, `curl -s -o /dev/null -w "%{http_code}" http://localhost:4321/` → `200`. Tắt dev server.

- [ ] **Step 10: Commit**

```bash
cd "D:/Vibe Coding/VuonUom"
git add .gitignore web docs vba-src vba-patch
git commit -m "chore: scaffold Astro + Cloudflare project

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 2: Schema D1 + migration + seed

**Files:**
- Create: `web/src/db/schema.ts`, `web/drizzle.config.ts`, `web/src/lib/db.ts`, `web/migrations/*`

**Interfaces:**
- Produces: các bảng Drizzle export từ `schema.ts`: `varieties, customers, orders, orderItems, payments, stockMoves, expenses, expensePayments, familyLedger, settings`. Kiểu `DB` và hàm `db(): DB` từ `lib/db.ts`.

- [ ] **Step 1: `src/db/schema.ts`**

```ts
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
  createdAt: createdAt(),
});

export type ExpenseCategory = 'supply' | 'labor' | 'contractor' | 'other';

export const expenses = sqliteTable('expenses', {
  id: id(),
  category: text('category', { enum: ['supply', 'labor', 'contractor', 'other'] }).notNull(),
  date: text('date').notNull(),
  item: text('item').notNull(),
  qty: real('qty'),
  unit: text('unit').notNull().default(''),
  price: integer('price'),
  total: integer('total').notNull(),
  vendor: text('vendor').notNull().default(''),
  note: text('note').notNull().default(''),
  createdAt: createdAt(), updatedAt: updatedAt(),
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
```

- [ ] **Step 2: `drizzle.config.ts`**

```ts
import { defineConfig } from 'drizzle-kit';
export default defineConfig({ dialect: 'sqlite', schema: './src/db/schema.ts', out: './migrations' });
```

- [ ] **Step 3: Sinh migration**

```bash
cd "D:/Vibe Coding/VuonUom/web"
npx drizzle-kit generate --name init
npx drizzle-kit generate --custom --name seed
```

Expected: `migrations/0000_init.sql` (CREATE TABLE ×10) và `migrations/0001_seed.sql` rỗng.

- [ ] **Step 4: Ghi nội dung seed vào `migrations/0001_seed.sql`**

```sql
INSERT INTO settings (key, value) VALUES
  ('farm_name', 'Hồng Phúc Farm – Vườn Ươm Cúc Makoto'),
  ('farm_phone', '0975805211'),
  ('farm_address', 'Ka Đô - Lâm Đồng'),
  ('bank_name', 'Vietcombank'),
  ('bank_code', 'VCB'),
  ('bank_account', '0561000622321'),
  ('bank_holder', 'Hoa Hồng Phúc'),
  ('thank_you', 'Cảm ơn quý khách đã tin tưởng và ủng hộ!');
--> statement-breakpoint
INSERT INTO varieties (name, unit, default_price) VALUES ('Makoto', 'Thiên', 190000);
```

- [ ] **Step 5: Áp migration vào D1 local**

```bash
npx wrangler d1 migrations apply vuonuom --local
npx wrangler d1 execute vuonuom --local --command "SELECT key FROM settings"
```
Expected: 8 dòng key.

- [ ] **Step 6: `src/lib/db.ts`**

```ts
import { drizzle } from 'drizzle-orm/d1';
import { env } from 'cloudflare:workers';
import * as schema from '../db/schema';

export const db = () => drizzle(env.DB, { schema });
export type DB = ReturnType<typeof db>;
```

- [ ] **Step 7: Build + commit**

```bash
npm run build
cd .. && git add web && git commit -m "feat: D1 schema, migrations, seed

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 3: `calc.ts` — toàn bộ phép tính (TDD)

**Files:**
- Create: `web/src/lib/calc.ts`, `web/src/lib/calc.test.ts`

**Interfaces:**
- Produces (các trang sau gọi đúng tên này):
  - `type OrderLike = { id: number; customerId: number | null; status: 'preorder'|'delivered'|'cancelled'; deliveryDate: string; discount: number; items: { varietyId: number; qty: number; price: number }[]; payments: { date: string; amount: number }[] }`
  - `lineTotal(i: {qty:number; price:number}): number`
  - `sum(xs: number[]): number`
  - `orderTotals(o): { gross: number; payable: number; paid: number; due: number }`
  - `customerDebt(orders: OrderLike[], customerId?: number): number`
  - `allocateFifo(orders: OrderLike[], amount: number): { allocations: {orderId:number; amount:number}[]; leftover: number }`
  - `stockByVariety(moves: {varietyId:number; qty:number}[], orders: OrderLike[]): Map<number, {onHand:number; reserved:number; available:number}>`
  - `type ExpenseLike = { category: 'supply'|'labor'|'contractor'|'other'; date: string; total: number; payments: { amount: number }[] }`
  - `expenseDue(e: ExpenseLike): number`
  - `periodReport(p: {from:string; to:string}, orders: OrderLike[], expenses: ExpenseLike[])` → `{ sales, cashIn, expenseByCategory: Record<category, number>, expenseTotal, profit, customerDebt, payables }`
  - `monthlySales(year: number, orders: OrderLike[]): number[]` (12 phần tử)
  - `familyBalance(entries: {kind:'lend'|'collect'|'repay'; amount:number}[]): number`
  - `lastDiscountPct(orders: OrderLike[], customerId: number): number`

- [ ] **Step 1: Viết test `src/lib/calc.test.ts`**

```ts
import { describe, it, expect } from 'vitest';
import {
  orderTotals, customerDebt, allocateFifo, stockByVariety, periodReport,
  monthlySales, familyBalance, expenseDue, lastDiscountPct, type OrderLike,
} from './calc';

const o = (p: Partial<OrderLike> & { id: number }): OrderLike => ({
  customerId: 1, status: 'delivered', deliveryDate: '2026-03-01', discount: 0, items: [], payments: [], ...p,
});

describe('orderTotals', () => {
  it('tính tổng, giảm giá, đã trả, còn nợ', () => {
    const t = orderTotals(o({ id: 1, discount: 100_000,
      items: [{ varietyId: 1, qty: 10, price: 190_000 }, { varietyId: 1, qty: 0.5, price: 100_000 }],
      payments: [{ date: '2026-03-01', amount: 500_000 }, { date: '2026-03-05', amount: 300_000 }] }));
    expect(t).toEqual({ gross: 1_950_000, payable: 1_850_000, paid: 800_000, due: 1_050_000 });
  });
});

describe('customerDebt', () => {
  const orders = [
    o({ id: 1, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
    o({ id: 2, items: [{ varietyId: 1, qty: 1, price: 2_000 }], payments: [{ date: '2026-03-02', amount: 500 }] }),
    o({ id: 3, status: 'cancelled', items: [{ varietyId: 1, qty: 1, price: 9_000 }] }),
    o({ id: 4, status: 'preorder', items: [{ varietyId: 1, qty: 1, price: 9_000 }] }),
    o({ id: 5, customerId: 2, items: [{ varietyId: 1, qty: 1, price: 7_000 }] }),
  ];
  it('chỉ cộng đơn đã giao của đúng khách', () => expect(customerDebt(orders, 1)).toBe(2_500));
  it('không truyền khách → tổng tất cả', () => expect(customerDebt(orders)).toBe(9_500));
});

describe('allocateFifo', () => {
  const orders = [
    o({ id: 2, deliveryDate: '2026-02-01', items: [{ varietyId: 1, qty: 1, price: 3_000 }] }),
    o({ id: 1, deliveryDate: '2026-01-01', items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
    o({ id: 3, deliveryDate: '2026-03-01', items: [{ varietyId: 1, qty: 1, price: 5_000 }] }),
  ];
  it('trả đơn cũ nhất trước', () => {
    expect(allocateFifo(orders, 2_500)).toEqual({
      allocations: [{ orderId: 1, amount: 1_000 }, { orderId: 2, amount: 1_500 }], leftover: 0 });
  });
  it('trả dư → leftover', () => expect(allocateFifo(orders, 10_000).leftover).toBe(1_000));
});

describe('stockByVariety', () => {
  it('nhập − đã giao, bỏ đơn hủy, đặt trước là giữ chỗ', () => {
    const s = stockByVariety(
      [{ varietyId: 1, qty: 100 }, { varietyId: 1, qty: 20 }, { varietyId: 1, qty: -5 }],
      [
        o({ id: 1, items: [{ varietyId: 1, qty: 30, price: 1 }] }),
        o({ id: 2, status: 'cancelled', items: [{ varietyId: 1, qty: 50, price: 1 }] }),
        o({ id: 3, status: 'preorder', items: [{ varietyId: 1, qty: 10, price: 1 }] }),
      ]);
    expect(s.get(1)).toEqual({ onHand: 85, reserved: 10, available: 75 });
  });
});

describe('periodReport', () => {
  it('không cộng trùng doanh thu', () => {
    const orders = [
      o({ id: 1, deliveryDate: '2026-03-10', discount: 1_000, items: [{ varietyId: 1, qty: 1, price: 10_000 }],
        payments: [{ date: '2026-02-20', amount: 4_000 }, { date: '2026-03-10', amount: 5_000 }] }),
      o({ id: 2, status: 'preorder', deliveryDate: '2026-04-01', items: [{ varietyId: 1, qty: 1, price: 8_000 }],
        payments: [{ date: '2026-03-15', amount: 2_000 }] }),
    ];
    const expenses = [
      { category: 'supply' as const, date: '2026-03-01', total: 3_000, payments: [{ amount: 1_000 }] },
      { category: 'labor' as const, date: '2026-03-31', total: 1_000, payments: [] },
      { category: 'other' as const, date: '2026-04-01', total: 99_000, payments: [{ amount: 99_000 }] },
    ];
    const r = periodReport({ from: '2026-03-01', to: '2026-03-31' }, orders, expenses);
    expect(r.sales).toBe(9_000);
    expect(r.cashIn).toBe(7_000);
    expect(r.expenseByCategory).toEqual({ supply: 3_000, labor: 1_000, contractor: 0, other: 0 });
    expect(r.expenseTotal).toBe(4_000);
    expect(r.profit).toBe(5_000);
    expect(r.customerDebt).toBe(0);
    expect(r.payables).toBe(3_000);
  });
});

describe('monthlySales', () => {
  it('12 tháng, chỉ đơn đã giao trong năm', () => {
    const m = monthlySales(2026, [
      o({ id: 1, deliveryDate: '2026-01-05', items: [{ varietyId: 1, qty: 1, price: 100 }] }),
      o({ id: 2, deliveryDate: '2026-01-20', items: [{ varietyId: 1, qty: 1, price: 50 }] }),
      o({ id: 3, deliveryDate: '2025-12-31', items: [{ varietyId: 1, qty: 1, price: 999 }] }),
    ]);
    expect(m).toHaveLength(12);
    expect(m[0]).toBe(150);
    expect(m[11]).toBe(0);
  });
});

describe('khác', () => {
  it('familyBalance = lend + collect − repay', () =>
    expect(familyBalance([{ kind: 'lend', amount: 20 }, { kind: 'collect', amount: 5 }, { kind: 'repay', amount: 8 }])).toBe(17));
  it('expenseDue', () => expect(expenseDue({ category: 'supply', date: '2026-01-01', total: 10, payments: [{ amount: 4 }] })).toBe(6));
  it('lastDiscountPct lấy đơn gần nhất của khách', () => {
    const orders = [
      o({ id: 1, deliveryDate: '2026-01-01', discount: 50, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
      o({ id: 2, deliveryDate: '2026-02-01', discount: 100, items: [{ varietyId: 1, qty: 1, price: 1_000 }] }),
    ];
    expect(lastDiscountPct(orders, 1)).toBe(10);
    expect(lastDiscountPct(orders, 99)).toBe(0);
  });
});
```

- [ ] **Step 2: Chạy test → FAIL**

Run: `cd web && npx vitest run src/lib/calc.test.ts`
Expected: FAIL (không tìm thấy module `./calc`).

- [ ] **Step 3: Viết `src/lib/calc.ts`**

```ts
export type Status = 'preorder' | 'delivered' | 'cancelled';
export type Category = 'supply' | 'labor' | 'contractor' | 'other';

export interface OrderLike {
  id: number;
  customerId: number | null;
  status: Status;
  deliveryDate: string;
  discount: number;
  items: { varietyId: number; qty: number; price: number }[];
  payments: { date: string; amount: number }[];
}
export interface ExpenseLike { category: Category; date: string; total: number; payments: { amount: number }[] }
export interface Period { from: string; to: string }

export const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
export const lineTotal = (i: { qty: number; price: number }) => Math.round(i.qty * i.price);

export function orderTotals(o: Pick<OrderLike, 'discount' | 'items' | 'payments'>) {
  const gross = sum(o.items.map(lineTotal));
  const payable = gross - o.discount;
  const paid = sum(o.payments.map((p) => p.amount));
  return { gross, payable, paid, due: payable - paid };
}

export function customerDebt(orders: OrderLike[], customerId?: number) {
  return sum(
    orders
      .filter((o) => o.status === 'delivered' && (customerId === undefined || o.customerId === customerId))
      .map((o) => orderTotals(o).due),
  );
}

export function allocateFifo(orders: OrderLike[], amount: number) {
  const open = orders
    .filter((o) => o.status === 'delivered')
    .map((o) => ({ o, due: orderTotals(o).due }))
    .filter((x) => x.due > 0)
    .sort((a, b) => a.o.deliveryDate.localeCompare(b.o.deliveryDate) || a.o.id - b.o.id);
  const allocations: { orderId: number; amount: number }[] = [];
  let leftover = amount;
  for (const { o, due } of open) {
    if (leftover <= 0) break;
    const a = Math.min(due, leftover);
    allocations.push({ orderId: o.id, amount: a });
    leftover -= a;
  }
  return { allocations, leftover };
}

export function stockByVariety(moves: { varietyId: number; qty: number }[], orders: OrderLike[]) {
  const m = new Map<number, { onHand: number; reserved: number; available: number }>();
  const get = (id: number) => {
    let v = m.get(id);
    if (!v) m.set(id, (v = { onHand: 0, reserved: 0, available: 0 }));
    return v;
  };
  for (const mv of moves) get(mv.varietyId).onHand += mv.qty;
  for (const o of orders)
    for (const it of o.items) {
      if (o.status === 'delivered') get(it.varietyId).onHand -= it.qty;
      else if (o.status === 'preorder') get(it.varietyId).reserved += it.qty;
    }
  for (const v of m.values()) v.available = v.onHand - v.reserved;
  return m;
}

export const expenseDue = (e: ExpenseLike) => e.total - sum(e.payments.map((p) => p.amount));

const inPeriod = (d: string, p: Period) => d >= p.from && d <= p.to;

export function periodReport(p: Period, orders: OrderLike[], expenses: ExpenseLike[]) {
  const sales = sum(
    orders.filter((o) => o.status === 'delivered' && inPeriod(o.deliveryDate, p)).map((o) => orderTotals(o).payable),
  );
  const cashIn = sum(
    orders
      .filter((o) => o.status !== 'cancelled')
      .flatMap((o) => o.payments)
      .filter((x) => inPeriod(x.date, p))
      .map((x) => x.amount),
  );
  const expenseByCategory: Record<Category, number> = { supply: 0, labor: 0, contractor: 0, other: 0 };
  for (const e of expenses) if (inPeriod(e.date, p)) expenseByCategory[e.category] += e.total;
  const expenseTotal = sum(Object.values(expenseByCategory));
  return {
    sales, cashIn, expenseByCategory, expenseTotal,
    profit: sales - expenseTotal,
    customerDebt: customerDebt(orders),
    payables: sum(expenses.map(expenseDue)),
  };
}

export function monthlySales(year: number, orders: OrderLike[]) {
  const m = Array<number>(12).fill(0);
  for (const o of orders) {
    if (o.status !== 'delivered' || !o.deliveryDate.startsWith(`${year}-`)) continue;
    m[Number(o.deliveryDate.slice(5, 7)) - 1] += orderTotals(o).payable;
  }
  return m;
}

export function familyBalance(entries: { kind: 'lend' | 'collect' | 'repay'; amount: number }[]) {
  return sum(entries.map((e) => (e.kind === 'repay' ? -e.amount : e.amount)));
}

export function lastDiscountPct(orders: OrderLike[], customerId: number) {
  const last = orders
    .filter((o) => o.customerId === customerId && o.status !== 'cancelled')
    .sort((a, b) => b.deliveryDate.localeCompare(a.deliveryDate) || b.id - a.id)[0];
  if (!last) return 0;
  const { gross } = orderTotals(last);
  return gross > 0 ? Math.round((last.discount / gross) * 10000) / 100 : 0;
}
```

- [ ] **Step 4: Chạy test → PASS**

Run: `npx vitest run src/lib/calc.test.ts`
Expected: tất cả PASS.

- [ ] **Step 5: Commit**

```bash
cd .. && git add web/src/lib && git commit -m "feat: calc module for totals, debt, FIFO, stock, reports

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 4: `format.ts` + `lunar.ts` (TDD)

**Files:**
- Create: `web/src/lib/format.ts`, `web/src/lib/format.test.ts`, `web/src/lib/lunar.ts`, `web/src/lib/lunar.test.ts`

**Interfaces:**
- Produces:
  - `vnd(n: number): string` → `"1.200.000"`
  - `dmy(iso: string): string` → `"23/07/2026"` (chuỗi rỗng → `""`)
  - `today(): string` → ngày hiện tại giờ Việt Nam, `YYYY-MM-DD`
  - `toInt(s: unknown): number` → bỏ mọi ký tự không phải số/dấu trừ; `"1.200.000"` → `1200000`; rỗng → `0`
  - `toQty(s: unknown): number` → `"0,5"` → `0.5`; rỗng → `0`
  - `solarToLunar(dd: number, mm: number, yy: number, tz?: number): { day: number; month: number; year: number; leap: boolean }`
  - `lunarLabel(iso: string): string` → `"1/1 Âm lịch"` (tháng nhuận: `"1/2 nhuận Âm lịch"`)

- [ ] **Step 1: Test `src/lib/format.test.ts`**

```ts
import { describe, it, expect } from 'vitest';
import { vnd, dmy, toInt, toQty } from './format';

describe('format', () => {
  it('vnd', () => expect(vnd(1200000)).toBe('1.200.000'));
  it('vnd số âm', () => expect(vnd(-5000)).toBe('-5.000'));
  it('dmy', () => expect(dmy('2026-07-23')).toBe('23/07/2026'));
  it('dmy rỗng', () => expect(dmy('')).toBe(''));
  it('toInt', () => {
    expect(toInt('1.200.000')).toBe(1200000);
    expect(toInt('1,200,000 đ')).toBe(1200000);
    expect(toInt('')).toBe(0);
    expect(toInt(null)).toBe(0);
  });
  it('toQty', () => {
    expect(toQty('0,5')).toBe(0.5);
    expect(toQty('12')).toBe(12);
    expect(toQty('abc')).toBe(0);
  });
});
```

- [ ] **Step 2: Test `src/lib/lunar.test.ts`**

```ts
import { describe, it, expect } from 'vitest';
import { solarToLunar, lunarLabel } from './lunar';

describe('solarToLunar', () => {
  it('Tết Bính Ngọ 17/02/2026', () => expect(solarToLunar(17, 2, 2026)).toEqual({ day: 1, month: 1, year: 2026, leap: false }));
  it('Tết Ất Tỵ 29/01/2025', () => expect(solarToLunar(29, 1, 2025)).toEqual({ day: 1, month: 1, year: 2025, leap: false }));
  it('tháng 2 nhuận 2023: 22/03/2023', () => expect(solarToLunar(22, 3, 2023)).toEqual({ day: 1, month: 2, year: 2023, leap: true }));
  it('cuối năm âm: 16/02/2026 là 29/12/2025', () => expect(solarToLunar(16, 2, 2026)).toEqual({ day: 29, month: 12, year: 2025, leap: false }));
  it('lunarLabel', () => expect(lunarLabel('2026-02-17')).toBe('1/1 Âm lịch'));
});
```

- [ ] **Step 3: Chạy test → FAIL**

Run: `npx vitest run src/lib/format.test.ts src/lib/lunar.test.ts`
Expected: FAIL (module chưa có).

- [ ] **Step 4: `src/lib/format.ts`**

```ts
const nf = new Intl.NumberFormat('vi-VN');
export const vnd = (n: number) => nf.format(Math.round(n));
export const dmy = (iso: string) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : '');
export const today = () => new Date(Date.now() + 7 * 3600_000).toISOString().slice(0, 10);
export const toInt = (s: unknown) => Number(String(s ?? '').replace(/[^\d-]/g, '')) || 0;
export const toQty = (s: unknown) => Number(String(s ?? '').replace(',', '.')) || 0;
```

Nếu test `vnd` fail vì môi trường Node trả dấu phân cách khác (vd khoảng trắng), thay `nf.format` bằng:
`String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.')`.

- [ ] **Step 5: `src/lib/lunar.ts`** (thuật toán Hồ Ngọc Đức, port từ VBA `frmGiaoHang`)

```ts
const INT = Math.floor;

function jdFromDate(dd: number, mm: number, yy: number) {
  const a = INT((14 - mm) / 12), y = yy + 4800 - a, m = mm + 12 * a - 3;
  let jd = dd + INT((153 * m + 2) / 5) + 365 * y + INT(y / 4) - INT(y / 100) + INT(y / 400) - 32045;
  if (jd < 2299161) jd = dd + INT((153 * m + 2) / 5) + 365 * y + INT(y / 4) - 32083;
  return jd;
}

function newMoon(k: number) {
  const T = k / 1236.85, T2 = T * T, T3 = T2 * T, dr = Math.PI / 180;
  let jd1 = 2415020.75933 + 29.53058868 * k + 0.0001178 * T2 - 0.000000155 * T3;
  jd1 += 0.00033 * Math.sin((166.56 + 132.87 * T - 0.009173 * T2) * dr);
  const M = 359.2242 + 29.10535608 * k - 0.0000333 * T2 - 0.00000347 * T3;
  const Mpr = 306.0253 + 385.81691806 * k + 0.0107306 * T2 + 0.00001236 * T3;
  const F = 21.2964 + 390.67050646 * k - 0.0016528 * T2 - 0.00000239 * T3;
  let C1 = (0.1734 - 0.000393 * T) * Math.sin(M * dr) + 0.0021 * Math.sin(2 * dr * M);
  C1 = C1 - 0.4068 * Math.sin(Mpr * dr) + 0.0161 * Math.sin(dr * 2 * Mpr);
  C1 = C1 - 0.0004 * Math.sin(dr * 3 * Mpr);
  C1 = C1 + 0.0104 * Math.sin(dr * 2 * F) - 0.0051 * Math.sin(dr * (M + Mpr));
  C1 = C1 - 0.0074 * Math.sin(dr * (M - Mpr)) + 0.0004 * Math.sin(dr * (2 * F + M));
  C1 = C1 - 0.0004 * Math.sin(dr * (2 * F - M)) - 0.0006 * Math.sin(dr * (2 * F + Mpr));
  C1 = C1 + 0.001 * Math.sin(dr * (2 * F - Mpr)) + 0.0005 * Math.sin(dr * (2 * Mpr + M));
  const deltat = T < -11
    ? 0.001 + 0.000839 * T + 0.0002261 * T2 - 0.00000845 * T3 - 0.000000081 * T * T3
    : -0.000278 + 0.000265 * T + 0.000262 * T2;
  return jd1 + C1 - deltat;
}

const getNewMoonDay = (k: number, tz: number) => INT(newMoon(k) + 0.5 + tz / 24);

function sunLongitude(jdn: number) {
  const T = (jdn - 2451545.0) / 36525, T2 = T * T, dr = Math.PI / 180;
  const M = 357.5291 + 35999.0503 * T - 0.0001559 * T2 - 0.00000048 * T * T2;
  const L0 = 280.46645 + 36000.76983 * T + 0.0003032 * T2;
  let DL = (1.9146 - 0.004817 * T - 0.000014 * T2) * Math.sin(dr * M);
  DL += (0.019993 - 0.000101 * T) * Math.sin(dr * 2 * M) + 0.00029 * Math.sin(dr * 3 * M);
  let L = (L0 + DL) * dr;
  L = L - Math.PI * 2 * INT(L / (Math.PI * 2));
  return L;
}

const getSunLongitude = (dayNumber: number, tz: number) => INT((sunLongitude(dayNumber - 0.5 - tz / 24) / Math.PI) * 6);

function getLunarMonth11(yy: number, tz: number) {
  const off = jdFromDate(31, 12, yy) - 2415021;
  const k = INT(off / 29.530588853);
  let nm = getNewMoonDay(k, tz);
  if (getSunLongitude(nm, tz) >= 9) nm = getNewMoonDay(k - 1, tz);
  return nm;
}

function getLeapMonthOffset(a11: number, tz: number) {
  const k = INT((a11 - 2415021.076998695) / 29.530588853 + 0.5);
  let last = 0, i = 1;
  let arc = getSunLongitude(getNewMoonDay(k + i, tz), tz);
  do {
    last = arc;
    i++;
    arc = getSunLongitude(getNewMoonDay(k + i, tz), tz);
  } while (arc !== last && i < 14);
  return i - 1;
}

export function solarToLunar(dd: number, mm: number, yy: number, tz = 7) {
  const dayNumber = jdFromDate(dd, mm, yy);
  const k = INT((dayNumber - 2415021.076998695) / 29.530588853);
  let monthStart = getNewMoonDay(k + 1, tz);
  if (monthStart > dayNumber) monthStart = getNewMoonDay(k, tz);
  let a11 = getLunarMonth11(yy, tz);
  let b11 = a11;
  let year: number;
  if (a11 >= monthStart) {
    year = yy;
    a11 = getLunarMonth11(yy - 1, tz);
  } else {
    year = yy + 1;
    b11 = getLunarMonth11(yy + 1, tz);
  }
  const day = dayNumber - monthStart + 1;
  const diff = INT((monthStart - a11) / 29);
  let leap = false;
  let month = diff + 11;
  if (b11 - a11 > 365) {
    const leapDiff = getLeapMonthOffset(a11, tz);
    if (diff >= leapDiff) {
      month = diff + 10;
      if (diff === leapDiff) leap = true;
    }
  }
  if (month > 12) month -= 12;
  if (month >= 11 && diff < 4) year -= 1;
  return { day, month, year, leap };
}

export function lunarLabel(iso: string) {
  if (!iso) return '';
  const [y, m, d] = iso.split('-').map(Number);
  const l = solarToLunar(d, m, y);
  return `${l.day}/${l.month}${l.leap ? ' nhuận' : ''} Âm lịch`;
}
```

- [ ] **Step 6: Chạy test → PASS**

Run: `npx vitest run`
Expected: tất cả PASS. Nếu test lunar fail, so từng dòng `newMoon` với nguồn gốc https://www.informatik.uni-leipzig.de/~duc/amlich/calrules.html (công thức chuẩn) — KHÔNG sửa expected của test (các ngày trong test là ngày Tết thật).

- [ ] **Step 7: Commit**

```bash
cd .. && git add web/src/lib && git commit -m "feat: format helpers and solar-to-lunar conversion

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 5: Truy vấn dữ liệu + middleware + Cài đặt + Khách hàng (danh sách)

**Files:**
- Create: `web/src/lib/queries.ts`, `web/src/middleware.ts`, `web/src/components/Money.astro`, `web/src/pages/cai-dat.astro`, `web/src/pages/khach-hang/index.astro`
- Create: `web/scripts/smoke.sh`

**Interfaces:**
- Consumes: `db()`, schema, `OrderLike`, `customerDebt`, `lastDiscountPct`, `vnd`
- Produces:
  - `loadOrders(d: DB): Promise<OrderFull[]>` với `OrderFull = typeof orders.$inferSelect & { items: (typeof orderItems.$inferSelect)[]; payments: (typeof payments.$inferSelect)[] }` (thỏa `OrderLike`)
  - `loadExpenses(d: DB): Promise<ExpenseFull[]>` với `ExpenseFull = typeof expenses.$inferSelect & { payments: (typeof expensePayments.$inferSelect)[] }`
  - `loadSettings(d: DB): Promise<Record<string, string>>`
  - `customerOptions(d: DB, orders: OrderFull[]): Promise<CustomerOption[]>` với `CustomerOption = { id:number; name:string; phone:string; address:string; debt:number; lastDiscountPct:number }`
  - `<Money value={number} />` hiển thị `1.200.000 đ`
  - `scripts/smoke.sh` — mỗi task sau thêm URL vào mảng `PAGES`

- [ ] **Step 1: `src/lib/queries.ts`**

```ts
import { asc, desc } from 'drizzle-orm';
import * as s from '../db/schema';
import type { DB } from './db';
import { customerDebt, lastDiscountPct } from './calc';

export type OrderFull = typeof s.orders.$inferSelect & {
  items: (typeof s.orderItems.$inferSelect)[];
  payments: (typeof s.payments.$inferSelect)[];
};
export type ExpenseFull = typeof s.expenses.$inferSelect & { payments: (typeof s.expensePayments.$inferSelect)[] };
export type CustomerOption = { id: number; name: string; phone: string; address: string; debt: number; lastDiscountPct: number };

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
  const cs = await d.select().from(s.customers).orderBy(asc(s.customers.name));
  return cs.map((c) => ({
    id: c.id, name: c.name, phone: c.phone, address: c.address,
    debt: customerDebt(orders, c.id),
    lastDiscountPct: lastDiscountPct(orders, c.id),
  }));
}
```

- [ ] **Step 2: `src/middleware.ts`**

```ts
import { defineMiddleware } from 'astro:middleware';
import { env } from 'cloudflare:workers';

// Cloudflare Access chắn ở ngoài; đây là lớp thứ 2: chỉ email chủ mới qua.
// OWNER_EMAIL không đặt (dev local) → cho qua.
export const onRequest = defineMiddleware((ctx, next) => {
  const owner = (env as { OWNER_EMAIL?: string }).OWNER_EMAIL;
  if (!owner) return next();
  const email = ctx.request.headers.get('cf-access-authenticated-user-email') ?? '';
  if (email.toLowerCase() !== owner.toLowerCase()) return new Response('Forbidden', { status: 403 });
  return next();
});
```

- [ ] **Step 3: `src/components/Money.astro`**

```astro
---
import { vnd } from '../lib/format';
interface Props { value: number; class?: string }
const { value, class: cls } = Astro.props;
---
<span class:list={['tabular-nums', value < 0 && 'text-red-700', cls]}>{vnd(value)} đ</span>
```

- [ ] **Step 4: `src/pages/cai-dat.astro`** — loại giống + thông tin in phiếu

```astro
---
import Layout from '../layouts/Layout.astro';
import { db } from '../lib/db';
import * as s from '../db/schema';
import { asc, eq, sql } from 'drizzle-orm';
import { loadSettings } from '../lib/queries';
import { toInt, vnd } from '../lib/format';

const d = db();
const KEYS: [string, string][] = [
  ['farm_name', 'Tên farm (in trên phiếu)'], ['farm_phone', 'Số điện thoại'], ['farm_address', 'Địa chỉ'],
  ['bank_name', 'Ngân hàng'], ['bank_code', 'Mã ngân hàng VietQR (vd VCB)'], ['bank_account', 'Số tài khoản'],
  ['bank_holder', 'Chủ tài khoản'], ['thank_you', 'Lời cảm ơn cuối phiếu'],
];
let error = '';
if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  const a = String(f.get('_action'));
  const name = String(f.get('name') ?? '').trim();
  if (a === 'settings') {
    await d.batch(KEYS.map(([k]) => d.insert(s.settings).values({ key: k, value: String(f.get(k) ?? '').trim() })
      .onConflictDoUpdate({ target: s.settings.key, set: { value: String(f.get(k) ?? '').trim() } })) as any);
    return Astro.redirect('/cai-dat');
  }
  if (a === 'add-variety' || a === 'edit-variety') {
    if (!name) error = 'Tên loại giống không được trống.';
    else {
      const v = { name, unit: String(f.get('unit') ?? '').trim() || 'Thiên', defaultPrice: toInt(f.get('price')),
        active: f.get('active') !== null || a === 'add-variety' };
      try {
        if (a === 'add-variety') await d.insert(s.varieties).values(v);
        else await d.update(s.varieties).set({ ...v, updatedAt: sql`(datetime('now'))` }).where(eq(s.varieties.id, toInt(f.get('id'))));
        return Astro.redirect('/cai-dat');
      } catch { error = `Loại giống "${name}" đã tồn tại.`; }
    }
  }
}
const [cfg, vs] = await Promise.all([loadSettings(d), d.select().from(s.varieties).orderBy(asc(s.varieties.name))]);
---
<Layout title="Cài đặt">
  {error && <p class="err mb-4">{error}</p>}
  <section class="card mb-6">
    <h2 class="mb-3 font-semibold">Loại giống</h2>
    <table class="tbl mb-3">
      <thead><tr><th>Tên</th><th>ĐVT</th><th>Giá mặc định</th><th>Đang bán</th><th></th></tr></thead>
      <tbody>
        {vs.map((v) => (
          <tr><td colspan="5">
            <form method="post" class="grid grid-cols-2 items-center gap-2 sm:grid-cols-[2fr_1fr_1fr_auto_auto]">
              <input type="hidden" name="_action" value="edit-variety" /><input type="hidden" name="id" value={v.id} />
              <input class="input" name="name" value={v.name} required />
              <input class="input" name="unit" value={v.unit} />
              <input class="input" name="price" inputmode="numeric" value={vnd(v.defaultPrice)} />
              <label class="text-sm"><input type="checkbox" name="active" checked={v.active} /> Đang bán</label>
              <button class="btn">Lưu</button>
            </form>
          </td></tr>
        ))}
      </tbody>
    </table>
    <form method="post" class="grid grid-cols-2 gap-2 sm:grid-cols-[2fr_1fr_1fr_auto]">
      <input type="hidden" name="_action" value="add-variety" />
      <input class="input" name="name" placeholder="Tên loại giống mới" required />
      <input class="input" name="unit" placeholder="ĐVT (Thiên)" />
      <input class="input" name="price" inputmode="numeric" placeholder="Giá mặc định" />
      <button class="btn btn-primary">Thêm</button>
    </form>
  </section>
  <section class="card">
    <h2 class="mb-3 font-semibold">Thông tin in phiếu giao hàng</h2>
    <form method="post" class="grid gap-3 sm:grid-cols-2">
      <input type="hidden" name="_action" value="settings" />
      {KEYS.map(([k, l]) => <label><span class="label">{l}</span><input class="input" name={k} value={cfg[k] ?? ''} /></label>)}
      <div class="sm:col-span-2"><button class="btn btn-primary">Lưu thông tin</button></div>
    </form>
  </section>
</Layout>
```

Ghi chú: nếu `d.batch(...)` báo lỗi kiểu TypeScript, giữ `as any` như trên (Drizzle yêu cầu tuple không rỗng). Nếu runtime lỗi, thay bằng vòng `for` gọi từng câu `await`.

- [ ] **Step 5: `src/pages/khach-hang/index.astro`**

```astro
---
import Layout from '../../layouts/Layout.astro';
import Money from '../../components/Money.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { loadOrders, customerOptions } from '../../lib/queries';

const d = db();
let error = '';
if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  const name = String(f.get('name') ?? '').trim();
  if (!name) error = 'Tên khách không được trống.';
  else {
    const [c] = await d.insert(s.customers).values({
      name, phone: String(f.get('phone') ?? '').trim(), address: String(f.get('address') ?? '').trim(),
    }).returning({ id: s.customers.id });
    return Astro.redirect(`/khach-hang/${c.id}`);
  }
}
const q = (Astro.url.searchParams.get('q') ?? '').trim().toLowerCase();
const onlyDebt = Astro.url.searchParams.has('no');
const orders = await loadOrders(d);
let list = await customerOptions(d, orders);
if (q) list = list.filter((c) => c.name.toLowerCase().includes(q) || c.phone.includes(q));
if (onlyDebt) list = list.filter((c) => c.debt > 0);
list.sort((a, b) => b.debt - a.debt || a.name.localeCompare(b.name, 'vi'));
const total = list.reduce((a, c) => a + c.debt, 0);
---
<Layout title="Khách hàng">
  {error && <p class="err mb-4">{error}</p>}
  <form class="mb-4 flex flex-wrap gap-2">
    <input class="input max-w-xs" name="q" value={q} placeholder="Tìm tên hoặc SĐT" />
    <label class="flex items-center gap-1 text-sm"><input type="checkbox" name="no" checked={onlyDebt} /> Chỉ khách còn nợ</label>
    <button class="btn">Lọc</button>
  </form>
  <div class="card mb-4 overflow-x-auto">
    <p class="mb-2 text-sm">Tổng khách còn nợ: <Money value={total} class="font-bold" /></p>
    <table class="tbl">
      <thead><tr><th>Tên</th><th>SĐT</th><th>Địa chỉ</th><th class="text-right">Còn nợ</th></tr></thead>
      <tbody>
        {list.map((c) => (
          <tr><td><a class="text-green-800 underline" href={`/khach-hang/${c.id}`}>{c.name}</a></td>
            <td>{c.phone}</td><td>{c.address}</td><td class="text-right"><Money value={c.debt} /></td></tr>
        ))}
        {list.length === 0 && <tr><td colspan="4" class="text-stone-500">Chưa có khách.</td></tr>}
      </tbody>
    </table>
  </div>
  <form method="post" class="card grid gap-2 sm:grid-cols-[1fr_1fr_2fr_auto]">
    <input class="input" name="name" placeholder="Tên khách mới" required />
    <input class="input" name="phone" placeholder="SĐT" inputmode="tel" />
    <input class="input" name="address" placeholder="Địa chỉ" />
    <button class="btn btn-primary">Thêm khách</button>
  </form>
</Layout>
```

- [ ] **Step 6: `scripts/smoke.sh`**

```bash
#!/usr/bin/env bash
# Chạy khi `npx astro dev --port 4321` đang chạy. Mọi trang phải trả 200.
set -u
BASE=${BASE:-http://localhost:4321}
PAGES=(/ /cai-dat /khach-hang)
fail=0
for p in "${PAGES[@]}"; do
  code=$(curl -s -o /dev/null -w "%{http_code}" "$BASE$p")
  echo "$code $p"
  [ "$code" = "200" ] || fail=1
done
exit $fail
```

- [ ] **Step 7: Kiểm tra**

```bash
cd "D:/Vibe Coding/VuonUom/web"
npx vitest run && npm run build
```
Chạy `npx astro dev --port 4321` ở background rồi:
```bash
bash scripts/smoke.sh
curl -s -X POST -d "name=Anh Ba&phone=0901234567&address=Ka Đô" -o /dev/null -w "%{http_code}\n" http://localhost:4321/khach-hang
```
Expected: smoke toàn `200`; POST trả `302`. Tắt dev server.

- [ ] **Step 8: Commit**

```bash
cd .. && git add web && git commit -m "feat: queries, owner middleware, settings and customers pages

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 6: Form đơn hàng + tạo phiếu giao + tạo đặt trước

**Files:**
- Create: `web/src/lib/orders.ts`, `web/src/lib/orders.test.ts`, `web/src/components/OrderForm.astro`, `web/src/pages/giao-hang/moi.astro`, `web/src/pages/dat-truoc/moi.astro`

**Interfaces:**
- Consumes: `orderTotals`, `toInt`, `toQty`, `today`, `customerOptions`, `loadOrders`
- Produces:
  - `type OrderInput = { status: 'preorder'|'delivered'; customerId: number|null; newCustomer: boolean; shipName: string; shipPhone: string; shipAddress: string; orderDate: string; deliveryDate: string; deliveryMethod: 'ship'|'pickup'; note: string; discountMode: 'pct'|'vnd'; discountValue: string; discount: number; deposit: number; depositMethod: 'cash'|'transfer'; items: { varietyId: number; qty: number; unit: string; price: number }[] }`
  - `parseOrderForm(f: FormData, status: 'preorder'|'delivered', isEdit: boolean): { input: OrderInput; errors: string[] }` — hàm thuần, có test
  - `createOrder(d: DB, input: OrderInput): Promise<number>` → id đơn mới
  - `updateOrder(d: DB, id: number, input: OrderInput): Promise<void>`
  - `<OrderForm mode="delivered"|"preorder" input={OrderInput|undefined} customers={CustomerOption[]} varieties={...} errors={string[]} submitLabel={string} />`

- [ ] **Step 1: Test `src/lib/orders.test.ts`**

```ts
import { describe, it, expect } from 'vitest';
import { parseOrderForm } from './orders';

function fd(o: Record<string, string | string[]>) {
  const f = new FormData();
  for (const [k, v] of Object.entries(o)) for (const x of [v].flat()) f.append(k, x);
  return f;
}
const base = {
  customer_id: '1', ship_name: 'Anh Ba', ship_phone: '0901', ship_address: 'Ka Đô',
  order_date: '2026-03-01', delivery_date: '2026-03-01', delivery_method: 'ship', note: '',
  discount_mode: 'pct', discount_value: '10', deposit: '0', deposit_method: 'cash',
  variety_id: ['1', ''], qty: ['10', ''], unit: ['Thiên', ''], price: ['190.000', ''],
};

describe('parseOrderForm', () => {
  it('parse đúng, bỏ dòng trống, tính giảm % ra tiền', () => {
    const { input, errors } = parseOrderForm(fd(base), 'delivered', false);
    expect(errors).toEqual([]);
    expect(input.items).toEqual([{ varietyId: 1, qty: 10, unit: 'Thiên', price: 190000 }]);
    expect(input.discount).toBe(190000);
    expect(input.customerId).toBe(1);
  });
  it('giảm theo số tiền', () => {
    const { input } = parseOrderForm(fd({ ...base, discount_mode: 'vnd', discount_value: '50.000' }), 'delivered', false);
    expect(input.discount).toBe(50000);
  });
  it('không có món → lỗi', () => {
    const { errors } = parseOrderForm(fd({ ...base, variety_id: [''], qty: [''], unit: [''], price: [''] }), 'delivered', false);
    expect(errors).toContain('Phải có ít nhất 1 loại giống với số lượng > 0.');
  });
  it('khách lẻ giao ngay phải trả đủ', () => {
    const { errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: '', deposit: '100' }), 'delivered', false);
    expect(errors).toContain('Khách lẻ phải thanh toán đủ 100%.');
  });
  it('khách lẻ trả đủ → hợp lệ', () => {
    const { errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: '', discount_value: '0', deposit: '1.900.000' }), 'delivered', false);
    expect(errors).toEqual([]);
  });
  it('đặt trước bắt buộc có khách', () => {
    const { errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: '' }), 'preorder', false);
    expect(errors).toContain('Đặt trước phải chọn hoặc nhập khách hàng.');
  });
  it('khách mới', () => {
    const { input, errors } = parseOrderForm(fd({ ...base, customer_id: 'new', ship_name: 'Chị Tư' }), 'delivered', false);
    expect(errors).toEqual([]);
    expect(input.newCustomer).toBe(true);
    expect(input.customerId).toBeNull();
  });
  it('cọc vượt số phải trả → lỗi', () => {
    const { errors } = parseOrderForm(fd({ ...base, deposit: '9.000.000' }), 'delivered', false);
    expect(errors).toContain('Tiền cọc / đã trả không được lớn hơn số phải trả.');
  });
  it('giảm giá vượt tổng → lỗi', () => {
    const { errors } = parseOrderForm(fd({ ...base, discount_value: '150' }), 'delivered', false);
    expect(errors).toContain('Giảm giá không được lớn hơn tổng tiền hàng.');
  });
  it('khi sửa đơn bỏ qua kiểm tra cọc', () => {
    const { errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: '', deposit: '0' }), 'delivered', true);
    expect(errors).toEqual([]);
  });
});
```

- [ ] **Step 2: Chạy → FAIL**

Run: `npx vitest run src/lib/orders.test.ts` → FAIL (chưa có module).

- [ ] **Step 3: `src/lib/orders.ts`**

```ts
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
  const newCustomer = rawCustomer === 'new';
  const customerId = !newCustomer && toInt(rawCustomer) > 0 ? toInt(rawCustomer) : null;
  const shipName = str(f, 'ship_name');
  const isWalkIn = customerId === null && !(newCustomer && shipName);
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
    items,
  };

  if (items.length === 0) errors.push('Phải có ít nhất 1 loại giống với số lượng > 0.');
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

export async function createOrder(d: DB, input: OrderInput): Promise<number> {
  const customerId = await resolveCustomer(d, input);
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
  return row.id;
}

export async function updateOrder(d: DB, id: number, input: OrderInput) {
  const customerId = await resolveCustomer(d, input);
  await d.batch([
    d.update(s.orders).set({ ...orderRow(input, customerId), updatedAt: sql`(datetime('now'))` }).where(eq(s.orders.id, id)),
    d.delete(s.orderItems).where(eq(s.orderItems.orderId, id)),
    ...input.items.map((it) => d.insert(s.orderItems).values({ ...it, orderId: id })),
  ] as [any, ...any[]]);
}
```

Lưu ý `updateOrder` không đụng `status` gốc của đơn đã hủy — trang chi tiết (Task 7) chặn sửa đơn đã hủy.

- [ ] **Step 4: Chạy test → PASS**

Run: `npx vitest run` → PASS.

- [ ] **Step 5: `src/components/OrderForm.astro`**

```astro
---
import type { OrderInput } from '../lib/orders';
import type { CustomerOption } from '../lib/queries';
import { vnd, today } from '../lib/format';
import { lunarLabel as lunar } from '../lib/lunar';

interface Props {
  mode: 'delivered' | 'preorder';
  input?: OrderInput;
  customers: CustomerOption[];
  varieties: { id: number; name: string; unit: string; defaultPrice: number }[];
  errors?: string[];
  submitLabel: string;
  isEdit?: boolean;
}
const { mode, input, customers, varieties, errors = [], submitLabel, isEdit = false } = Astro.props;
const d0 = today();
const v: OrderInput = input ?? {
  status: mode, customerId: null, newCustomer: false, shipName: '', shipPhone: '', shipAddress: '',
  orderDate: d0, deliveryDate: d0, deliveryMethod: 'ship', note: '', discountMode: 'pct', discountValue: '0',
  discount: 0, deposit: 0, depositMethod: 'cash', items: [],
};
const rows = v.items.length ? v.items : [{ varietyId: 0, qty: 0, unit: '', price: 0 }];
const customerSel = v.newCustomer ? 'new' : v.customerId ? String(v.customerId) : '';
---
{errors.length > 0 && <div class="err mb-4"><ul class="list-disc pl-5">{errors.map((e) => <li>{e}</li>)}</ul></div>}
<form method="post" id="order-form" class="grid gap-4">
  <input type="hidden" name="_action" value="save" />
  <section class="card grid gap-3 sm:grid-cols-2">
    <label class="sm:col-span-2"><span class="label">Khách hàng</span>
      <select class="input" name="customer_id" id="customer">
        <option value="" selected={customerSel === ''}>{mode === 'preorder' ? '— Chọn khách —' : 'Khách lẻ'}</option>
        <option value="new" selected={customerSel === 'new'}>+ Khách mới</option>
        {customers.map((c) => <option value={c.id} selected={customerSel === String(c.id)}>{c.name}{c.phone ? ` · ${c.phone}` : ''}</option>)}
      </select>
    </label>
    <p id="debt-info" class="text-sm text-amber-800 sm:col-span-2"></p>
    <label><span class="label">Tên người nhận</span><input class="input" name="ship_name" id="ship_name" value={v.shipName} /></label>
    <label><span class="label">Số điện thoại</span><input class="input" name="ship_phone" id="ship_phone" inputmode="tel" value={v.shipPhone} /></label>
    <label class="sm:col-span-2"><span class="label">Địa chỉ giao</span><input class="input" name="ship_address" id="ship_address" value={v.shipAddress} /></label>
    <label><span class="label">{mode === 'preorder' ? 'Ngày đặt' : 'Ngày lập'}</span><input class="input" type="date" name="order_date" value={v.orderDate} /></label>
    <label><span class="label">{mode === 'preorder' ? 'Ngày giao dự kiến' : 'Ngày giao'}</span>
      <input class="input" type="date" name="delivery_date" id="delivery_date" value={v.deliveryDate} />
      <span id="lunar" class="text-xs text-stone-500">{lunar(v.deliveryDate)}</span>
    </label>
    <fieldset class="flex gap-4 text-sm sm:col-span-2">
      <label><input type="radio" name="delivery_method" value="ship" checked={v.deliveryMethod === 'ship'} /> Giao tận nơi</label>
      <label><input type="radio" name="delivery_method" value="pickup" checked={v.deliveryMethod === 'pickup'} /> Khách đến lấy</label>
    </fieldset>
  </section>

  <section class="card">
    <h2 class="mb-2 font-semibold">Hàng hóa</h2>
    <div id="items" class="grid gap-2">
      {rows.map((it) => (
        <div class="item-row grid grid-cols-[2fr_1fr_1fr_1.5fr_auto] gap-2">
          <select class="input variety" name="variety_id">
            <option value="">— Loại giống —</option>
            {varieties.map((x) => <option value={x.id} selected={x.id === it.varietyId}>{x.name}</option>)}
          </select>
          <input class="input qty" name="qty" inputmode="decimal" placeholder="SL" value={it.qty || ''} />
          <input class="input unit" name="unit" placeholder="ĐVT" value={it.unit} />
          <input class="input price money" name="price" inputmode="numeric" placeholder="Đơn giá" value={it.price ? vnd(it.price) : ''} />
          <button type="button" class="btn btn-danger remove" aria-label="Xóa dòng">✕</button>
        </div>
      ))}
    </div>
    <button type="button" id="add-row" class="btn mt-2">+ Thêm loại giống</button>
  </section>

  <section class="card grid gap-3 sm:grid-cols-2">
    <label><span class="label">Giảm giá</span>
      <div class="flex gap-2">
        <input class="input" name="discount_value" id="discount_value" inputmode="decimal" value={v.discountValue} />
        <select class="input w-24" name="discount_mode" id="discount_mode">
          <option value="pct" selected={v.discountMode === 'pct'}>%</option>
          <option value="vnd" selected={v.discountMode === 'vnd'}>đ</option>
        </select>
      </div>
    </label>
    {!isEdit && (
      <label><span class="label">{mode === 'preorder' ? 'Tiền cọc' : 'Khách trả ngay'}</span>
        <div class="flex gap-2">
          <input class="input money" name="deposit" id="deposit" inputmode="numeric" value={v.deposit ? vnd(v.deposit) : ''} />
          <select class="input w-36" name="deposit_method">
            <option value="cash" selected={v.depositMethod === 'cash'}>Tiền mặt</option>
            <option value="transfer" selected={v.depositMethod === 'transfer'}>Chuyển khoản</option>
          </select>
        </div>
        <button type="button" id="pay-full" class="mt-1 text-sm text-green-800 underline">Trả đủ</button>
      </label>
    )}
    <label class="sm:col-span-2"><span class="label">Ghi chú</span><input class="input" name="note" value={v.note} /></label>
    <dl class="grid grid-cols-2 gap-1 text-sm sm:col-span-2">
      <dt>Tổng tiền hàng</dt><dd class="text-right tabular-nums" id="t-gross">0</dd>
      <dt>Giảm giá</dt><dd class="text-right tabular-nums" id="t-discount">0</dd>
      <dt class="font-semibold">Phải trả</dt><dd class="text-right font-semibold tabular-nums" id="t-payable">0</dd>
      {!isEdit && <><dt>Còn lại</dt><dd class="text-right tabular-nums" id="t-due">0</dd></>}
    </dl>
  </section>

  <div class="flex gap-2"><button class="btn btn-primary px-6 py-3 text-base">{submitLabel}</button></div>
</form>

<script type="application/json" id="customers-data" set:html={JSON.stringify(customers)} />
<script type="application/json" id="varieties-data" set:html={JSON.stringify(varieties)} />

<script>
  import { lunarLabel } from '../lib/lunar';
  const $ = <T extends Element = HTMLInputElement>(sel: string, root: ParentNode = document) => root.querySelector(sel) as T;
  const customers = JSON.parse($('#customers-data').textContent!) as { id: number; name: string; phone: string; address: string; debt: number; lastDiscountPct: number }[];
  const varieties = JSON.parse($('#varieties-data').textContent!) as { id: number; unit: string; defaultPrice: number }[];
  const fmt = (n: number) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  const int = (s: string) => Number(s.replace(/[^\d-]/g, '')) || 0;
  const qty = (s: string) => Number(s.replace(',', '.')) || 0;
  const items = $<HTMLDivElement>('#items');

  function recalc() {
    let gross = 0;
    items.querySelectorAll('.item-row').forEach((r) => {
      gross += Math.round(qty($('.qty', r).value) * int($('.price', r).value));
    });
    const mode = $<HTMLSelectElement>('#discount_mode').value;
    const dv = $('#discount_value').value;
    const discount = mode === 'pct' ? Math.round((gross * qty(dv)) / 100) : int(dv);
    const payable = gross - discount;
    $('#t-gross').textContent = fmt(gross);
    $('#t-discount').textContent = fmt(discount);
    $('#t-payable').textContent = fmt(payable);
    const dep = document.querySelector<HTMLInputElement>('#deposit');
    const due = document.querySelector('#t-due');
    if (dep && due) due.textContent = fmt(payable - int(dep.value));
    return payable;
  }

  items.addEventListener('change', (e) => {
    const t = e.target as HTMLSelectElement;
    if (!t.classList.contains('variety')) return;
    const row = t.closest('.item-row')!;
    const v = varieties.find((x) => x.id === Number(t.value));
    if (v) {
      if (!$('.unit', row).value) $('.unit', row).value = v.unit;
      if (!$('.price', row).value) $('.price', row).value = fmt(v.defaultPrice);
    }
    recalc();
  });
  items.addEventListener('click', (e) => {
    const b = (e.target as HTMLElement).closest('.remove');
    if (!b) return;
    if (items.querySelectorAll('.item-row').length > 1) b.closest('.item-row')!.remove();
    recalc();
  });
  $('#add-row').addEventListener('click', () => {
    const first = items.querySelector('.item-row')!;
    const row = first.cloneNode(true) as HTMLElement;
    row.querySelectorAll('input').forEach((i) => (i.value = ''));
    row.querySelector('select')!.selectedIndex = 0;
    items.append(row);
  });
  document.addEventListener('input', (e) => {
    const t = e.target as HTMLInputElement;
    if (t.classList.contains('money')) {
      const pos = t.value.length - t.selectionStart!;
      t.value = t.value.trim() === '' ? '' : fmt(int(t.value));
      t.setSelectionRange(t.value.length - pos, t.value.length - pos);
    }
    recalc();
  });
  $('#discount_mode').addEventListener('change', recalc);
  document.querySelector('#pay-full')?.addEventListener('click', () => {
    $('#deposit').value = fmt(recalc());
    recalc();
  });

  const sel = $<HTMLSelectElement>('#customer');
  function onCustomer(fill: boolean) {
    const c = customers.find((x) => String(x.id) === sel.value);
    $('#debt-info').textContent = c && c.debt > 0 ? `Công nợ hiện tại: ${fmt(c.debt)} đ` : '';
    if (!fill) return;
    $('#ship_name').value = c?.name ?? '';
    $('#ship_phone').value = c?.phone ?? '';
    $('#ship_address').value = c?.address ?? '';
    if (c && c.lastDiscountPct > 0) {
      $<HTMLSelectElement>('#discount_mode').value = 'pct';
      $('#discount_value').value = String(c.lastDiscountPct);
    }
    recalc();
  }
  sel.addEventListener('change', () => onCustomer(true));
  onCustomer(false);

  $('#delivery_date').addEventListener('change', (e) => {
    $('#lunar').textContent = lunarLabel((e.target as HTMLInputElement).value);
  });
  recalc();
</script>
```

- [ ] **Step 6: `src/pages/giao-hang/moi.astro`**

```astro
---
import Layout from '../../layouts/Layout.astro';
import OrderForm from '../../components/OrderForm.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { asc, eq } from 'drizzle-orm';
import { loadOrders, customerOptions } from '../../lib/queries';
import { parseOrderForm, createOrder, type OrderInput } from '../../lib/orders';

const d = db();
let errors: string[] = [];
let input: OrderInput | undefined;
if (Astro.request.method === 'POST') {
  const r = parseOrderForm(await Astro.request.formData(), 'delivered', false);
  ({ errors, input } = r);
  if (!errors.length) {
    const id = await createOrder(d, r.input);
    return Astro.redirect(`/hoa-don/${id}?moi=1`);
  }
}
const orders = await loadOrders(d);
const customers = await customerOptions(d, orders);
const varieties = await d.select().from(s.varieties).where(eq(s.varieties.active, true)).orderBy(asc(s.varieties.name));
---
<Layout title="Tạo phiếu giao hàng">
  <OrderForm mode="delivered" input={input} customers={customers} varieties={varieties} errors={errors} submitLabel="Lưu phiếu giao" />
</Layout>
```

- [ ] **Step 7: `src/pages/dat-truoc/moi.astro`**

```astro
---
import Layout from '../../layouts/Layout.astro';
import OrderForm from '../../components/OrderForm.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { asc, eq } from 'drizzle-orm';
import { loadOrders, customerOptions } from '../../lib/queries';
import { parseOrderForm, createOrder, type OrderInput } from '../../lib/orders';

const d = db();
let errors: string[] = [];
let input: OrderInput | undefined;
if (Astro.request.method === 'POST') {
  const r = parseOrderForm(await Astro.request.formData(), 'preorder', false);
  ({ errors, input } = r);
  if (!errors.length) {
    const id = await createOrder(d, r.input);
    return Astro.redirect(`/hoa-don/${id}?moi=1`);
  }
}
const orders = await loadOrders(d);
const customers = await customerOptions(d, orders);
const varieties = await d.select().from(s.varieties).where(eq(s.varieties.active, true)).orderBy(asc(s.varieties.name));
---
<Layout title="Tạo đơn đặt trước">
  <OrderForm mode="preorder" input={input} customers={customers} varieties={varieties} errors={errors} submitLabel="Lưu đơn đặt trước" />
</Layout>
```

- [ ] **Step 8: Kiểm tra**

`npx vitest run && npm run build`. Thêm `/giao-hang/moi /dat-truoc/moi` vào `PAGES` trong smoke.sh. Chạy dev + smoke → 200. Thử POST:

```bash
curl -s -o /dev/null -w "%{http_code} %{redirect_url}\n" -X POST http://localhost:4321/giao-hang/moi \
  --data-urlencode "customer_id=new" --data-urlencode "ship_name=Chú Năm" --data-urlencode "ship_phone=0911" \
  --data-urlencode "ship_address=Ka Đô" --data-urlencode "order_date=2026-03-01" --data-urlencode "delivery_date=2026-03-01" \
  --data-urlencode "delivery_method=ship" --data-urlencode "discount_mode=pct" --data-urlencode "discount_value=0" \
  --data-urlencode "deposit=500.000" --data-urlencode "deposit_method=cash" \
  --data-urlencode "variety_id=1" --data-urlencode "qty=10" --data-urlencode "unit=Thiên" --data-urlencode "price=190.000"
npx wrangler d1 execute vuonuom --local --command "SELECT o.id, o.status, count(i.id) items, (SELECT sum(amount) FROM payments p WHERE p.order_id=o.id) paid FROM orders o LEFT JOIN order_items i ON i.order_id=o.id GROUP BY o.id"
```
Expected: `302 .../hoa-don/1?moi=1` (trang đó chưa có — 404 là bình thường ở task này); query trả `1|delivered|1|500000`.

- [ ] **Step 9: Commit**

```bash
cd .. && git add web && git commit -m "feat: order form, new delivery and new preorder pages

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 7: Hóa đơn — danh sách, chi tiết, thanh toán, hủy, giao đặt trước; danh sách đặt trước; chi tiết khách + thu nợ

**Files:**
- Create: `web/src/pages/hoa-don/index.astro`, `web/src/pages/hoa-don/[id].astro`, `web/src/pages/dat-truoc/index.astro`, `web/src/pages/khach-hang/[id].astro`
- Modify: `web/scripts/smoke.sh` (thêm `/hoa-don /dat-truoc /hoa-don/1 /khach-hang/1`)

**Interfaces:**
- Consumes: `loadOrders`, `customerOptions`, `orderTotals`, `allocateFifo`, `customerDebt`, `parseOrderForm`, `updateOrder`, `OrderForm`, `vnd`, `dmy`, `today`, `toInt`
- Produces: route `/hoa-don/[id]` nhận POST `_action` = `save` | `pay` | `delete-payment` | `cancel` | `restore` | `deliver`

Quy tắc (spec §5): trả ≤ còn nợ; hủy chỉ khi chưa có payment; đơn đã hủy không sửa được; "Giao hàng" chuyển `preorder → delivered`, `delivery_date = hôm nay`.

- [ ] **Step 1: `src/pages/hoa-don/[id].astro`**

```astro
---
import Layout from '../../layouts/Layout.astro';
import OrderForm from '../../components/OrderForm.astro';
import Money from '../../components/Money.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { asc, eq, sql } from 'drizzle-orm';
import { loadOrders, customerOptions } from '../../lib/queries';
import { parseOrderForm, updateOrder, type OrderInput } from '../../lib/orders';
import { orderTotals } from '../../lib/calc';
import { dmy, today, toInt, vnd } from '../../lib/format';

const d = db();
const id = toInt(Astro.params.id);
let errors: string[] = [];
let posted: OrderInput | undefined;

const find = async () => (await loadOrders(d)).find((o) => o.id === id);
let order = await find();
if (!order) return new Response('Không tìm thấy đơn', { status: 404 });

if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  const a = String(f.get('_action'));
  const t = orderTotals(order);
  const now = sql`(datetime('now'))`;
  if (a === 'save') {
    if (order.status === 'cancelled') errors.push('Đơn đã hủy, khôi phục trước khi sửa.');
    else {
      const r = parseOrderForm(f, order.status, true);
      posted = r.input;
      errors = r.errors;
      if (!errors.length && r.input.discount + t.paid > orderTotals({ ...r.input, payments: [] }).gross)
        errors.push('Sau khi sửa, số đã trả lớn hơn số phải trả. Xóa bớt thanh toán trước.');
      if (!errors.length) { await updateOrder(d, id, r.input); return Astro.redirect(`/hoa-don/${id}`); }
    }
  } else if (a === 'pay') {
    const amount = toInt(f.get('amount'));
    if (order.status === 'cancelled') errors.push('Đơn đã hủy.');
    else if (amount <= 0) errors.push('Số tiền phải lớn hơn 0.');
    else if (amount > t.due) errors.push(`Không được trả vượt số còn nợ (${vnd(t.due)} đ). Phần dư hãy ghi vào đơn khác hoặc dùng "Thu nợ" ở trang khách.`);
    else {
      await d.insert(s.payments).values({
        orderId: id, amount, date: String(f.get('date') || today()),
        method: f.get('method') === 'transfer' ? 'transfer' : 'cash', note: String(f.get('note') ?? '').trim(),
      });
      return Astro.redirect(`/hoa-don/${id}`);
    }
  } else if (a === 'delete-payment') {
    await d.delete(s.payments).where(eq(s.payments.id, toInt(f.get('payment_id'))));
    return Astro.redirect(`/hoa-don/${id}`);
  } else if (a === 'cancel') {
    if (order.payments.length) errors.push('Đơn đã có thanh toán. Xóa các thanh toán trước khi hủy.');
    else {
      await d.update(s.orders).set({ status: 'cancelled', cancelledAt: today(), cancelReason: String(f.get('reason') ?? '').trim(), updatedAt: now }).where(eq(s.orders.id, id));
      return Astro.redirect(`/hoa-don/${id}`);
    }
  } else if (a === 'restore') {
    const back = String(f.get('to')) === 'preorder' ? 'preorder' : 'delivered';
    await d.update(s.orders).set({ status: back, cancelledAt: null, cancelReason: '', updatedAt: now }).where(eq(s.orders.id, id));
    return Astro.redirect(`/hoa-don/${id}`);
  } else if (a === 'deliver') {
    if (order.status !== 'preorder') errors.push('Chỉ đơn đặt trước mới chuyển sang giao.');
    else {
      await d.update(s.orders).set({ status: 'delivered', deliveryDate: String(f.get('date') || today()), updatedAt: now }).where(eq(s.orders.id, id));
      return Astro.redirect(`/hoa-don/${id}/in`);
    }
  }
}

const orders = await loadOrders(d);
order = orders.find((o) => o.id === id)!;
const t = orderTotals(order);
const customers = await customerOptions(d, orders);
const varieties = await d.select().from(s.varieties).orderBy(asc(s.varieties.name));
const pct = t.gross > 0 ? Math.round((order.discount / t.gross) * 10000) / 100 : 0;
const asInput: OrderInput = posted ?? {
  status: order.status === 'preorder' ? 'preorder' : 'delivered',
  customerId: order.customerId, newCustomer: false,
  shipName: order.shipName, shipPhone: order.shipPhone, shipAddress: order.shipAddress,
  orderDate: order.orderDate, deliveryDate: order.deliveryDate, deliveryMethod: order.deliveryMethod,
  note: order.note, discountMode: 'vnd', discountValue: vnd(order.discount), discount: order.discount,
  deposit: 0, depositMethod: 'cash',
  items: order.items.map((i) => ({ varietyId: i.varietyId, qty: i.qty, unit: i.unit, price: i.price })),
};
const STATUS = { preorder: 'Đặt trước', delivered: 'Đã giao', cancelled: 'Đã hủy' } as const;
const isNew = Astro.url.searchParams.has('moi');
---
<Layout title={`Đơn #${id} · ${STATUS[order.status]}`}>
  {isNew && <p class="card mb-4 border-green-300 bg-green-50">Đã lưu đơn. <a class="underline" href={`/hoa-don/${id}/in`}>In phiếu giao hàng</a></p>}
  {errors.length > 0 && <div class="err mb-4"><ul class="list-disc pl-5">{errors.map((e) => <li>{e}</li>)}</ul></div>}

  <section class="card mb-4 grid gap-2 sm:grid-cols-4">
    <div><span class="label">Phải trả</span><Money value={t.payable} class="text-lg font-bold" /></div>
    <div><span class="label">Đã trả</span><Money value={t.paid} class="text-lg" /></div>
    <div><span class="label">Còn nợ</span><Money value={t.due} class="text-lg font-bold text-amber-800" /></div>
    <div class="flex flex-wrap items-end gap-2">
      <a class="btn" href={`/hoa-don/${id}/in`}>In phiếu</a>
      {order.status === 'preorder' && (
        <form method="post" class="flex gap-1"><input type="hidden" name="_action" value="deliver" />
          <input class="input w-40" type="date" name="date" value={today()} /><button class="btn btn-primary">Giao hàng</button></form>
      )}
    </div>
  </section>

  <section class="card mb-4">
    <h2 class="mb-2 font-semibold">Thanh toán</h2>
    <table class="tbl mb-3">
      <thead><tr><th>Ngày</th><th>Hình thức</th><th>Ghi chú</th><th class="text-right">Số tiền</th><th></th></tr></thead>
      <tbody>
        {order.payments.map((p) => (
          <tr><td>{dmy(p.date)}</td><td>{p.method === 'transfer' ? 'Chuyển khoản' : 'Tiền mặt'}</td><td>{p.note}</td>
            <td class="text-right"><Money value={p.amount} /></td>
            <td><form method="post" onsubmit="return confirm('Xóa thanh toán này?')"><input type="hidden" name="_action" value="delete-payment" />
              <input type="hidden" name="payment_id" value={p.id} /><button class="btn btn-danger">Xóa</button></form></td></tr>
        ))}
        {order.payments.length === 0 && <tr><td colspan="5" class="text-stone-500">Chưa có thanh toán.</td></tr>}
      </tbody>
    </table>
    {order.status !== 'cancelled' && t.due > 0 && (
      <form method="post" class="grid gap-2 sm:grid-cols-[1fr_1fr_1fr_2fr_auto]">
        <input type="hidden" name="_action" value="pay" />
        <input class="input" type="date" name="date" value={today()} />
        <input class="input" name="amount" inputmode="numeric" placeholder="Số tiền" value={vnd(t.due)} />
        <select class="input" name="method"><option value="cash">Tiền mặt</option><option value="transfer">Chuyển khoản</option></select>
        <input class="input" name="note" placeholder="Ghi chú" />
        <button class="btn btn-primary">Ghi thu</button>
      </form>
    )}
  </section>

  {order.status === 'cancelled' ? (
    <section class="card mb-4">
      <p class="mb-2">Đã hủy ngày {dmy(order.cancelledAt ?? '')}. {order.cancelReason}</p>
      <form method="post" class="flex gap-2"><input type="hidden" name="_action" value="restore" />
        <select class="input w-48" name="to"><option value="delivered">Khôi phục: Đã giao</option><option value="preorder">Khôi phục: Đặt trước</option></select>
        <button class="btn">Khôi phục</button></form>
    </section>
  ) : (
    <>
      <h2 class="mb-2 font-semibold">Sửa đơn <span class="text-sm font-normal text-stone-500">(giảm giá hiện tại ≈ {pct}%)</span></h2>
      <OrderForm mode={order.status === 'preorder' ? 'preorder' : 'delivered'} input={asInput} customers={customers}
        varieties={varieties} submitLabel="Lưu thay đổi" isEdit />
      <form method="post" class="card mt-4 flex flex-wrap gap-2" onsubmit="return confirm('Hủy đơn này?')">
        <input type="hidden" name="_action" value="cancel" />
        <input class="input max-w-sm" name="reason" placeholder="Lý do hủy" />
        <button class="btn btn-danger">Hủy đơn</button>
      </form>
    </>
  )}
</Layout>
```

`OrderForm` đã có `<input type="hidden" name="_action" value="save">` (Task 6) — trang tạo mới bỏ qua field này.

- [ ] **Step 2: `src/pages/hoa-don/index.astro`**

```astro
---
import Layout from '../../layouts/Layout.astro';
import Money from '../../components/Money.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { loadOrders } from '../../lib/queries';
import { orderTotals } from '../../lib/calc';
import { dmy } from '../../lib/format';

const d = db();
const p = Astro.url.searchParams;
const q = (p.get('q') ?? '').trim().toLowerCase();
const from = p.get('from') ?? '';
const to = p.get('to') ?? '';
const status = p.get('status') ?? 'delivered';
const onlyDue = p.has('no');
const varieties = new Map((await d.select().from(s.varieties)).map((v) => [v.id, v.name]));
let list = (await loadOrders(d)).map((o) => ({ o, t: orderTotals(o) }));
list = list.filter(({ o, t }) =>
  (status === 'all' || o.status === status) &&
  (!q || o.shipName.toLowerCase().includes(q) || o.shipPhone.includes(q)) &&
  (!from || o.deliveryDate >= from) && (!to || o.deliveryDate <= to) &&
  (!onlyDue || t.due > 0));
const sum = (k: 'payable' | 'paid' | 'due') => list.reduce((a, x) => a + x.t[k], 0);
---
<Layout title="Hóa đơn">
  <form class="card mb-4 grid gap-2 sm:grid-cols-[2fr_1fr_1fr_1fr_auto_auto]">
    <input class="input" name="q" value={q} placeholder="Tên khách / SĐT" />
    <input class="input" type="date" name="from" value={from} />
    <input class="input" type="date" name="to" value={to} />
    <select class="input" name="status">
      {[['delivered', 'Đã giao'], ['preorder', 'Đặt trước'], ['cancelled', 'Đã hủy'], ['all', 'Tất cả']].map(([v, l]) =>
        <option value={v} selected={status === v}>{l}</option>)}
    </select>
    <label class="flex items-center gap-1 text-sm"><input type="checkbox" name="no" checked={onlyDue} /> Còn nợ</label>
    <button class="btn">Lọc</button>
  </form>
  <div class="card overflow-x-auto">
    <p class="mb-2 text-sm">{list.length} đơn · Phải trả <Money value={sum('payable')} /> · Đã trả <Money value={sum('paid')} /> · Còn nợ <Money value={sum('due')} class="font-bold" /></p>
    <table class="tbl">
      <thead><tr><th>#</th><th>Ngày giao</th><th>Khách</th><th>Hàng</th><th class="text-right">Phải trả</th><th class="text-right">Còn nợ</th></tr></thead>
      <tbody>
        {list.map(({ o, t }) => (
          <tr>
            <td><a class="text-green-800 underline" href={`/hoa-don/${o.id}`}>{o.id}</a></td>
            <td>{dmy(o.deliveryDate)}</td>
            <td>{o.shipName || 'Khách lẻ'}<div class="text-xs text-stone-500">{o.shipPhone}</div></td>
            <td class="text-xs">{o.items.map((i) => `${varieties.get(i.varietyId) ?? '?'} ${i.qty} ${i.unit}`).join(', ')}</td>
            <td class="text-right"><Money value={t.payable} /></td>
            <td class="text-right"><Money value={t.due} /></td>
          </tr>
        ))}
        {list.length === 0 && <tr><td colspan="6" class="text-stone-500">Không có đơn.</td></tr>}
      </tbody>
    </table>
  </div>
</Layout>
```

- [ ] **Step 3: `src/pages/dat-truoc/index.astro`**

```astro
---
import Layout from '../../layouts/Layout.astro';
import Money from '../../components/Money.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { loadOrders } from '../../lib/queries';
import { orderTotals, stockByVariety } from '../../lib/calc';
import { dmy, today, vnd } from '../../lib/format';
import { lunarLabel } from '../../lib/lunar';

const d = db();
const [orders, varieties, moves] = await Promise.all([loadOrders(d), d.select().from(s.varieties), d.select().from(s.stockMoves)]);
const vname = new Map(varieties.map((v) => [v.id, v]));
const stock = stockByVariety(moves, orders);
const list = orders.filter((o) => o.status === 'preorder').sort((a, b) => a.deliveryDate.localeCompare(b.deliveryDate));
const d0 = today();
---
<Layout title="Đặt trước">
  <a class="btn btn-primary mb-4" href="/dat-truoc/moi">+ Đơn đặt trước mới</a>
  <section class="card mb-4 overflow-x-auto">
    <h2 class="mb-2 font-semibold">Tồn kho so với đặt trước</h2>
    <table class="tbl"><thead><tr><th>Loại giống</th><th class="text-right">Tồn</th><th class="text-right">Đã đặt</th><th class="text-right">Có thể bán</th></tr></thead>
      <tbody>{[...stock].map(([vid, x]) => (
        <tr><td>{vname.get(vid)?.name}</td><td class="text-right">{x.onHand}</td><td class="text-right">{x.reserved}</td>
          <td class:list={['text-right font-semibold', x.available < 0 && 'text-red-700']}>{x.available}</td></tr>))}</tbody></table>
  </section>
  <div class="grid gap-3">
    {list.map((o) => {
      const t = orderTotals(o);
      return (
        <a href={`/hoa-don/${o.id}`} class:list={['card block hover:border-green-600', o.deliveryDate < d0 && 'border-red-300 bg-red-50']}>
          <div class="flex flex-wrap justify-between gap-2">
            <strong>{o.shipName}</strong>
            <span>Giao {dmy(o.deliveryDate)} <span class="text-xs text-stone-500">({lunarLabel(o.deliveryDate)})</span></span>
          </div>
          <div class="text-sm text-stone-600">{o.items.map((i) => `${vname.get(i.varietyId)?.name} ${i.qty} ${i.unit}`).join(', ')}</div>
          <div class="text-sm">Phải trả <Money value={t.payable} /> · Đã cọc <Money value={t.paid} /></div>
        </a>
      );
    })}
    {list.length === 0 && <p class="card text-stone-500">Không có đơn đặt trước.</p>}
  </div>
</Layout>
```

(Bỏ import `vnd` nếu không dùng — build sẽ không lỗi nhưng xóa cho sạch.)

- [ ] **Step 4: `src/pages/khach-hang/[id].astro`** — sửa khách, lịch sử, thu nợ FIFO

```astro
---
import Layout from '../../layouts/Layout.astro';
import Money from '../../components/Money.astro';
import { db } from '../../lib/db';
import * as s from '../../db/schema';
import { eq, sql } from 'drizzle-orm';
import { loadOrders } from '../../lib/queries';
import { allocateFifo, customerDebt, orderTotals } from '../../lib/calc';
import { dmy, today, toInt, vnd } from '../../lib/format';

const d = db();
const id = toInt(Astro.params.id);
const [c] = await d.select().from(s.customers).where(eq(s.customers.id, id));
if (!c) return new Response('Không tìm thấy khách', { status: 404 });
let error = '';
let orders = (await loadOrders(d)).filter((o) => o.customerId === id);

if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  const a = String(f.get('_action'));
  if (a === 'edit') {
    await d.update(s.customers).set({
      name: String(f.get('name') ?? '').trim() || c.name, phone: String(f.get('phone') ?? '').trim(),
      address: String(f.get('address') ?? '').trim(), note: String(f.get('note') ?? '').trim(), updatedAt: sql`(datetime('now'))`,
    }).where(eq(s.customers.id, id));
    return Astro.redirect(`/khach-hang/${id}`);
  }
  if (a === 'collect') {
    const amount = toInt(f.get('amount'));
    const { allocations, leftover } = allocateFifo(orders, amount);
    if (amount <= 0) error = 'Số tiền phải lớn hơn 0.';
    else if (leftover > 0) error = `Khách chỉ còn nợ ${vnd(amount - leftover)} đ. Nhập số nhỏ hơn hoặc bằng.`;
    else {
      const date = String(f.get('date') || today());
      const method = f.get('method') === 'transfer' ? 'transfer' : 'cash';
      await d.batch(allocations.map((x) => d.insert(s.payments).values({ orderId: x.orderId, amount: x.amount, date, method, note: 'Thu nợ' })) as [any, ...any[]]);
      return Astro.redirect(`/khach-hang/${id}`);
    }
  }
}
const debt = customerDebt(orders, id);
---
<Layout title={c.name}>
  {error && <p class="err mb-4">{error}</p>}
  <section class="card mb-4 grid gap-3 sm:grid-cols-2">
    <div><span class="label">Công nợ hiện tại</span><Money value={debt} class="text-2xl font-bold text-amber-800" /></div>
    {debt > 0 && (
      <form method="post" class="grid gap-2 sm:grid-cols-2">
        <input type="hidden" name="_action" value="collect" />
        <input class="input" name="amount" inputmode="numeric" value={vnd(debt)} />
        <input class="input" type="date" name="date" value={today()} />
        <select class="input" name="method"><option value="cash">Tiền mặt</option><option value="transfer">Chuyển khoản</option></select>
        <button class="btn btn-primary">Thu nợ (trừ đơn cũ trước)</button>
      </form>
    )}
  </section>
  <form method="post" class="card mb-4 grid gap-2 sm:grid-cols-2">
    <input type="hidden" name="_action" value="edit" />
    <label><span class="label">Tên</span><input class="input" name="name" value={c.name} required /></label>
    <label><span class="label">SĐT</span><input class="input" name="phone" value={c.phone} /></label>
    <label class="sm:col-span-2"><span class="label">Địa chỉ</span><input class="input" name="address" value={c.address} /></label>
    <label class="sm:col-span-2"><span class="label">Ghi chú</span><input class="input" name="note" value={c.note} /></label>
    <div><button class="btn">Lưu thông tin khách</button></div>
  </form>
  <section class="card overflow-x-auto">
    <h2 class="mb-2 font-semibold">Lịch sử đơn</h2>
    <table class="tbl"><thead><tr><th>#</th><th>Ngày giao</th><th>Trạng thái</th><th class="text-right">Phải trả</th><th class="text-right">Còn nợ</th></tr></thead>
      <tbody>{orders.map((o) => { const t = orderTotals(o); return (
        <tr><td><a class="text-green-800 underline" href={`/hoa-don/${o.id}`}>{o.id}</a></td><td>{dmy(o.deliveryDate)}</td>
          <td>{({ preorder: 'Đặt trước', delivered: 'Đã giao', cancelled: 'Đã hủy' })[o.status]}</td>
          <td class="text-right"><Money value={t.payable} /></td><td class="text-right"><Money value={o.status === 'delivered' ? t.due : 0} /></td></tr>); })}</tbody></table>
  </section>
</Layout>
```

- [ ] **Step 5: Kiểm tra**

`npx vitest run && npm run build`; cập nhật smoke `PAGES` thêm `/hoa-don /dat-truoc /hoa-don/1 /khach-hang/1`; chạy dev + smoke → 200 (cần đơn #1 và khách #1 từ Task 5–6; nếu DB local trống, chạy lại hai lệnh curl POST ở Task 5 Step 7 và Task 6 Step 8 trước).

Thử luồng:
```bash
# trả thêm 100.000 cho đơn 1
curl -s -o /dev/null -w "%{http_code}\n" -X POST http://localhost:4321/hoa-don/1 --data-urlencode "_action=pay" --data-urlencode "amount=100.000" --data-urlencode "date=2026-03-02" --data-urlencode "method=cash"
# trả vượt → 200 (trang báo lỗi), không ghi
curl -s -X POST http://localhost:4321/hoa-don/1 --data-urlencode "_action=pay" --data-urlencode "amount=999.999.999" | grep -c "Không được trả vượt"
# hủy khi có thanh toán → báo lỗi
curl -s -X POST http://localhost:4321/hoa-don/1 --data-urlencode "_action=cancel" | grep -c "Xóa các thanh toán trước"
```
Expected: `302`, `1`, `1`.

- [ ] **Step 6: Commit**

```bash
cd .. && git add web && git commit -m "feat: invoice list/detail, payments, cancel, preorder delivery, customer debt collection

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 8: In phiếu giao hàng

**Files:**
- Create: `web/src/pages/hoa-don/[id]/in.astro`
- Modify: `web/scripts/smoke.sh` (thêm `/hoa-don/1/in`)

**Interfaces:**
- Consumes: `loadOrders`, `loadSettings`, `orderTotals`, `lineTotal`, `vnd`, `dmy`
- Produces: trang in A5. Mẫu theo sheet "Phieu Giao Hang" cũ.

- [ ] **Step 1: `src/pages/hoa-don/[id]/in.astro`**

```astro
---
import { db } from '../../../lib/db';
import * as s from '../../../db/schema';
import { loadOrders, loadSettings } from '../../../lib/queries';
import { lineTotal, orderTotals } from '../../../lib/calc';
import { dmy, toInt, vnd } from '../../../lib/format';
import '../../../styles/global.css';

const d = db();
const id = toInt(Astro.params.id);
const o = (await loadOrders(d)).find((x) => x.id === id);
if (!o) return new Response('Không tìm thấy đơn', { status: 404 });
const cfg = await loadSettings(d);
const vname = new Map((await d.select().from(s.varieties)).map((v) => [v.id, v.name]));
const t = orderTotals(o);
const qr = cfg.bank_code && cfg.bank_account
  ? `https://img.vietqr.io/image/${encodeURIComponent(cfg.bank_code)}-${encodeURIComponent(cfg.bank_account)}-compact.png?amount=${Math.max(t.due, 0)}&addInfo=${encodeURIComponent(`Don ${id}`)}&accountName=${encodeURIComponent(cfg.bank_holder ?? '')}`
  : '';
---
<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8" /><meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Phieu-giao-hang-{id}</title>
  <style>@page { size: A5; margin: 8mm; }</style>
</head>
<body class="bg-stone-100 text-stone-900 print:bg-white">
  <div class="mx-auto flex max-w-[148mm] gap-2 p-3 print:hidden">
    <button class="btn btn-primary" onclick="window.print()">In / Lưu PDF</button>
    <a class="btn" href={`/hoa-don/${id}`}>← Quay lại đơn</a>
  </div>
  <article class="mx-auto max-w-[148mm] bg-white p-5 text-[13px] leading-snug shadow print:max-w-none print:p-0 print:shadow-none">
    <header class="mb-3 text-center">
      <h1 class="text-xl font-extrabold tracking-wide text-green-800">PHIẾU GIAO HÀNG</h1>
      <p class="font-semibold">{cfg.farm_name}</p>
      <p class="text-right text-xs">Số: {id} · Ngày giao: {dmy(o.deliveryDate)}</p>
    </header>
    <section class="mb-2 grid grid-cols-[auto_1fr] gap-x-2">
      <span>Khách hàng:</span><b>{o.shipName || 'Khách lẻ'}</b>
      <span>Số điện thoại:</span><span>{o.shipPhone}</span>
      <span>Địa chỉ giao:</span><span>{o.shipAddress}</span>
      <span>Phương thức:</span><span>{o.deliveryMethod === 'pickup' ? '[ ] Giao tận nơi  [x] Khách đến lấy' : '[x] Giao tận nơi  [ ] Khách đến lấy'}</span>
      {o.note && <><span>Ghi chú:</span><span>{o.note}</span></>}
    </section>
    <table class="mb-2 w-full border-collapse text-[12px]">
      <thead><tr class="bg-green-800 text-white">
        <th class="border border-stone-400 p-1">STT</th><th class="border border-stone-400 p-1 text-left">LOẠI GIỐNG</th>
        <th class="border border-stone-400 p-1">SỐ LƯỢNG</th><th class="border border-stone-400 p-1">ĐVT</th>
        <th class="border border-stone-400 p-1 text-right">ĐƠN GIÁ</th><th class="border border-stone-400 p-1 text-right">THÀNH TIỀN</th></tr></thead>
      <tbody>
        {o.items.map((i, n) => (
          <tr><td class="border border-stone-300 p-1 text-center">{n + 1}</td><td class="border border-stone-300 p-1">{vname.get(i.varietyId)}</td>
            <td class="border border-stone-300 p-1 text-center">{i.qty}</td><td class="border border-stone-300 p-1 text-center">{i.unit}</td>
            <td class="border border-stone-300 p-1 text-right">{vnd(i.price)}</td><td class="border border-stone-300 p-1 text-right">{vnd(lineTotal(i))}</td></tr>
        ))}
      </tbody>
      <tfoot class="font-semibold">
        <tr><td colspan="5" class="border border-stone-300 p-1 text-right">TỔNG TIỀN HÀNG</td><td class="border border-stone-300 p-1 text-right">{vnd(t.gross)}</td></tr>
        {o.discount > 0 && <tr><td colspan="5" class="border border-stone-300 p-1 text-right">GIẢM GIÁ</td><td class="border border-stone-300 p-1 text-right">-{vnd(o.discount)}</td></tr>}
        <tr><td colspan="5" class="border border-stone-300 p-1 text-right">TIỀN CỌC / ĐÃ THANH TOÁN</td><td class="border border-stone-300 p-1 text-right">{vnd(t.paid)}</td></tr>
        <tr class="text-base"><td colspan="5" class="border border-stone-300 p-1 text-right">CÒN LẠI</td><td class="border border-stone-300 p-1 text-right text-red-700">{vnd(t.due)}</td></tr>
      </tfoot>
    </table>
    <section class="mb-3 grid grid-cols-2 text-center text-xs">
      <div><b>NGƯỜI GIAO HÀNG</b><br />(Ký, ghi rõ họ tên)<div class="h-14"></div></div>
      <div><b>KHÁCH HÀNG NHẬN HÀNG</b><br />(Ký, ghi rõ họ tên)<div class="h-14"></div></div>
    </section>
    <section class="mb-2 grid grid-cols-[1fr_auto] items-center gap-3 rounded border border-stone-300 p-2 text-xs">
      <div>
        <b>THÔNG TIN TÀI KHOẢN NHẬN TIỀN</b><br />
        Ngân hàng: {cfg.bank_name}<br />Số tài khoản: <b>{cfg.bank_account}</b><br />Chủ tài khoản: {cfg.bank_holder}
      </div>
      {qr && <div class="text-center"><img src={qr} alt="QR chuyển khoản" class="h-24 w-24" /><span>Quét QR để chuyển khoản</span></div>}
    </section>
    <footer class="text-center text-xs">
      <p>📞 {cfg.farm_phone} | 📍 {cfg.farm_address} | 👤 {cfg.farm_name}</p>
      <p class="italic">{cfg.thank_you}</p>
    </footer>
  </article>
</body>
</html>
```

- [ ] **Step 2: Kiểm tra**

`npm run build`; dev + smoke (thêm `/hoa-don/1/in`) → 200. `curl -s http://localhost:4321/hoa-don/1/in | grep -c "PHIẾU GIAO HÀNG"` → `1`.

- [ ] **Step 3: Commit**

```bash
cd .. && git add web && git commit -m "feat: printable A5 delivery note with VietQR

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 9: Tồn kho

**Files:**
- Create: `web/src/pages/ton-kho.astro`, `web/src/pages/ton-kho.csv.ts`
- Modify: `web/scripts/smoke.sh` (thêm `/ton-kho /ton-kho.csv`)

**Interfaces:**
- Consumes: `stockByVariety`, `loadOrders`, `toQty`, `today`, `dmy`

- [ ] **Step 1: `src/pages/ton-kho.astro`**

```astro
---
import Layout from '../layouts/Layout.astro';
import { db } from '../lib/db';
import * as s from '../db/schema';
import { asc, desc, eq } from 'drizzle-orm';
import { loadOrders } from '../lib/queries';
import { stockByVariety } from '../lib/calc';
import { dmy, today, toInt, toQty } from '../lib/format';

const d = db();
let error = '';
const KIND = { import: 'Nhập / mua giống', propagate: 'Cắm / giâm thêm', adjust: 'Kiểm kê / hư hao (±)' } as const;
if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  if (f.get('_action') === 'delete') {
    await d.delete(s.stockMoves).where(eq(s.stockMoves.id, toInt(f.get('id'))));
    return Astro.redirect('/ton-kho');
  }
  const kind = String(f.get('kind')) as keyof typeof KIND;
  const qty = toQty(f.get('qty'));
  const varietyId = toInt(f.get('variety_id'));
  if (!(kind in KIND)) error = 'Chọn loại nhập kho.';
  else if (!varietyId) error = 'Chọn loại giống.';
  else if (qty === 0 || (kind !== 'adjust' && qty < 0)) error = 'Số lượng phải > 0 (kiểm kê được nhập số âm).';
  else {
    await d.insert(s.stockMoves).values({ date: String(f.get('date') || today()), varietyId, qty, kind, note: String(f.get('note') ?? '').trim() });
    return Astro.redirect('/ton-kho');
  }
}
const [orders, varieties, moves] = await Promise.all([
  loadOrders(d), d.select().from(s.varieties).orderBy(asc(s.varieties.name)),
  d.select().from(s.stockMoves).orderBy(desc(s.stockMoves.date), desc(s.stockMoves.id)),
]);
const stock = stockByVariety(moves, orders);
const vname = new Map(varieties.map((v) => [v.id, v]));
---
<Layout title="Tồn kho">
  {error && <p class="err mb-4">{error}</p>}
  <section class="card mb-4 overflow-x-auto">
    <table class="tbl"><thead><tr><th>Loại giống</th><th class="text-right">Tồn</th><th class="text-right">Đặt trước</th><th class="text-right">Có thể bán</th></tr></thead>
      <tbody>{varieties.map((v) => { const x = stock.get(v.id) ?? { onHand: 0, reserved: 0, available: 0 }; return (
        <tr><td>{v.name} <span class="text-xs text-stone-500">({v.unit})</span></td><td class="text-right">{x.onHand}</td>
          <td class="text-right">{x.reserved}</td><td class:list={['text-right font-semibold', x.available < 0 && 'text-red-700']}>{x.available}</td></tr>); })}</tbody></table>
  </section>
  <form method="post" class="card mb-4 grid gap-2 sm:grid-cols-[1fr_1.5fr_1.5fr_1fr_2fr_auto]">
    <input class="input" type="date" name="date" value={today()} />
    <select class="input" name="variety_id">{varieties.map((v) => <option value={v.id}>{v.name}</option>)}</select>
    <select class="input" name="kind">{Object.entries(KIND).map(([k, l]) => <option value={k}>{l}</option>)}</select>
    <input class="input" name="qty" inputmode="decimal" placeholder="Số lượng" required />
    <input class="input" name="note" placeholder="Ghi chú" />
    <button class="btn btn-primary">Ghi</button>
  </form>
  <section class="card overflow-x-auto">
    <div class="mb-2 flex justify-between"><h2 class="font-semibold">Lịch sử nhập kho</h2><a class="btn" href="/ton-kho.csv">Xuất CSV</a></div>
    <table class="tbl"><thead><tr><th>Ngày</th><th>Loại giống</th><th>Loại</th><th class="text-right">SL</th><th>Ghi chú</th><th></th></tr></thead>
      <tbody>{moves.map((m) => (
        <tr><td>{dmy(m.date)}</td><td>{vname.get(m.varietyId)?.name}</td><td>{KIND[m.kind]}</td><td class="text-right">{m.qty}</td><td>{m.note}</td>
          <td><form method="post" onsubmit="return confirm('Xóa dòng này?')"><input type="hidden" name="_action" value="delete" />
            <input type="hidden" name="id" value={m.id} /><button class="btn btn-danger">Xóa</button></form></td></tr>))}</tbody></table>
  </section>
</Layout>
```

- [ ] **Step 2: `src/pages/ton-kho.csv.ts`**

```ts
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
  return new Response('\uFEFF' + lines.map((l) => l.map(esc).join(',')).join('\r\n'), {
    headers: { 'Content-Type': 'text/csv; charset=utf-8', 'Content-Disposition': 'attachment; filename="lich-su-ton-kho.csv"' },
  });
};
```

- [ ] **Step 3: Kiểm tra + commit**

`npm run build`; smoke → 200. POST thử:
```bash
curl -s -o /dev/null -w "%{http_code}\n" -X POST http://localhost:4321/ton-kho --data-urlencode "date=2026-03-01" --data-urlencode "variety_id=1" --data-urlencode "kind=import" --data-urlencode "qty=100"
```
Expected `302`; trang `/ton-kho` hiện Makoto Tồn = 100 − số đã giao.

```bash
cd .. && git add web && git commit -m "feat: stock page with moves and CSV export

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 10: Chi phí (4 tab) + Sổ Ba mẹ

**Files:**
- Create: `web/src/pages/chi-phi.astro`, `web/src/pages/ba-me.astro`
- Modify: `web/scripts/smoke.sh` (thêm `/chi-phi "/chi-phi?loai=labor" /ba-me`)

**Interfaces:**
- Consumes: `loadExpenses`, `expenseDue`, `familyBalance`, `toInt`, `toQty`, `today`, `dmy`, `vnd`, `Money`

- [ ] **Step 1: `src/pages/chi-phi.astro`**

```astro
---
import Layout from '../layouts/Layout.astro';
import Money from '../components/Money.astro';
import { db } from '../lib/db';
import * as s from '../db/schema';
import { eq, sql } from 'drizzle-orm';
import { loadExpenses } from '../lib/queries';
import { expenseDue } from '../lib/calc';
import { dmy, today, toInt, toQty, vnd } from '../lib/format';

const TABS = { supply: 'Vật tư', labor: 'Nhân công', contractor: 'Đơn vị', other: 'Khoản chi' } as const;
type Cat = keyof typeof TABS;
const raw = Astro.url.searchParams.get('loai') ?? 'supply';
const cat: Cat = raw in TABS ? (raw as Cat) : 'supply';
const editId = toInt(Astro.url.searchParams.get('sua'));
const d = db();
let error = '';
const back = `/chi-phi?loai=${cat}`;

if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  const a = String(f.get('_action'));
  const str = (k: string) => String(f.get(k) ?? '').trim();
  if (a === 'save') {
    const qty = str('qty') ? toQty(str('qty')) : null;
    const price = str('price') ? toInt(str('price')) : null;
    const total = str('total') ? toInt(str('total')) : qty !== null && price !== null ? Math.round(qty * price) : 0;
    const paidNow = toInt(str('paid'));
    if (!str('item')) error = 'Nhập tên vật tư / hạng mục.';
    else if (total <= 0) error = 'Nhập thành tiền, hoặc số lượng × đơn giá.';
    else if (paidNow > total) error = 'Số đã trả không được lớn hơn thành tiền.';
    else {
      const row = { category: cat, date: str('date') || today(), item: str('item'), qty, unit: str('unit'), price, total, vendor: str('vendor'), note: str('note') };
      const eid = toInt(str('id'));
      if (eid) await d.update(s.expenses).set({ ...row, updatedAt: sql`(datetime('now'))` }).where(eq(s.expenses.id, eid));
      else {
        const [e] = await d.insert(s.expenses).values(row).returning({ id: s.expenses.id });
        if (paidNow > 0) await d.insert(s.expensePayments).values({ expenseId: e.id, date: row.date, amount: paidNow, note: 'Trả khi ghi' });
      }
      return Astro.redirect(back);
    }
  } else if (a === 'pay') {
    const eid = toInt(str('id'));
    const e = (await loadExpenses(d)).find((x) => x.id === eid);
    const amount = toInt(str('amount'));
    if (!e) error = 'Không tìm thấy khoản chi.';
    else if (amount <= 0 || amount > expenseDue(e)) error = `Số trả phải từ 1 đến ${vnd(expenseDue(e))} đ.`;
    else {
      await d.insert(s.expensePayments).values({ expenseId: eid, date: str('date') || today(), amount, note: '' });
      return Astro.redirect(back);
    }
  } else if (a === 'delete') {
    await d.delete(s.expenses).where(eq(s.expenses.id, toInt(str('id'))));
    return Astro.redirect(back);
  }
}
const list = (await loadExpenses(d)).filter((e) => e.category === cat);
const editing = list.find((e) => e.id === editId);
const total = list.reduce((a, e) => a + e.total, 0);
const due = list.reduce((a, e) => a + expenseDue(e), 0);
---
<Layout title="Chi phí">
  <nav class="mb-4 flex gap-1 overflow-x-auto">
    {Object.entries(TABS).map(([k, l]) => <a href={`/chi-phi?loai=${k}`} class:list={['btn', k === cat && 'btn-primary']}>{l}</a>)}
  </nav>
  {error && <p class="err mb-4">{error}</p>}
  <form method="post" class="card mb-4 grid gap-2 sm:grid-cols-4">
    <input type="hidden" name="_action" value="save" />
    <input type="hidden" name="id" value={editing?.id ?? ''} />
    <label><span class="label">Ngày</span><input class="input" type="date" name="date" value={editing?.date ?? today()} /></label>
    <label class="sm:col-span-2"><span class="label">{cat === 'supply' ? 'Vật tư' : cat === 'other' ? 'Danh mục' : 'Hạng mục'}</span><input class="input" name="item" value={editing?.item ?? ''} required /></label>
    <label><span class="label">{cat === 'supply' ? 'Người bán' : cat === 'other' ? 'Chi cho' : 'Người / đơn vị làm'}</span><input class="input" name="vendor" value={editing?.vendor ?? ''} /></label>
    <label><span class="label">Số lượng</span><input class="input" name="qty" inputmode="decimal" value={editing?.qty ?? ''} /></label>
    <label><span class="label">ĐVT</span><input class="input" name="unit" value={editing?.unit ?? ''} /></label>
    <label><span class="label">Đơn giá</span><input class="input" name="price" inputmode="numeric" value={editing?.price != null ? vnd(editing.price) : ''} /></label>
    <label><span class="label">Thành tiền (để trống = SL × đơn giá)</span><input class="input" name="total" inputmode="numeric" value={editing ? vnd(editing.total) : ''} /></label>
    {!editing && <label><span class="label">Đã trả ngay</span><input class="input" name="paid" inputmode="numeric" /></label>}
    <label class="sm:col-span-3"><span class="label">Ghi chú</span><input class="input" name="note" value={editing?.note ?? ''} /></label>
    <div class="flex items-end gap-2"><button class="btn btn-primary">{editing ? 'Lưu sửa' : 'Thêm'}</button>{editing && <a class="btn" href={back}>Bỏ</a>}</div>
  </form>
  <section class="card overflow-x-auto">
    <p class="mb-2 text-sm">Tổng <Money value={total} class="font-bold" /> · Còn nợ <Money value={due} class="font-bold text-amber-800" /></p>
    <table class="tbl"><thead><tr><th>Ngày</th><th>Hạng mục</th><th>SL</th><th class="text-right">Thành tiền</th><th class="text-right">Còn nợ</th><th></th></tr></thead>
      <tbody>{list.map((e) => { const dueE = expenseDue(e); return (
        <tr>
          <td>{dmy(e.date)}</td>
          <td>{e.item}{e.vendor && <div class="text-xs text-stone-500">{e.vendor}</div>}{e.note && <div class="text-xs text-stone-500">{e.note}</div>}</td>
          <td>{e.qty ?? ''} {e.unit}{e.price != null && <div class="text-xs text-stone-500">× {vnd(e.price)}</div>}</td>
          <td class="text-right"><Money value={e.total} /></td>
          <td class="text-right"><Money value={dueE} /></td>
          <td class="flex flex-wrap gap-1">
            <a class="btn" href={`${back}&sua=${e.id}`}>Sửa</a>
            {dueE > 0 && <form method="post" class="flex gap-1"><input type="hidden" name="_action" value="pay" /><input type="hidden" name="id" value={e.id} />
              <input class="input w-28" name="amount" inputmode="numeric" value={vnd(dueE)} /><button class="btn">Trả</button></form>}
            <form method="post" onsubmit="return confirm('Xóa khoản này?')"><input type="hidden" name="_action" value="delete" /><input type="hidden" name="id" value={e.id} /><button class="btn btn-danger">Xóa</button></form>
          </td>
        </tr>); })}</tbody></table>
  </section>
</Layout>
```

- [ ] **Step 2: `src/pages/ba-me.astro`**

```astro
---
import Layout from '../layouts/Layout.astro';
import Money from '../components/Money.astro';
import { db } from '../lib/db';
import * as s from '../db/schema';
import { desc, eq } from 'drizzle-orm';
import { familyBalance } from '../lib/calc';
import { dmy, today, toInt, toQty, vnd } from '../lib/format';

const KIND = { lend: 'Ba mẹ nợ (mình chi hộ)', collect: 'Khoản thu (ba mẹ thu hộ)', repay: 'Ba mẹ trả nợ' } as const;
const d = db();
let error = '';
if (Astro.request.method === 'POST') {
  const f = await Astro.request.formData();
  const str = (k: string) => String(f.get(k) ?? '').trim();
  if (str('_action') === 'delete') {
    await d.delete(s.familyLedger).where(eq(s.familyLedger.id, toInt(str('id'))));
    return Astro.redirect('/ba-me');
  }
  const kind = str('kind') as keyof typeof KIND;
  const qty = str('qty') ? toQty(str('qty')) : null;
  const price = str('price') ? toInt(str('price')) : null;
  const amount = str('amount') ? toInt(str('amount')) : qty !== null && price !== null ? Math.round(qty * price) : 0;
  if (!(kind in KIND)) error = 'Chọn loại.';
  else if (amount <= 0) error = 'Nhập số tiền, hoặc số lượng × đơn giá.';
  else {
    await d.insert(s.familyLedger).values({ date: str('date') || today(), kind, item: str('item'), qty, unit: str('unit'), price, amount, method: str('method'), note: str('note') });
    return Astro.redirect('/ba-me');
  }
}
const rows = await d.select().from(s.familyLedger).orderBy(desc(s.familyLedger.date), desc(s.familyLedger.id));
const by = (k: keyof typeof KIND) => rows.filter((r) => r.kind === k).reduce((a, r) => a + r.amount, 0);
---
<Layout title="Sổ Ba mẹ">
  {error && <p class="err mb-4">{error}</p>}
  <section class="card mb-4 grid gap-2 sm:grid-cols-4">
    <div><span class="label">Ba mẹ nợ</span><Money value={by('lend')} /></div>
    <div><span class="label">Khoản thu</span><Money value={by('collect')} /></div>
    <div><span class="label">Đã trả</span><Money value={by('repay')} /></div>
    <div><span class="label">Còn nợ</span><Money value={familyBalance(rows)} class="text-lg font-bold text-amber-800" /></div>
  </section>
  <form method="post" class="card mb-4 grid gap-2 sm:grid-cols-4">
    <label><span class="label">Ngày</span><input class="input" type="date" name="date" value={today()} /></label>
    <label><span class="label">Loại</span><select class="input" name="kind">{Object.entries(KIND).map(([k, l]) => <option value={k}>{l}</option>)}</select></label>
    <label class="sm:col-span-2"><span class="label">Danh mục</span><input class="input" name="item" placeholder="vd: thuốc, giống" /></label>
    <label><span class="label">Số lượng</span><input class="input" name="qty" inputmode="decimal" /></label>
    <label><span class="label">ĐVT</span><input class="input" name="unit" /></label>
    <label><span class="label">Đơn giá</span><input class="input" name="price" inputmode="numeric" /></label>
    <label><span class="label">Số tiền (để trống = SL × đơn giá)</span><input class="input" name="amount" inputmode="numeric" /></label>
    <label><span class="label">Hình thức</span><input class="input" name="method" placeholder="Tiền mặt / CK" /></label>
    <label class="sm:col-span-2"><span class="label">Ghi chú</span><input class="input" name="note" /></label>
    <div class="flex items-end"><button class="btn btn-primary">Thêm</button></div>
  </form>
  <section class="card overflow-x-auto">
    <table class="tbl"><thead><tr><th>Ngày</th><th>Loại</th><th>Danh mục</th><th class="text-right">Số tiền</th><th></th></tr></thead>
      <tbody>{rows.map((r) => (
        <tr><td>{dmy(r.date)}</td><td>{KIND[r.kind]}</td>
          <td>{r.item}{r.qty != null && <span class="text-xs text-stone-500"> · {r.qty} {r.unit} × {vnd(r.price ?? 0)}</span>}{r.note && <div class="text-xs text-stone-500">{r.note}</div>}</td>
          <td class:list={['text-right', r.kind === 'repay' && 'text-green-700']}>{r.kind === 'repay' ? '−' : ''}<Money value={r.amount} /></td>
          <td><form method="post" onsubmit="return confirm('Xóa dòng này?')"><input type="hidden" name="_action" value="delete" /><input type="hidden" name="id" value={r.id} /><button class="btn btn-danger">Xóa</button></form></td></tr>))}</tbody></table>
  </section>
</Layout>
```

- [ ] **Step 3: Kiểm tra + commit**

`npx vitest run && npm run build`; smoke → 200. POST thử:
```bash
curl -s -o /dev/null -w "%{http_code}\n" -X POST "http://localhost:4321/chi-phi?loai=supply" --data-urlencode "_action=save" --data-urlencode "date=2026-03-01" --data-urlencode "item=Xơ dừa" --data-urlencode "qty=10" --data-urlencode "price=56.000" --data-urlencode "paid=100.000"
curl -s -o /dev/null -w "%{http_code}\n" -X POST http://localhost:4321/ba-me --data-urlencode "kind=lend" --data-urlencode "item=thuốc" --data-urlencode "amount=20.000.000"
```
Expected `302`, `302`. `/chi-phi?loai=supply` hiện Còn nợ 460.000 đ.

```bash
cd .. && git add web && git commit -m "feat: expenses (supply/labor/contractor/other) and family ledger

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 11: Báo cáo + Trang chủ

**Files:**
- Create: `web/src/pages/bao-cao.astro`
- Modify: `web/src/pages/index.astro`, `web/scripts/smoke.sh` (thêm `/bao-cao`)

**Interfaces:**
- Consumes: `periodReport`, `monthlySales`, `stockByVariety`, `customerDebt`, `orderTotals`, `loadOrders`, `loadExpenses`

- [ ] **Step 1: `src/pages/bao-cao.astro`**

```astro
---
import Layout from '../layouts/Layout.astro';
import Money from '../components/Money.astro';
import { db } from '../lib/db';
import { loadOrders, loadExpenses } from '../lib/queries';
import { periodReport, monthlySales } from '../lib/calc';
import { today, dmy } from '../lib/format';

const d0 = today();
const p = Astro.url.searchParams;
const from = p.get('from') || `${d0.slice(0, 7)}-01`;
const to = p.get('to') || d0;
const year = Number(to.slice(0, 4));
const d = db();
const [orders, expenses] = await Promise.all([loadOrders(d), loadExpenses(d)]);
const r = periodReport({ from, to }, orders, expenses);
const months = monthlySales(year, orders);
const CAT = { supply: 'Vật tư', labor: 'Nhân công', contractor: 'Đơn vị', other: 'Khoản chi' } as const;
const quick = [
  ['Tháng này', `${d0.slice(0, 7)}-01`, d0],
  ['Năm nay', `${d0.slice(0, 4)}-01-01`, d0],
  ['Từ trước đến nay', '2000-01-01', d0],
];
const chartData = { months, cats: Object.keys(CAT).map((k) => CAT[k as keyof typeof CAT]), catValues: Object.values(r.expenseByCategory) };
---
<Layout title="Báo cáo">
  <form class="card mb-4 flex flex-wrap items-end gap-2">
    <label><span class="label">Từ</span><input class="input" type="date" name="from" value={from} /></label>
    <label><span class="label">Đến</span><input class="input" type="date" name="to" value={to} /></label>
    <button class="btn btn-primary">Xem</button>
    {quick.map(([l, f, t]) => <a class="btn" href={`/bao-cao?from=${f}&to=${t}`}>{l}</a>)}
  </form>
  <p class="mb-2 text-sm text-stone-600">Kỳ {dmy(from)} – {dmy(to)}</p>
  <section class="mb-4 grid gap-3 sm:grid-cols-3">
    <div class="card"><span class="label">Doanh số (hàng đã giao)</span><Money value={r.sales} class="text-xl font-bold" /></div>
    <div class="card"><span class="label">Thực thu (tiền đã nhận)</span><Money value={r.cashIn} class="text-xl font-bold" /></div>
    <div class="card"><span class="label">Chi phí</span><Money value={r.expenseTotal} class="text-xl font-bold" /></div>
    <div class="card"><span class="label">Lợi nhuận (doanh số − chi phí)</span><Money value={r.profit} class="text-xl font-bold text-green-800" /></div>
    <div class="card"><span class="label">Khách còn nợ (hiện tại)</span><Money value={r.customerDebt} class="text-xl font-bold text-amber-800" /></div>
    <div class="card"><span class="label">Mình còn nợ người bán / nhân công</span><Money value={r.payables} class="text-xl font-bold text-red-700" /></div>
  </section>
  <section class="mb-4 grid gap-3 sm:grid-cols-2">
    <div class="card"><h2 class="mb-2 font-semibold">Chi phí theo loại</h2>
      <ul class="mb-2 text-sm">{Object.entries(r.expenseByCategory).map(([k, v]) => <li class="flex justify-between"><span>{CAT[k as keyof typeof CAT]}</span><Money value={v} /></li>)}</ul>
      <canvas id="pie" height="220"></canvas></div>
    <div class="card"><h2 class="mb-2 font-semibold">Doanh số theo tháng {year}</h2><canvas id="bar" height="220"></canvas></div>
  </section>
  <script type="application/json" id="chart-data" set:html={JSON.stringify(chartData)} />
  <script is:inline src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
  <script is:inline>
    const c = JSON.parse(document.getElementById('chart-data').textContent);
    const money = (v) => new Intl.NumberFormat('vi-VN').format(v) + ' đ';
    new Chart(document.getElementById('pie'), { type: 'doughnut', data: { labels: c.cats, datasets: [{ data: c.catValues, backgroundColor: ['#15803d', '#ca8a04', '#2563eb', '#9ca3af'] }] },
      options: { plugins: { tooltip: { callbacks: { label: (x) => `${x.label}: ${money(x.raw)}` } } } } });
    new Chart(document.getElementById('bar'), { type: 'bar', data: { labels: ['T1','T2','T3','T4','T5','T6','T7','T8','T9','T10','T11','T12'], datasets: [{ label: 'Doanh số', data: c.months, backgroundColor: '#15803d' }] },
      options: { plugins: { legend: { display: false }, tooltip: { callbacks: { label: (x) => money(x.raw) } } }, scales: { y: { ticks: { callback: (v) => new Intl.NumberFormat('vi-VN', { notation: 'compact' }).format(v) } } } } });
  </script>
</Layout>
```

- [ ] **Step 2: Thay `src/pages/index.astro`**

```astro
---
import Layout from '../layouts/Layout.astro';
import Money from '../components/Money.astro';
import { db } from '../lib/db';
import * as s from '../db/schema';
import { loadOrders } from '../lib/queries';
import { customerDebt, orderTotals, stockByVariety } from '../lib/calc';
import { dmy, today } from '../lib/format';
import { lunarLabel } from '../lib/lunar';

const d = db();
const [orders, varieties, moves] = await Promise.all([loadOrders(d), d.select().from(s.varieties), d.select().from(s.stockMoves)]);
const stock = stockByVariety(moves, orders);
const d0 = today();
const in7 = new Date(Date.parse(d0) + 7 * 86400_000).toISOString().slice(0, 10);
const upcoming = orders.filter((o) => o.status === 'preorder' && o.deliveryDate <= in7).sort((a, b) => a.deliveryDate.localeCompare(b.deliveryDate));
const vname = new Map(varieties.map((v) => [v.id, v.name]));
---
<Layout title="Trang chủ">
  <p class="mb-4 text-sm text-stone-600">Hôm nay {dmy(d0)} · {lunarLabel(d0)}</p>
  <section class="mb-4 grid grid-cols-2 gap-3 sm:grid-cols-4">
    <a href="/giao-hang/moi" class="btn btn-primary py-4 text-base">+ Giao hàng</a>
    <a href="/dat-truoc/moi" class="btn py-4 text-base">+ Đặt trước</a>
    <a href="/hoa-don?no=1" class="btn py-4 text-base">Đơn còn nợ</a>
    <a href="/ton-kho" class="btn py-4 text-base">Nhập kho</a>
  </section>
  <section class="mb-4 grid gap-3 sm:grid-cols-2">
    <div class="card"><span class="label">Khách còn nợ</span><Money value={customerDebt(orders)} class="text-2xl font-bold text-amber-800" /></div>
    <div class="card"><span class="label">Có thể bán</span>
      <ul class="text-sm">{varieties.filter((v) => v.active).map((v) => <li class="flex justify-between"><span>{v.name}</span><b>{stock.get(v.id)?.available ?? 0} {v.unit}</b></li>)}</ul></div>
  </section>
  <section class="card">
    <h2 class="mb-2 font-semibold">Đặt trước cần giao trong 7 ngày</h2>
    <ul class="grid gap-2">
      {upcoming.map((o) => (
        <li><a class:list={['block rounded-lg border p-2 hover:border-green-600', o.deliveryDate < d0 ? 'border-red-300 bg-red-50' : 'border-stone-200']} href={`/hoa-don/${o.id}`}>
          <b>{dmy(o.deliveryDate)}</b> · {o.shipName} · {o.items.map((i) => `${vname.get(i.varietyId)} ${i.qty} ${i.unit}`).join(', ')} · còn <Money value={orderTotals(o).due} /></a></li>
      ))}
      {upcoming.length === 0 && <li class="text-stone-500">Không có.</li>}
    </ul>
  </section>
</Layout>
```

- [ ] **Step 3: Kiểm tra + commit**

`npx vitest run && npm run build`; smoke → toàn 200.

```bash
cd .. && git add web && git commit -m "feat: report page with charts and dashboard home

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 12: Chuyển dữ liệu Vật tư cũ

**Files:**
- Create: `web/scripts/import_vattu.py`

**Interfaces:**
- Consumes: bảng `expenses`, `expense_payments` (Task 2). File nguồn `../Phieu-giao-hang-v22.xlsm`, sheet `Vật tư`, dữ liệu từ dòng 3, cột A–J = STT, Ngày, Vật tư, Đơn giá, ĐVT, Số lượng, Thành tiền, Đã thanh toán, Còn nợ, Ghi chú.

- [ ] **Step 1: `scripts/import_vattu.py`**

```python
"""Sinh SQL chuyển sheet 'Vật tư' cũ sang expenses(category='supply').

Chạy: python scripts/import_vattu.py > scripts/vattu.sql
Rồi:  npx wrangler d1 execute vuonuom --local --file=scripts/vattu.sql
"""
import datetime
import pathlib
import sys

import openpyxl

SRC = pathlib.Path(__file__).resolve().parents[2] / "Phieu-giao-hang-v22.xlsm"


def q(v):
    return "NULL" if v is None else "'" + str(v).replace("'", "''") + "'"


def main():
    ws = openpyxl.load_workbook(SRC, read_only=True, data_only=True)["Vật tư"]
    out = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        _, date, item, price, unit, qty, total, paid, _, note = (list(row) + [None] * 10)[:10]
        if not item:
            continue
        if isinstance(date, datetime.datetime):
            date = date.date().isoformat()
        total = int(total or round((qty or 0) * (price or 0)))
        if total <= 0:
            continue
        out.append(
            "INSERT INTO expenses (category, date, item, qty, unit, price, total, note) VALUES "
            f"('supply', {q(date or '2026-01-01')}, {q(item)}, {q(qty)}, {q(unit or '')}, "
            f"{q(int(price) if price else None)}, {total}, {q(note or '')});"
        )
        if paid:
            out.append(
                "INSERT INTO expense_payments (expense_id, date, amount, note) VALUES "
                f"((SELECT max(id) FROM expenses), {q(date or '2026-01-01')}, {int(paid)}, 'Chuyển từ Excel');"
            )
    sys.stdout.reconfigure(encoding="utf-8")
    print("\n".join(out))


if __name__ == "__main__":
    main()
```

- [ ] **Step 2: Chạy và kiểm tra (local)**

```bash
cd "D:/Vibe Coding/VuonUom/web"
python scripts/import_vattu.py > scripts/vattu.sql
head -5 scripts/vattu.sql
npx wrangler d1 execute vuonuom --local --file=scripts/vattu.sql
npx wrangler d1 execute vuonuom --local --command "SELECT item, total FROM expenses WHERE category='supply' ORDER BY id LIMIT 5"
```
Expected: có dòng `Xơ dừa | 28000000`, `Mô mẹ Makoto | 66000000`, `Thùng + Băng keo | 1380000`.

- [ ] **Step 3: Commit**

```bash
cd .. && git add web/scripts && git commit -m "feat: one-off import of legacy supply sheet

Co-Authored-By: Claude Sonnet 5.5 <noreply@anthropic.com>"
```

---

### Task 13: Deploy + Cloudflare Access — KHÔNG làm trong lần thực thi này

Để người điều phối làm cùng chủ tài khoản: `wrangler login`, `wrangler d1 create vuonuom` (thay `database_id`), `wrangler d1 migrations apply vuonuom --remote`, `wrangler secret put OWNER_EMAIL`, `wrangler deploy`, gắn custom domain hoặc route, tạo Access application (One-time PIN, policy email chủ). Executor dừng sau Task 12 và báo cáo.

---

## Báo cáo cuối (executor)

Sau Task 12, trả lời ngắn gọn:
1. Task nào xong, task nào lệch plan và vì sao (kèm hash commit).
2. Output `npx vitest run` và `bash scripts/smoke.sh` lần cuối.
3. Mọi chỗ phải sửa khác plan (API thư viện khác, v.v.).
