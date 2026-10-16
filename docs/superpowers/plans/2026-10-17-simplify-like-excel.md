# Đơn giản hóa Vườn Ươm Web — giống form Excel gốc

> **Người thực hiện:** làm **tuần tự Task 1 → Task 12**. Sau MỖI task: `npx vitest run` pass + `npm run build` pass + `git commit`. Đọc hết file này trước khi bắt đầu.

## 0. Bối cảnh & mục tiêu

- Repo `D:\Vibe Coding\VuonUom` (git, nhánh master). App ở `web/` (Astro 7 SSR + Cloudflare Workers + D1 + Drizzle + Tailwind 4). Windows + Git Bash. wrangler đã đăng nhập.
- Người dùng phản hồi: **"nhiều chức năng quá, chỉ cần đơn giản; nhìn phải siêu đơn giản, siêu dễ hiểu; giao diện giống sát Excel cũ"**.
- Ảnh tham chiếu (chụp từ app Excel VBA cũ) trong `docs/design/vba-screens/`:
  `01-menu-chinh`, `02-giao-hang`, `03-chon-tra-cuu`, `04-tra-cuu-dat-truoc`, `05-tra-cuu-don-hang`, `06-chon-nhan-cong`, `07-nhan-cong-cam-vi`, `08-cong-don-vi`, `09-menu-khac`, `10-thong-ke-bao-cao`, `11-vat-tu`, `12-phieu-giao-hang-pdf`, `13-xu-ly-don-hang`. PDF phiếu gốc: `docs/design/phieu-giao-hang-goc.pdf`.
  Nếu bạn không xem được ảnh: **mọi chi tiết cần thiết đã được mô tả bằng chữ trong file này** — làm theo chữ.
- Ảnh thương hiệu gốc (trích từ file Excel) trong `docs/design/media/`: `image4.png` = logo tròn Hồng Phúc Farm, `image1.png` = dải gạch ngang có bông hoa ở giữa, `image2.png` = icon ngân hàng màu xanh lá, `image3.jpeg` = mã QR tĩnh.

### Nguyên tắc
1. Ít màn hình, ít nút. Mỗi màn hình làm **một việc**. Đi theo menu như Excel: Trang chủ → nút to → màn hình → **Quay lại**.
2. Chữ **to, đậm**, nhãn bên trái ô nhập, nút **to màu pastel** như Excel.
3. **Không** thanh điều hướng/sidebar nữa. Chỉ có một thanh tiêu đề mỏng: nút "🏠 Trang chủ" + tên màn hình.
4. Giữ nguyên logic tính tiền đã có test trong `web/src/lib/calc.ts` (không đổi hành vi các hàm hiện có, không sửa expected của test cũ).
5. Tiếng Việt có dấu đầy đủ trên giao diện.

## 1. Sơ đồ màn hình mới (toàn bộ app)

```
/                     MENU CHÍNH: [Giao Hàng] [Tìm Kiếm] [Nhân công] [Khác] [Đăng xuất]
├─ /giao-hang         Form GIAO HÀNG (tạo đơn / đặt trước / khách mới + công nợ cũ)
├─ /tim-kiem          TRA CỨU: tab [Đơn hàng] [Đặt trước] → bấm 1 dòng → hộp XỬ LÝ ĐƠN
│   └─ /hoa-don/[id]       Sửa đơn (dùng lại form Giao hàng)
│   └─ /hoa-don/[id]/in    PHIẾU GIAO HÀNG (in / lưu PDF)
├─ /nhan-cong         chọn: [Công cắm vỉ] [Công dọn vỉ] [Hủy]
│   ├─ /nhan-cong/cam-vi
│   └─ /nhan-cong/don-vi
└─ /khac              MENU KHÁC: [Thống kê báo cáo] [Vật tư] [Khách hàng] [Cài đặt] [Thoát]
    ├─ /bao-cao        (nút "Chỉnh sửa" tồn kho → /ton-kho)
    ├─ /vat-tu
    ├─ /khach-hang , /khach-hang/[id]
    └─ /cai-dat
```
Đường dẫn cũ phải **redirect 302** (không 404): `/giao-hang/moi`→`/giao-hang`, `/dat-truoc/moi`→`/giao-hang`, `/dat-truoc`→`/tim-kiem?loai=dat-truoc`, `/hoa-don`→`/tim-kiem`, `/chi-phi`→`/khac`, `/ba-me`→ giữ như hiện tại (đến khách "Ba mẹ").

## 2. Phong cách giao diện "Excel"

- Nền trang `#F0F0F0`. Ô nhập: nền trắng, viền 1px `#A0A0A0`, góc vuông, chữ **đậm** 18px (mobile 16px), cao ≥ 44px.
- Nhãn: chữ **đậm**, 18px (`md:text-lg`), đứng bên trái ô (trên mobile thì ở trên ô).
- Nút: góc vuông, viền 1px `#A0A0A0`, bóng `1px 1px 0 #808080`, chữ **đen đậm** 18px, cao ≥ 48px. Màu nền theo đúng Excel:
  - xanh lá `#C0FFC0` · xanh ngọc `#C0FFFF` · vàng `#FFFFC0` · cam đào `#FFE0C0` · hồng `#FFC0C0` · nút Tìm kiếm xanh đậm `#0000C0` chữ trắng · nút Tìm kiếm nhân công cam `#FFC080`.
- Chỉ chế độ sáng (bỏ dark mode). Font: Arial, Helvetica, "Segoe UI", sans-serif.
- Bảng danh sách: nền trắng, viền ngoài `#A0A0A0`, tiêu đề cột **đậm**, dính trên đầu khi cuộn, dòng cách nhau bằng đường kẻ mảnh, rê chuột/nhấn vào dòng đổi nền `#C0FFFF` 40%.

## 3. Luồng dữ liệu (đơn giản hóa — KHÔNG đổi bảng trừ 1 cột mới ở Task 2)

| Việc người dùng làm | Ghi vào đâu |
|---|---|
| Giao hàng / lưu đơn | `orders(status=delivered)` + `order_items` + (nếu có tiền cọc/đã trả) `payments` |
| Đặt trước | như trên nhưng `status=preorder`; tiền cọc → `payments` |
| Khách mới + Công nợ cũ | `customers` + `family_ledger(kind='lend', item='Nợ cũ')` (sổ ghi nợ riêng). Không có sản phẩm → **chỉ** lưu khách + nợ cũ, không tạo đơn |
| Trả nợ / Tất toán 1 đơn | `payments` |
| Giao đơn đặt trước | `orders.status: preorder → delivered`, `delivery_date = hôm nay` |
| Hủy đơn | `orders.status = cancelled` (chỉ khi đơn chưa có thanh toán, như hiện tại) |
| Công cắm vỉ | `expenses(category='labor', qty=số vỉ, unit='Vỉ', price=đơn giá/vỉ, total)` **+** `stock_moves(kind='propagate', qty=số Thiên, expense_id=…)` (cây cắm xong vào kho) |
| Công dọn vỉ | `expenses(category='contractor', item=hạng mục, total)` |
| Vật tư | `expenses(category='supply')` (màn hình cũng hiện dòng `other` cũ) |
| Trạng thái thanh toán (cắm vỉ/dọn vỉ/vật tư) | "Đã thanh toán" = có 1 dòng `expense_payments` bằng đúng `total`; "Chưa thanh toán" = không có dòng nào. Bấm ô trạng thái để đảo. |
| Nhập/điều chỉnh tồn kho tay | `stock_moves(kind='import'|'adjust')` ở `/ton-kho` |

Công thức (đã có trong `calc.ts`, dùng lại): tồn kho = Σstock_moves − Σ số lượng đơn đã giao; có thể bán = tồn − đặt trước; nợ khách = `customerTotalDebt`; doanh số/thu/chi/lợi nhuận = `periodReport`.

---

## Task 1 — CSS kiểu Excel + Layout mới + tài nguyên thương hiệu

**Files:** `web/src/styles/global.css` (viết lại), `web/src/layouts/Layout.astro` (viết lại), tạo `web/public/brand/{logo.png,divider.png,bank.png,qr.jpeg}`.

1. Chép ảnh:
```bash
mkdir -p web/public/brand
cp docs/design/media/image4.png web/public/brand/logo.png
cp docs/design/media/image1.png web/public/brand/divider.png
cp docs/design/media/image2.png web/public/brand/bank.png
cp docs/design/media/image3.jpeg web/public/brand/qr.jpeg
```
2. `global.css` — viết lại **đúng như sau** (giữ tên class cũ `btn input label card tbl err` để các trang chưa sửa vẫn đúng kiểu):
```css
@import "tailwindcss";

/* Máy tính đủ cao: trang "fit" nằm gọn 1 khung, không cuộn trang. Chỉ màn hình, không áp khi in. */
@custom-variant desk (@media screen and (min-width: 1024px) and (min-height: 600px));

@theme {
  --font-sans: Arial, Helvetica, "Segoe UI", sans-serif;
  --color-xl-bg: #f0f0f0;
  --color-xl-line: #a0a0a0;
  --color-xl-green: #c0ffc0;
  --color-xl-cyan: #c0ffff;
  --color-xl-yellow: #ffffc0;
  --color-xl-peach: #ffe0c0;
  --color-xl-pink: #ffc0c0;
  --color-xl-blue: #0000c0;
  --color-xl-orange: #ffc080;
  --color-brand-brown: #6b4226;
  --color-brand-olive: #7f9a3c;
  --color-brand-navy: #1f3a5f;
  --color-brand-peach: #fbe3d3;
  /* tên cũ, để code cũ không vỡ */
  --color-accent: #0000c0;
  --color-red: #c00000;
  --color-green: #2e7d32;
  --color-orange: #b45309;
  --color-bg: #ffffff;
  --color-bg2: #f0f0f0;
  --color-fill: #e8e8e8;
  --color-label: #000000;
  --color-label2: #555555;
  --color-sep: #d0d0d0;
  --color-bar: #f0f0f0;
}
:root { color-scheme: light; }

@layer base {
  body { @apply bg-xl-bg font-sans text-black; }
}

@layer components {
  .label { @apply mb-1 block text-base font-bold text-black md:text-lg; }
  .input { @apply min-h-11 w-full border border-xl-line bg-white px-2 text-base font-semibold text-black outline-none focus:border-xl-blue focus:ring-2 focus:ring-xl-blue/30 md:text-lg; }
  .input[readonly] { @apply bg-xl-bg; }
  .btn { @apply inline-flex min-h-12 select-none items-center justify-center gap-2 border border-xl-line bg-white px-4 text-base font-bold text-black shadow-[1px_1px_0_#808080] active:translate-y-px active:shadow-none disabled:opacity-40 md:text-lg; }
  .btn-green { @apply bg-xl-green; }
  .btn-cyan { @apply bg-xl-cyan; }
  .btn-yellow { @apply bg-xl-yellow; }
  .btn-peach { @apply bg-xl-peach; }
  .btn-pink { @apply bg-xl-pink; }
  .btn-blue { @apply bg-xl-blue text-white; }
  .btn-orange { @apply bg-xl-orange; }
  .btn-primary { @apply bg-xl-cyan; }
  .btn-danger { @apply bg-xl-pink; }
  .card { @apply border border-xl-line bg-white p-3; }
  .tbl { @apply w-full border-collapse bg-white text-sm md:text-base; }
  .tbl th { @apply sticky top-0 z-[1] border-b-2 border-xl-line bg-white px-2 py-1.5 text-left font-bold whitespace-nowrap; }
  .tbl td { @apply border-b border-[#e0e0e0] px-2 py-1.5 align-top; }
  .tbl tbody tr[data-href], .tbl tbody tr.clickable { @apply cursor-pointer hover:bg-xl-cyan/40; }
  .err { @apply border-2 border-[#c00000] bg-white p-2 font-bold text-[#c00000]; }
  .ok { @apply border-2 border-[#2e7d32] bg-white p-2 font-bold text-[#2e7d32]; }
  /* hàng nhãn | ô (máy tính) */
  .fld { @apply block md:grid md:grid-cols-[10rem_1fr] md:items-center md:gap-2; }
  .fld > .label { @apply md:mb-0; }
  .menu-btn { @apply btn min-h-28 text-2xl md:min-h-40 md:text-5xl; }
}
```
3. `Layout.astro` — viết lại: props `title: string`, `fit?: boolean`, `home?: boolean` (true ở trang `/`). Cấu trúc:
```astro
---
import '../styles/global.css';
interface Props { title: string; fit?: boolean; home?: boolean }
const { title, fit = false, home = false } = Astro.props;
---
<!doctype html>
<html lang="vi">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <link rel="icon" href="/brand/logo.png" />
    <link rel="apple-touch-icon" href="/brand/logo.png" />
    <title>{title} · Vườn Ươm</title>
  </head>
  <body class:list={['min-h-screen', fit && 'desk:flex desk:h-dvh desk:flex-col']}>
    <header class="flex h-11 shrink-0 items-center gap-3 border-b border-xl-line bg-white px-3 print:hidden">
      {!home && <a href="/" class="font-bold text-xl-blue">🏠 Trang chủ</a>}
      <span class="truncate text-base font-bold">{title}</span>
    </header>
    <main class:list={['mx-auto w-full max-w-7xl p-2 md:p-4 print:max-w-none print:p-0', fit && 'desk:min-h-0 desk:flex-1']}>
      <slot />
    </main>
  </body>
</html>
```
Không còn sidebar, không còn thanh tab dưới, không còn script thu gọn. Xóa `@custom-variant collapsed` nếu có.

4. Kiểm tra `npm run build` (các trang cũ có thể trông lạ nhưng phải build được) → commit `style: excel look + simple header layout`.

## Task 2 — Migration: nối kho với công cắm vỉ

1. `web/src/db/schema.ts`, bảng `stockMoves`: thêm `expenseId: integer('expense_id').references(() => expenses.id, { onDelete: 'cascade' })`. (Khai báo `stockMoves` đang ở TRÊN `expenses` → dùng callback `() => expenses.id` là được.)
2. `cd web && npx drizzle-kit generate --name stock_expense` → kiểm tra SQL chỉ là `ALTER TABLE stock_moves ADD expense_id integer REFERENCES expenses(id) ON DELETE cascade` (hoặc tương đương).
3. `npx wrangler d1 migrations apply vuonuom --local` → commit.

## Task 3 — Lịch dùng chung có ngày âm (`DateInput.astro`)

**Tạo** `web/src/components/DateInput.astro`. Mọi chỗ nhập ngày trong app (form giao hàng, bộ lọc Từ ngày/Đến ngày, nhân công, vật tư, tồn kho, trả nợ…) phải dùng component này thay cho `<input type="date">`.

Yêu cầu:
- Props: `name: string`, `value: string` (ISO `YYYY-MM-DD`, rỗng = hôm nay), `id?: string`, `showLunar?: boolean = true`.
- Hiển thị: một nút trông như ô nhập: bên trái `16/10/2026` (đậm), bên phải ô xám nhỏ `07/09 ÂL` (ngày/tháng âm, 2 chữ số). Có `<input type="hidden" name={name}>` mang giá trị ISO để form gửi đi.
- Bấm vào → bảng lịch bật lên (ngay dưới ô; trên màn hình < 768px thì là tấm phủ cố định ở đáy màn hình, rộng 100%).
- Bảng lịch: đầu bảng `‹  Tháng 10 / 2026  ›` (bấm ‹ › đổi tháng). Hàng thứ: `T2 T3 T4 T5 T6 T7 CN` (CN chữ đỏ). Lưới 6 hàng × 7 cột, tuần bắt đầu Thứ 2. Mỗi ô: **số ngày dương to** (đậm, 18px) và **ngày âm nhỏ** bên dưới (12px, xám); nếu là mùng 1 âm thì hiện `1/9` màu đỏ. Ngày ngoài tháng: chữ nhạt. Hôm nay: viền xanh `#0000C0`. Ngày đang chọn: nền `#C0FFFF`, viền đậm.
- Chân bảng: nút `Hôm nay` (vàng) và `Đóng`.
- Chọn ngày → cập nhật hidden input + chữ hiển thị, đóng bảng, và `hidden.dispatchEvent(new Event('change', { bubbles: true }))`.
- Bấm ra ngoài hoặc phím Esc → đóng.
- Nhiều `DateInput` trên cùng trang hoạt động độc lập. Script viết 1 lần trong component (Astro tự gộp), khởi tạo mọi phần tử `[data-date-field]` chưa có `data-ready`.
- Dùng `solarToLunar` từ `../lib/lunar` (import trong `<script>` của Astro, Astro tự bundle).

Mã tham khảo (dùng nguyên được):
```astro
---
import { solarToLunar } from '../lib/lunar';
import { today } from '../lib/format';
interface Props { name: string; value?: string; id?: string; showLunar?: boolean }
const { name, value, id, showLunar = true } = Astro.props;
const iso = value || today();
const [y, m, d] = iso.split('-').map(Number);
const l = solarToLunar(d, m, y);
const p2 = (n: number) => String(n).padStart(2, '0');
---
<div class="date-field relative" data-date-field>
  <input type="hidden" name={name} id={id} value={iso} />
  <button type="button" class="input flex items-center justify-between gap-2 text-left" data-open>
    <span data-solar>{`${p2(d)}/${p2(m)}/${y}`}</span>
    {showLunar && <span data-lunar class="rounded border border-xl-line bg-xl-bg px-1.5 text-sm font-semibold text-[#555]">{`${p2(l.day)}/${p2(l.month)}${l.leap ? 'N' : ''} ÂL`}</span>}
  </button>
  <div data-pop hidden class="fixed inset-x-0 bottom-0 z-50 border border-xl-line bg-white p-2 shadow-lg md:absolute md:inset-x-auto md:bottom-auto md:left-0 md:top-full md:mt-1 md:w-[22rem]"></div>
</div>

<script>
  import { solarToLunar } from '../lib/lunar';
  const p2 = (n: number) => String(n).padStart(2, '0');
  const toIso = (y: number, m: number, d: number) => `${y}-${p2(m)}-${p2(d)}`;
  const todayIso = () => new Date(Date.now() + 7 * 3600_000).toISOString().slice(0, 10);

  function init(root: HTMLElement) {
    if (root.dataset.ready) return;
    root.dataset.ready = '1';
    const hidden = root.querySelector('input[type=hidden]') as HTMLInputElement;
    const pop = root.querySelector('[data-pop]') as HTMLElement;
    const solarEl = root.querySelector('[data-solar]') as HTMLElement;
    const lunarEl = root.querySelector('[data-lunar]') as HTMLElement | null;
    let [vy, vm] = hidden.value.split('-').map(Number);

    function setValue(iso: string) {
      hidden.value = iso;
      const [y, m, d] = iso.split('-').map(Number);
      solarEl.textContent = `${p2(d)}/${p2(m)}/${y}`;
      if (lunarEl) { const l = solarToLunar(d, m, y); lunarEl.textContent = `${p2(l.day)}/${p2(l.month)}${l.leap ? 'N' : ''} ÂL`; }
      hidden.dispatchEvent(new Event('change', { bubbles: true }));
    }

    function render() {
      const first = new Date(Date.UTC(vy, vm - 1, 1));
      const offset = (first.getUTCDay() + 6) % 7; // Thứ 2 = 0
      const start = new Date(Date.UTC(vy, vm - 1, 1 - offset));
      const sel = hidden.value, now = todayIso();
      let cells = '';
      for (let i = 0; i < 42; i++) {
        const dt = new Date(start.getTime() + i * 86400_000);
        const y = dt.getUTCFullYear(), m = dt.getUTCMonth() + 1, d = dt.getUTCDate();
        const iso = toIso(y, m, d);
        const l = solarToLunar(d, m, y);
        const lun = l.day === 1 ? `<span class="text-[#c00000]">${l.day}/${l.month}</span>` : `${l.day}`;
        const cls = [
          'flex flex-col items-center justify-center h-12 border',
          m !== vm ? 'text-[#aaa]' : (i % 7 === 6 ? 'text-[#c00000]' : 'text-black'),
          iso === sel ? 'bg-xl-cyan border-black font-bold' : iso === now ? 'border-xl-blue border-2' : 'border-transparent hover:bg-xl-bg',
        ].join(' ');
        cells += `<button type="button" data-iso="${iso}" class="${cls}"><span class="text-lg font-bold leading-none">${d}</span><span class="text-xs leading-none mt-0.5">${lun}</span></button>`;
      }
      pop.innerHTML = `
        <div class="flex items-center justify-between mb-1">
          <button type="button" data-nav="-1" class="btn min-h-10 px-3">‹</button>
          <b class="text-lg">Tháng ${vm} / ${vy}</b>
          <button type="button" data-nav="1" class="btn min-h-10 px-3">›</button>
        </div>
        <div class="grid grid-cols-7 text-center text-sm font-bold">${['T2','T3','T4','T5','T6','T7','CN'].map((t, i) => `<span class="${i === 6 ? 'text-[#c00000]' : ''}">${t}</span>`).join('')}</div>
        <div class="grid grid-cols-7">${cells}</div>
        <div class="mt-2 flex gap-2"><button type="button" data-today class="btn btn-yellow flex-1">Hôm nay</button><button type="button" data-close class="btn flex-1">Đóng</button></div>`;
    }

    const open = () => { [vy, vm] = hidden.value.split('-').map(Number); render(); pop.hidden = false; };
    const close = () => { pop.hidden = true; };
    root.querySelector('[data-open]')!.addEventListener('click', () => (pop.hidden ? open() : close()));
    pop.addEventListener('click', (e) => {
      const t = (e.target as HTMLElement).closest('button') as HTMLButtonElement | null;
      if (!t) return;
      if (t.dataset.nav) { vm += Number(t.dataset.nav); if (vm < 1) { vm = 12; vy--; } if (vm > 12) { vm = 1; vy++; } render(); }
      else if (t.dataset.iso) { setValue(t.dataset.iso); close(); }
      else if ('today' in t.dataset) { setValue(todayIso()); close(); }
      else if ('close' in t.dataset) close();
    });
    document.addEventListener('click', (e) => { if (!root.contains(e.target as Node)) close(); });
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
  }
  const boot = () => document.querySelectorAll<HTMLElement>('[data-date-field]').forEach(init);
  boot();
  document.addEventListener('astro:page-load', boot);
</script>
```
Kiểm tra: tạo trang tạm không cần — sẽ kiểm ở Task 4. Commit.

## Task 4 — Form GIAO HÀNG (`/giao-hang`) — giống ảnh `02-giao-hang`

**Files:** viết lại `web/src/components/OrderForm.astro`; sửa `web/src/lib/orders.ts` + `orders.test.ts`; tạo `web/src/pages/giao-hang/index.astro`; `giao-hang/moi.astro` và `dat-truoc/moi.astro` thành redirect 302 về `/giao-hang`.

### 4a. Logic (`orders.ts`) — TDD

Thêm vào `OrderInput`: `opening: number` (công nợ cũ của khách MỚI, VNĐ).
Sửa `parseOrderForm(f, status, isEdit)`:
- Đọc `opening = toInt(f.get('opening'))` (chỉ có ý nghĩa khi `newCustomer`; nếu không phải khách mới thì gán 0).
- Khách: form gửi `customer_id` (hidden: id khách cũ, rỗng nếu không khớp) và `ship_name` (tên gõ vào ô Khách hàng). Quy tắc mới: `customer_id` có số → khách cũ; rỗng + `ship_name` khác rỗng và khác "Khách lẻ" (không phân biệt hoa thường) → **khách mới** (`newCustomer = true`); rỗng + tên rỗng hoặc "Khách lẻ" → khách lẻ. **Giữ tương thích** giá trị cũ `customer_id=new` (= khách mới).
- Không có sản phẩm (`items.length === 0`):
  - nếu `newCustomer && opening > 0 && !isEdit` → **hợp lệ** (chỉ lưu khách + công nợ cũ).
  - ngược lại → lỗi `'Phải có ít nhất 1 loại giống với số lượng > 0.'` (giữ nguyên chuỗi này).
- Các quy tắc cũ giữ nguyên (khách lẻ phải trả đủ 100%, đặt trước phải có khách, cọc ≤ phải trả, giảm giá ≤ tổng).
- `opening < 0` → lỗi `'Công nợ cũ không được âm.'`

Sửa `createOrder(d, input)` → trả về `Promise<number | null>`:
- `resolveCustomer` như cũ; nếu `input.newCustomer && input.opening > 0` → thêm `familyLedger { customerId, date: input.deliveryDate, kind: 'lend', item: 'Nợ cũ', amount: input.opening }`.
- Nếu `items.length === 0` → **không** tạo đơn, trả `null`.
- Còn lại như cũ, trả id đơn.

Thêm test vào `orders.test.ts` (giữ test cũ; test cũ dùng `customer_id: 'new'` vẫn phải pass):
```ts
it('khách mới gõ tên (customer_id rỗng) → newCustomer', () => {
  const { input, errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: 'Cô Bảy' }), 'delivered', false);
  expect(errors).toEqual([]); expect(input.newCustomer).toBe(true);
});
it('gõ "Khách lẻ" → khách lẻ', () => {
  const { input } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: 'khách lẻ', discount_value: '0', deposit: '1.900.000' }), 'delivered', false);
  expect(input.newCustomer).toBe(false); expect(input.customerId).toBeNull();
});
it('khách mới chỉ nhập công nợ cũ, không có sản phẩm → hợp lệ', () => {
  const { input, errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: 'Chú Tám', opening: '2.500.000', variety_id: [''], qty: [''], unit: [''], price: [''] }), 'delivered', false);
  expect(errors).toEqual([]); expect(input.opening).toBe(2500000); expect(input.items).toEqual([]);
});
it('khách cũ không sản phẩm → lỗi', () => {
  const { errors } = parseOrderForm(fd({ ...base, variety_id: [''], qty: [''], unit: [''], price: [''] }), 'delivered', false);
  expect(errors).toContain('Phải có ít nhất 1 loại giống với số lượng > 0.');
});
it('công nợ cũ chỉ áp cho khách mới', () => {
  const { input } = parseOrderForm(fd({ ...base, opening: '999' }), 'delivered', false);
  expect(input.opening).toBe(0);
});
```
(Thêm `opening: ''` vào object `base` nếu cần.)

### 4b. Giao diện form (`OrderForm.astro`) — bố cục như ảnh Excel

Props giữ như cũ (`mode`, `input`, `customers`, `varieties`, `errors`, `submitLabel` — bỏ prop này, `isEdit`, `fit`) + `backHref?: string = '/'`.

Bố cục (máy tính: 2 cột; điện thoại: 1 cột xếp dọc theo đúng thứ tự dưới):

**Khối trên — cột trái:**
- `Ngày giao:` → `<DateInput name="delivery_date" value=… id="delivery_date">` (hiện cả ngày âm).
- `Khách hàng:` → `<input class="input" name="ship_name" id="customer_name" list="customer-list" placeholder="Khách lẻ" autocomplete="off">` + `<datalist id="customer-list">` gồm `<option value="Tên khách">SĐT</option>` cho mỗi khách. `<input type="hidden" name="customer_id" id="customer_id">`. Ngay dưới ô: dòng nhỏ `id="customer-hint"`: "Khách lẻ" / "Khách cũ" / "**Khách mới** — sẽ được lưu vào danh sách" (xanh lá).
- `Số điện thoại:`, `Địa chỉ:` (ô nhập).

**Khối trên — cột phải:**
- `Công nợ cũ:` → ô `name="opening" id="opening"`: khách cũ → **readonly**, hiện tổng nợ hiện tại (`debt` của `CustomerOption`, định dạng `1.200.000`), nền xám; khách mới → **cho nhập** (nền trắng, placeholder "Nhập nợ cũ nếu có"); khách lẻ → readonly `0`.
- `Giảm giá:` → ô số (`name="discount_value"`) + chữ `%` (luôn là %, `<input type="hidden" name="discount_mode" value="pct">`). Khách cũ: tự điền `lastDiscountPct`.
- `Ghi chú:` → ô `name="note"`.
- Phương thức giao: 2 ô chọn `( ) Giao tận nơi  ( ) Khách đến lấy` (`name="delivery_method"`, `ship`/`pickup`, mặc định `ship`). Ngày lập (`order_date`) = hidden, bằng ngày giao khi tạo mới.

**Đường kẻ ngang nét đứt** (`border-t-2 border-dashed border-xl-line`).

**Dòng nhập sản phẩm:** `Loại giống:` (select các giống đang bán, mặc định giống đầu tiên) · `Số lượng:` · `ĐVT:` (tự điền theo giống) · `Đơn giá:` (tự điền giá mặc định, định dạng nghìn) · nút **[Thêm sản phẩm]** (cyan). Bấm → thêm 1 dòng vào bảng dưới, xóa ô số lượng. Bấm 1 dòng trong bảng → đưa lên ô nhập để sửa, nút đổi thành **[Cập nhật]**. Mỗi dòng có nút `✕` xóa.

**Bảng:** `STT | Loại giống | Số lượng | ĐVT | Đơn giá | Thành tiền | ✕`, mỗi dòng giữ hidden `variety_id/qty/unit/price` (tên field như cũ). Trên máy tính khi `fit`: bảng là phần duy nhất co giãn và tự cuộn (`desk:flex-1 desk:min-h-0 overflow-auto`).

**Khối tổng (canh phải, chữ to đậm):**
`Tổng tiền hàng:` [ô readonly] · `Tiền cọc / Đã thanh toán:` [ô `name="deposit"` nhập được, định dạng nghìn] + select nhỏ Tiền mặt/Chuyển khoản (`deposit_method`) · `Còn lại:` [ô readonly, chữ đỏ nếu > 0]. (Ô cọc chỉ hiện khi tạo mới; khi sửa đơn ẩn, thanh toán xử lý ở hộp xử lý đơn.)

**Hàng nút cuối (một hàng, cao 56px):**
- Bên **trái**: **[Đặt trước]** (xanh lá) — chỉ hiện khi tạo mới. Là `<button name="_action" value="preorder">`. Mờ đi (disabled) khi đang là Khách lẻ.
- Bên **phải**, theo thứ tự trái→phải: **[Quay lại]** (vàng, link về `backHref`), **[Xóa]** (hồng), **[Lưu]** (cyan, `<button name="_action" value="save">`).
  - Tạo mới: **Xóa** = xóa trắng form (confirm "Xóa hết thông tin đang nhập?").
  - Sửa đơn: **Xóa** = hủy đơn: `<button name="_action" value="cancel" formnovalidate onclick="return confirm('Hủy đơn này?')">`.

**JavaScript trong form (vanilla):**
- Dữ liệu khách nhúng `<script type="application/json" id="customers-data">` (đã có `debt`, `lastDiscountPct`, `phone`, `address`).
- Khi ô Khách hàng thay đổi (`input`): tìm khách có `name` trùng khớp **không phân biệt hoa thường, bỏ khoảng trắng đầu/cuối**. Khớp → set `customer_id`, điền SĐT/địa chỉ (chỉ khi các ô đó đang rỗng hoặc đang là của khách trước), Công nợ cũ readonly = `debt`, giảm giá = `lastDiscountPct`, hint "Khách cũ". Không khớp và có chữ (khác "khách lẻ") → `customer_id=''`, Công nợ cũ cho nhập, hint "Khách mới". Rỗng → khách lẻ.
- Tính lại tổng mỗi khi đổi sản phẩm/giảm giá/cọc. Ô tiền tự định dạng `1.200.000` khi gõ.
- Nút Đặt trước disabled khi khách lẻ.

### 4c. Trang `/giao-hang/index.astro`
- `Layout title="Giao hàng" fit`. Nhận POST: `const action = f.getAll('_action').at(-1)` → `status = action === 'preorder' ? 'preorder' : 'delivered'`. `parseOrderForm(f, status, false)`.
- Lỗi → render lại form với dữ liệu đã nhập (`input`) + khung `.err` liệt kê lỗi ở đầu form.
- `createOrder` trả `null` (chỉ công nợ cũ) → redirect `/khach-hang/<id khách mới>?ok=1`. Để có id: sửa `createOrder` trả `{ orderId: number | null; customerId: number | null }` **hoặc** tra khách theo tên mới nhất — chọn cách đầu (đổi kiểu trả về, sửa mọi chỗ gọi).
- Tạo đơn `delivered` → redirect thẳng `/hoa-don/<id>/in` (in phiếu). `preorder` → redirect `/tim-kiem?loai=dat-truoc&ok=1`.
- Trên máy tính 1366×768 form phải vừa 1 màn hình (không cuộn trang) — đo bằng `document.documentElement.scrollHeight === innerHeight` nếu có trình duyệt; nếu không, đảm bảo cấu trúc flex như mô tả.

Commit sau 4a, và sau 4b+4c.

## Task 5 — Màn hình TRA CỨU (`/tim-kiem`) + hộp XỬ LÝ ĐƠN

**Files:** tạo `web/src/pages/tim-kiem.astro`; `hoa-don/index.astro` và `dat-truoc/index.astro` → redirect 302.

- Đầu trang: 2 nút tab to: **[Đơn hàng]** (xanh lá) và **[Đặt trước]** (cyan); tab đang chọn có viền đen 2px. Query `?loai=don-hang` (mặc định) | `dat-truoc`.
- Hàng lọc (giống ảnh 05): `Từ ngày:` [DateInput, mặc định ngày 1 tháng này] `Đến ngày:` [DateInput, mặc định hôm nay] `Khách hàng:` [ô có datalist tên khách, trống = "Tất cả khách hàng"; tìm theo tên **hoặc** SĐT, chứa chuỗi, không phân biệt hoa thường] **[Tìm kiếm]** (xanh đậm `btn-blue`) **[Xuất Excel]** (xanh lá). Form GET.
- Lọc theo `delivery_date` trong khoảng. Tab Đơn hàng: `status = delivered`; tab Đặt trước: `status = preorder`. (Đơn đã hủy không hiện.)
- Hàng tổng (ô readonly như Excel):
  - Đơn hàng: `Tổng tiền:` (Σ phải trả) `Đã thanh toán:` `Còn lại:` `Số lượng cây đã đặt:` (Σ qty) `Thiên`.
  - Đặt trước: `Tổng cọc nhận:` `Tồn kho cây (Thiên):` (Σ onHand mọi giống) `Tổng đặt trước:` (Σ qty) `Còn lại sau khi đặt trước:` (tồn − đặt, đỏ nếu âm).
- Bảng (mỗi **dòng sản phẩm** một hàng, thông tin đơn chỉ hiện ở dòng đầu của đơn):
  - Đơn hàng: `Ngày giao | Khách hàng | Số điện thoại | Địa chỉ | Loại giống | Số lượng | ĐVT | Đơn giá | Thành tiền | Tổng tiền | Đã thanh toán | Còn lại | Ghi chú`.
  - Đặt trước: `Ngày đặt | Ngày giao | Khách hàng | Số điện thoại | Địa chỉ | Loại giống | Số lượng | Đơn giá | Đặt cọc` (đơn quá hạn giao: chữ ngày giao màu đỏ đậm + nhãn "Trễ X ngày").
  - Bảng cuộn ngang được trên điện thoại. Trên máy tính trang `fit`, bảng chiếm phần còn lại và tự cuộn.
- **Bấm một dòng** → mở `<dialog id="xu-ly">` (giống ảnh 13), nội dung:
  - Khung nền cam đào `#FFE0C0`, chữ to đậm: `Khách hàng: …`, `Ngày giao: …`, `Số điện thoại: …`, `Tổng cộng đơn: …`, `Đã thanh toán: …`, `Còn lại: …`.
  - 4 nút to 2×2:
    - Đơn hàng: **[In hóa đơn (PDF)]** vàng → `/hoa-don/<id>/in`; **[Sửa hóa đơn]** xanh lá → `/hoa-don/<id>`; **[Trả nợ / Tất toán]** cyan → mở phần nhập: `Số tiền` (mặc định = còn lại), `Ngày` (DateInput), `Tiền mặt/Chuyển khoản`, nút **[Lưu]** — POST tới `/hoa-don/<id>` `_action=pay` rồi quay về `/tim-kiem?…` (thêm field ẩn `back` chứa URL hiện tại; trang `[id]` redirect về `back` nếu có và bắt đầu bằng `/tim-kiem`); **[Hủy hóa đơn]** hồng → POST `_action=cancel` (confirm).
    - Đặt trước: **[In phiếu]** vàng; **[Sửa]** xanh lá; **[Giao hàng]** cyan → POST `_action=deliver` (`/hoa-don/[id]` đã có, sau đó vào trang in); **[Hủy]** hồng.
  - Nút **[Đóng]** dưới cùng.
  - Dữ liệu cho dialog: mỗi `<tr>` có `data-order='{"id":..,"name":..,"date":..,"phone":..,"total":..,"paid":..,"due":..,"status":..}'` (JSON, escape `<`).
- **Xuất Excel**: dùng SheetJS như `cai-dat.astro` (`<script is:inline src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js">`), xuất đúng các cột của bảng đang xem, tên file `TraCuu_DonHang_<từ>_<đến>.xlsx` hoặc `TraCuu_DatTruoc_…`. Dữ liệu lấy từ `<script type="application/json" id="rows-data">`.
- `?ok=1` → hiện khung `.ok` "Đã lưu." ở đầu trang.

Commit.

## Task 6 — Trang sửa đơn `/hoa-don/[id]` gọn lại

- Dùng `OrderForm` (isEdit, `backHref` = `/tim-kiem?loai=…` theo trạng thái đơn). Nút: **[Quay lại] [Xóa] [Lưu]** bên phải (như Task 4b). `Lưu` (`_action=save`) xong → redirect `back` hoặc `/tim-kiem`.
- Dưới form: khối **"Thanh toán"** nhỏ: bảng `Ngày | Hình thức | Số tiền | [Xóa]` + dòng nhập trả nợ (Số tiền mặc định = còn lại, DateInput, Tiền mặt/CK, **[Lưu]**). Giữ các `_action` hiện có: `pay`, `delete-payment`, `cancel`, `restore`, `deliver`. Đơn đã hủy: chỉ hiện thông tin + nút **[Khôi phục]**.
- Bỏ các phần thừa khác trên trang. Đọc `_action` bằng `f.getAll('_action').at(-1)`.
- Sau `pay`/`cancel`/`deliver`: nếu form có `back` hợp lệ (bắt đầu bằng `/tim-kiem`) → redirect về đó; `deliver` → `/hoa-don/<id>/in`.

Commit.

## Task 7 — PHIẾU GIAO HÀNG (in) giống PDF gốc, CHỮ TO, CÓ VIỀN

**File:** viết lại `web/src/pages/hoa-don/[id]/in.astro`. Khổ **A4 dọc** (`@page { size: A4; margin: 10mm }`). Toàn bộ trong một khung có **viền bo góc** 2px màu `#7F9A3C` (xanh ô liu), góc bo 18px, padding 24px. Kích thước chữ (khi in A4):

1. **Đầu phiếu** (2 cột): trái = logo `/brand/logo.png` cao 150px. Phải (canh giữa):
   - `PHIẾU GIAO HÀNG` — **36px**, đậm, màu nâu `#6B4226`, chữ in hoa.
   - ảnh `/brand/divider.png` rộng 300px.
   - `Hồng Phúc Farm – Vườn Ươm Cúc Makoto` (lấy `settings.farm_name`) — 20px, nghiêng, nâu.
   - dòng canh phải: `Ngày giao: 16/10/2026` — 22px, đậm nghiêng, xám `#666`.
2. **Thông tin khách** (2 cột, 18px):
   - trái: `Khách hàng:` + tên **26px đậm**; `Số điện thoại:` …; `Địa chỉ giao:` ….
   - phải: `Phương thức giao : [x] Giao tận nơi  [ ] Khách đến lấy` (đánh dấu theo `delivery_method`); `Ghi chú : ` + ghi chú hoặc dòng chấm `…………`.
3. **Bảng hàng** viền đen 1px, góc ngoài bo 14px (`border-separate` + `overflow-hidden rounded-[14px] border`), chữ 18px:
   - Tiêu đề nền `#FBE3D3`, chữ in hoa đậm 15px: `STT | LOẠI GIỐNG | SỐ LƯỢNG | ĐVT (Thiên) | ĐƠN GIÁ | THÀNH TIỀN`.
   - Dòng hàng canh giữa, thành tiền canh phải. **Luôn đủ tối thiểu 5 dòng** (thêm dòng trống).
   - Khối tổng bên phải dưới bảng (cùng khung): `TỔNG TIỀN HÀNG` | **24px**; nếu có giảm giá: `GIẢM GIÁ` | `-…`; `TIỀN CỌC / ĐÃ THANH TOÁN` | số (trống nếu 0); `CÒN LẠI` | **24px đậm**, ô nền `#FBE3D3`.
4. **Chữ ký** (2 cột, canh giữa): `NGƯỜI GIAO HÀNG` / `KHÁCH HÀNG NHẬN HÀNG` (18px đậm), dưới `(Ký, ghi rõ họ tên)` nghiêng xám, khoảng trống 70px, dòng chấm.
5. **Khung tài khoản** viền 2px `#1F3A5F`, bo 18px: trái icon `/brand/bank.png` 70px; giữa `THÔNG TIN TÀI KHOẢN NHẬN TIỀN` (đậm 18px) rồi 3 dòng `Ngân hàng : Vietcombank`, `Số tài khoản : 0561000622321` (đậm), `Chủ tài khoản : Hoa Hồng Phúc` (lấy từ settings, 17px); phải: chữ nghiêng `Quét QR để chuyển khoản` + ảnh QR 140px. QR: ảnh VietQR động (`https://img.vietqr.io/image/<bank_code>-<bank_account>-compact.png?amount=<còn lại>&addInfo=Don <id>&accountName=<bank_holder>`) — `onerror` thì đổi sang `/brand/qr.jpeg`.
6. **Chân phiếu** canh giữa, nâu đậm 17px: `📞 0975805211   |   📍 Ka Đô - Lâm Đồng   |   👤 Hồng Phúc Farm - Vườn Ươm Cúc Makoto` (từ settings), dòng dưới `Cảm ơn quý khách đã tin tưởng và ủng hộ!` 22px đậm nghiêng nâu.
7. Trên màn hình (không in): thanh nút trên cùng `[🖨 In / Lưu PDF]` (cyan) `[Quay lại]` (vàng, về `/tim-kiem`). Trang nền xám, phiếu nền trắng có bóng, rộng 210mm, co theo màn hình điện thoại (`max-w-full`, chữ thu nhỏ bằng `transform: scale` KHÔNG dùng — thay vào đó dùng đơn vị `clamp()` cho cỡ chữ hoặc chấp nhận cuộn ngang).
8. `print-color-adjust: exact` cho mọi phần tử. `<title>` = `PhieuGiaoHang_<id>_<tên-không-dấu>_<ngày>` (giữ cách tính slug hiện có).

Commit.

## Task 8 — Trang chủ = MENU CHÍNH, và MENU KHÁC

- `pages/index.astro` viết lại (`Layout home`), giống ảnh 01: lưới 2 cột, mỗi nút **rất to** (`menu-btn`):
  - **[Giao Hàng]** xanh lá → `/giao-hang` · **[Tìm Kiếm]** cyan → `/tim-kiem`
  - **[Nhân công]** vàng → `/nhan-cong` · **[Khác]** cam đào → `/khac`
  - **[Đăng xuất]** hồng, chiếm cả hàng → `/cdn-cgi/access/logout`
  - Trên điện thoại: 1 cột, mỗi nút cao ~96px, chữ 28px.
  - Dưới các nút (nhỏ, không bắt buộc nhìn): 1 dòng chữ xám `Hôm nay 16/10/2026 · 07/09 Âm lịch`.
  - **Bỏ** mọi thẻ số liệu cũ trên trang chủ.
- Tạo `pages/khac.astro` (`Layout title="Khác"`), giống ảnh 09: lưới 2 cột nút to: **[Thống kê báo cáo]** xanh lá → `/bao-cao` · **[Vật tư]** cyan → `/vat-tu` · **[Khách hàng]** cam đào → `/khach-hang` · **[Cài đặt]** vàng → `/cai-dat` · **[Thoát]** hồng cả hàng → `/`.
- `pages/chi-phi.astro` → redirect 302 `/khac`.

Commit.

## Task 9 — NHÂN CÔNG

- `pages/nhan-cong/index.astro`: giống ảnh 06 — 2 nút **[Công cắm vỉ]** xanh lá → `/nhan-cong/cam-vi`, **[Công dọn vỉ]** cyan → `/nhan-cong/don-vi`, dưới **[Hủy]** hồng → `/`.
- `pages/nhan-cong/cam-vi.astro` (giống ảnh 07, `Layout fit`):
  - Hàng 1: `Từ ngày:` [DateInput, mặc định ngày 1 tháng này] `Đến ngày:` [DateInput, hôm nay] **[Tìm kiếm]** (cam `btn-orange`, form GET) **[Thêm mới]** (xanh lá, mở `<dialog>` form thêm) **[Xuất File]** (cyan, SheetJS xuất bảng đang xem).
  - Hàng 2–3 (ô readonly): `Tổng tiền công cắm vỉ:` `… VNĐ`; `Tổng cây tồn kho (Thiên):` (Σ onHand mọi giống, toàn thời gian); `Tổng số lượng cây đã cắm (Thiên):` (Σ Thiên của các dòng trong kỳ).
  - Bảng: `Ngày | Số lượng (Vỉ) | Đơn giá (VNĐ/Vỉ) | Thành tiền | Số lượng (Thiên) | Trạng thái thanh toán | Ghi chú | [Xóa]`. Ô trạng thái là nút nhỏ: "Đã thanh toán" (nền xanh lá) / "Chưa thanh toán" (nền hồng); bấm để đảo (POST `_action=toggle-paid`).
  - Dialog **Thêm mới**: `Ngày` (DateInput), `Loại giống` (select giống đang bán, mặc định giống đầu), `Số lượng (Vỉ)`, `Đơn giá (VNĐ/Vỉ)`, `Thành tiền` (tự = vỉ × đơn giá, readonly), `Số lượng cây (Thiên)`, `Đã thanh toán` (checkbox), `Ghi chú`; nút **[Hủy]** vàng, **[Lưu]** cyan.
  - Lưu (một `db.batch`): `expenses { category:'labor', date, item:'Công cắm vỉ', qty: vỉ, unit:'Vỉ', price, total, note }`, `stock_moves { date, varietyId, qty: thiên, kind:'propagate', note:'Cắm vỉ', expenseId: (SELECT max(id) FROM expenses) }`, nếu đã thanh toán thêm `expense_payments { expenseId: (SELECT max(id) FROM expenses), date, amount: total }`. Validate: vỉ > 0, đơn giá ≥ 0, thiên ≥ 0.
  - Xóa (`_action=delete`, confirm): xóa `expenses` theo id (stock_moves + expense_payments xóa theo cascade — nếu D1 không cascade vì `PRAGMA foreign_keys`, xóa thủ công stock_moves/expense_payments có `expense_id` đó trước, trong cùng batch).
  - Chỉ hiện dòng `category='labor'`. Dòng labor cũ không có stock_move → cột Thiên hiện trống.
- `pages/nhan-cong/don-vi.astro` (giống ảnh 08, `Layout fit`): hàng lọc như trên (Tìm Kiếm cam, Thêm mới xanh lá, Xuất File cyan); `Tổng tiền dọn vỉ:` `… VNĐ`; bảng `Ngày tháng | Hạng mục chính | Tổng số tiền | Trạng thái thanh toán | Ghi chú | [Xóa]`; dialog Thêm mới: Ngày, Hạng mục chính (datalist các hạng mục đã dùng), Tổng số tiền, Đã thanh toán, Ghi chú. Ghi `expenses { category:'contractor', item, total }` (+ `expense_payments` nếu đã thanh toán). Toggle trạng thái và Xóa như cam-vi.
- Hàm dùng chung cho toggle (đặt trong `web/src/lib/expenses.ts`, mới): `async function setPaid(d: DB, expenseId: number, paid: boolean)` — xóa mọi `expense_payments` của expense đó, nếu `paid` thì chèn 1 dòng `amount = total`, `date = hôm nay`. Dùng ở cả 3 trang (cắm vỉ, dọn vỉ, vật tư).

Commit.

## Task 10 — VẬT TƯ (`/vat-tu`) và THỐNG KÊ BÁO CÁO (`/bao-cao`)

- `pages/vat-tu.astro` (giống ảnh 11, `Layout fit`):
  - Khối nhập phía trên (2 hàng): `Tổng tiền vật tư:` [readonly, Σ total các dòng đang hiện] `Ngày tháng:` [DateInput] `Ghi chú:` [ô] — và — `Nhập vật tư:` [ô + datalist tên vật tư đã từng nhập] `Đơn giá:` `ĐVT:` `Số lượng:`; nút **[Thêm mới]** cyan to bên phải (cao 2 hàng). Chọn tên vật tư đã có → tự điền ĐVT + đơn giá lần gần nhất.
  - Bảng: `STT | Ngày tháng | Vật tư | Đơn giá | ĐVT | Số lượng | Thành tiền | Trạng thái thanh toán | Ghi chú | [Xóa]` — hiện `category in ('supply','other')`, mới nhất trên cùng. Trạng thái: toggle như Task 9 (dòng vật tư mới thêm mặc định **Đã thanh toán**).
  - Dưới cùng: **[Xuất Excel]** xanh lá (trái), **[Đóng]** hồng (phải, về `/khac`).
- `pages/bao-cao.astro` (giống ảnh 10): tiêu đề **THỐNG KÊ BÁO CÁO** rất to (40px đậm, canh giữa). Hàng lọc nhỏ: `Từ ngày` `Đến ngày` (DateInput, mặc định 01/01 năm nay → hôm nay) **[Xem]**.
  - Cột trái (nhãn đậm 20px + ô readonly chữ to):
    - `Tổng cây tồn kho:` [Σ onHand] + nút **[Chỉnh sửa]** cyan → `/ton-kho`
    - `Tổng đặt hàng:` = `sales` (doanh số kỳ)
    - `Tổng cắm vỉ:` = Σ expenses labor trong kỳ
    - `Tổng dọn vỉ:` = Σ contractor trong kỳ
    - `Tổng vật tư:` = Σ supply + other trong kỳ
    - `Tổng doanh thu:` = `cashIn` (tiền đã thu trong kỳ)
    - `Khách còn nợ:` = Σ `debt` mọi khách (gồm sổ nợ riêng)
    - `Tổng lợi nhuận:` = `profit` (doanh số − chi phí)
    - Mọi số dạng `1.200.000 VNĐ`.
  - Cột phải: 2 biểu đồ Chart.js (CDN cdnjs 4.4.1 như hiện có): **CƠ CẤU KHOẢN CHI (VNĐ)** — doughnut 3 phần Cắm vỉ / Dọn vỉ / Vật tư (chú thích kèm số rút gọn, vd `89.3M`); **TỔNG QUAN TÀI CHÍNH (VNĐ)** — cột 3 cột: Khoản chi, Khoản thu (=cashIn), Lợi nhuận. Màu: xanh `#4472C4`, đỏ `#C0504D`, xanh lá `#9BBB59` (màu Excel).
  - Dưới cột trái: **[Xuất file Excel]** xanh lá (xuất bảng 8 chỉ số + chi tiết chi phí trong kỳ bằng SheetJS), **[Đóng]** hồng → `/khac`.
- `pages/ton-kho.astro`: đổi sang kiểu Excel (Layout title "Tồn kho", dùng DateInput, nút màu Excel, nút **[Quay lại]** vàng về `/bao-cao`). Logic giữ nguyên. Dòng `propagate` có `expense_id` (từ cắm vỉ): hiện chữ "Từ công cắm vỉ" và **không** có nút Xóa (xóa ở trang cắm vỉ).

Commit.

## Task 11 — KHÁCH HÀNG & CÀI ĐẶT gọn lại

- `khach-hang/index.astro`: ô tìm (tên/SĐT) + **[Tìm kiếm]** xanh đậm; bảng `Tên | SĐT | Địa chỉ | Còn nợ` (dòng bấm được → chi tiết); bỏ form thêm khách ở trang này (thêm khách = gõ tên mới ở màn Giao hàng; có thể nhập công nợ cũ ở đó). Nút **[Quay lại]** vàng → `/khac`. Hiện tổng `Khách còn nợ`.
- `khach-hang/[id].astro`: trên cùng 3 ô readonly to: `Nợ đơn hàng` · `Sổ ghi nợ riêng` · `Tổng còn nợ`. Thông tin khách (Tên, SĐT, Địa chỉ, Ghi chú) + nút phải: **[Quay lại] [Xóa] [Lưu]** (Xóa = xóa khách, giữ quy tắc chặn hiện có). Bảng "Lịch sử đơn" (bấm dòng → `/hoa-don/<id>`). "Sổ ghi nợ riêng": chỉ còn 2 loại để chọn khi thêm: **Ghi nợ thêm** (`lend`) và **Trả nợ** (`repay`); dòng `collect` cũ vẫn hiển thị nhãn "Thu hộ". Form thêm: Ngày (DateInput), Loại, Nội dung, Số tiền, **[Lưu]**. Bỏ các ô SL/ĐVT/Đơn giá/Hình thức khỏi form (cột DB giữ nguyên). Giữ "Thu nợ (trừ đơn cũ trước)" nhưng gọn: 1 ô số tiền + **[Thu nợ]**. `?ok=1` → khung `.ok` "Đã lưu khách và công nợ cũ.".
- `cai-dat.astro`: giữ chức năng (loại giống, thông tin in phiếu, xuất/nhập Excel), đổi sang nút màu Excel, thêm **[Quay lại]** vàng → `/khac`.

Commit.

## Task 12 — Dọn dẹp, kiểm tra, deploy

1. Xóa file không còn dùng: `web/src/components/Icon.astro` (nếu không còn import), `web/src/components/Money.astro` có thể giữ. `grep -rn "Icon.astro\|desk:pl-56\|collapsed" web/src` phải rỗng.
2. `web/scripts/smoke.sh` — `PAGES=(/ /giao-hang /tim-kiem "/tim-kiem?loai=dat-truoc" /nhan-cong /nhan-cong/cam-vi /nhan-cong/don-vi /khac /bao-cao /vat-tu /ton-kho /khach-hang /khach-hang/1 /cai-dat /hoa-don/1 /hoa-don/1/in /ton-kho.csv)` — tất cả 200. Thêm kiểm tra redirect: `/giao-hang/moi /dat-truoc /dat-truoc/moi /hoa-don /chi-phi` → 302.
3. Dữ liệu local: `npx wrangler d1 migrations apply vuonuom --local`; `python scripts/make_demo.py > scripts/demo.sql && npx wrangler d1 execute vuonuom --local --file=scripts/demo.sql`. Sửa `make_demo.py` để các dòng labor (cắm vỉ) có `qty`=số vỉ (vd 40), `unit='Vỉ'`, `price`=1.500–2.500/vỉ, `item='Công cắm vỉ'`, và mỗi dòng có 1 `stock_moves(kind='propagate', expense_id=(SELECT max(id) FROM expenses), qty=10–30)`; các stock_moves `propagate` hàng tháng hiện có đổi thành `import` (nhập giống).
4. Dev server đang chạy ở `http://localhost:4400` (KHÔNG tự tắt/mở; nếu lỗi `deps_ssr ... does not exist` thì báo lại, đừng xử lý). `BASE=http://localhost:4400 bash scripts/smoke.sh` → đạt.
5. Kiểm tra POST thật (dùng `curl --data-urlencode` để giữ UTF-8):
   - tạo đơn giao ngay khách cũ → 302 tới `/hoa-don/<id>/in`.
   - khách mới "Chú Tám Test" + `opening=2.500.000`, không sản phẩm → 302 tới `/khach-hang/<id>?ok=1`; trang đó hiện Sổ ghi nợ riêng 2.500.000. Sau đó xóa dòng ledger + khách test này (SQL `--local`).
   - thêm 1 dòng cắm vỉ (40 vỉ × 2.000, 20 Thiên, đã thanh toán) → tồn kho tăng 20; toggle → "Chưa thanh toán"; xóa → tồn kho giảm lại 20.
6. `npx vitest run` pass; `npm run build` pass. Commit.
7. **Production** (chỉ 2 lệnh remote này):
```bash
cd web
npx wrangler d1 migrations apply vuonuom --remote
npm run build && npx wrangler deploy
```
   Sau đó `curl -s -o /dev/null -w "%{http_code}" https://vuonuom.lphc664.workers.dev/` = **302**.

## CẤM
- Không sửa `web/src/middleware.ts`, `web/wrangler.jsonc`, `web/src/pages/api/backup.ts`, `web/src/lib/calc.ts` (trừ khi thêm hàm mới — không đổi hàm cũ), `web/src/lib/lunar.ts`.
- Không chạy `demo.sql`/`make_demo.py` với `--remote`. Không lệnh remote nào khác ngoài Task 12.7. Không xóa tài nguyên Cloudflare.
- Không đổi expected của test cũ. Không thêm dependency npm.
- Một lệnh fail 2 lần liên tiếp → dừng, báo nguyên văn lỗi.
- Commit message kết thúc bằng: `Co-Authored-By: DeepSeek V4.1 Flash via opencode <noreply@opencode.ai>`

## Báo cáo cuối
Task nào xong + hash commit; chỗ lệch plan và lý do; output cuối của `npx vitest run` và smoke; kết quả curl production; danh sách việc chưa làm được (nếu có).

---

# Kết quả thực thi (2026-10-16)

Đã thực thi xong **Task 1 → 12** (mỗi task có commit riêng, `e28ad86..6e9a646`), chạy review cuối bằng subagent context mới và sửa 1 Critical + 2 Important ở commit `373d78b`. Vitest 45/45 pass, build pass, smoke exit 0 (17 trang 200 + 5 đường dẫn cũ 302), production đã deploy (GET `/` → 302).

**Báo cáo bàn giao đầy đủ:** [`docs/superpowers/reports/2026-10-17-simplify-like-excel-result.md`](../reports/2026-10-17-simplify-like-excel-result.md) — commit map, bằng chứng kiểm chứng, sai lệch so với plan, chi tiết bản sửa sau review, và 10 việc Minor còn lại.

