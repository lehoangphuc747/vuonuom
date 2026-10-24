// Sửa cả bảng cùng lúc: biến các ô `td[data-f]` thành ô nhập, gửi 1 lần qua form #bulk-form (action "bulk").
// Ô nhập dùng thuộc tính `form="bulk-form"` nên nằm trong bảng có form khác (nút Xóa...) vẫn hợp lệ.
import { fmtQty } from './format';
import { enhanceSelect } from './combobox';
const money = (s: string) => s.replace(/\D/g, '').replace(/\B(?=(\d{3})+(?!\d))/g, '.');

export function initBulkEdit() {
  const form = document.querySelector<HTMLFormElement>('#bulk-form');
  const start = document.querySelector<HTMLElement>('#bulk-start');
  const bar = document.querySelector<HTMLElement>('#bulk-bar');
  const table = document.querySelector<HTMLTableElement>('.tbl');
  if (!form || !start || !bar || !table) return;

  const make = (td: HTMLElement, id: string) => {
    const t = td.dataset.t ?? 'text';
    const v = td.dataset.v ?? '';
    let el: HTMLInputElement | HTMLSelectElement;
    if (t === 'select') {
      const s = document.createElement('select');
      for (const [val, label] of JSON.parse(td.dataset.opts ?? '[]') as [number, string][]) {
        const o = new Option(label, String(val));
        o.selected = String(val) === v;
        s.add(o);
      }
      el = s;
    } else {
      const i = document.createElement('input');
      if (t === 'date') { i.type = 'date'; i.value = v; }
      else if (t === 'toggle') { i.type = 'checkbox'; i.value = '1'; i.checked = v === '1'; }
      else { i.value = t === 'money' ? money(v) : t === 'num' && v ? fmtQty(v) : v; i.inputMode = t === 'text' ? 'text' : t === 'money' ? 'numeric' : 'decimal'; }
      el = i;
    }
    el.name = `${td.dataset.f}_${id}`;
    el.setAttribute('form', 'bulk-form');
    if (t !== 'toggle') el.className = `input !min-h-9 !px-2 !text-sm ${t === 'money' ? 'money text-right' : ''} ${t === 'num' ? 'text-right' : ''} ${t === 'text' || t === 'select' ? 'min-w-32' : ''}`;
    return el;
  };

  start.addEventListener('click', () => {
    table.classList.add('editing');
    table.querySelectorAll<HTMLElement>('tr[data-id]').forEach((tr) => {
      const id = tr.dataset.id!;
      const h = document.createElement('input');
      h.type = 'hidden'; h.name = 'ids'; h.value = id;
      form.append(h);
      tr.querySelectorAll<HTMLElement>('td[data-f]').forEach((td) => {
        const el = make(td, id);
        td.replaceChildren(el);
        if (el instanceof HTMLSelectElement) enhanceSelect(el);
      });
    });
    start.hidden = true;
    bar.hidden = false;
  });
  // Hủy = nạp lại trang, bỏ mọi thay đổi chưa lưu.
  document.querySelector('#bulk-cancel')?.addEventListener('click', () => location.reload());
}
