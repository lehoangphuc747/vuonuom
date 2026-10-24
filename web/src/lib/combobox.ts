// Ô chọn (<select>) thành hộp thoại chọn: bấm/Enter/↓ để mở, gõ để tìm (bỏ dấu tiếng Việt), ↑↓ chọn, Enter xác nhận, Esc đóng.
// <select> gốc vẫn nằm trong form (ẩn) nên dữ liệu gửi đi và mã cũ đọc/gán `.value` không đổi.
const norm = (s: string) => s.normalize('NFD').replace(/\p{M}/gu, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase();
const CHEVRON = '<svg viewBox="0 0 20 20" class="size-4 shrink-0 text-brand-brown" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m5 7.5 5 5 5-5"/></svg>';
const CHECK = '<svg viewBox="0 0 20 20" class="size-4 shrink-0 text-brand-olive" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="m4.5 10.5 3.5 3.5 7.5-8"/></svg>';
const SEARCH_FROM = 7; // chỉ hiện ô tìm khi có nhiều hơn số lựa chọn này
let openCloser: (() => void) | null = null;

export function enhanceSelect(select: HTMLSelectElement) {
  if (select.dataset.cb || select.multiple) return;
  select.dataset.cb = '1';

  const wrap = document.createElement('div');
  wrap.className = `cb relative ${/\bcol-span-\S+|\bflex-1\b|\bw-\S+/.test(select.className) ? select.className.split(/\s+/).filter((c) => /col-span|flex-1|^w-|sm:col/.test(c)).join(' ') : ''}`;
  const trigger = document.createElement('button');
  trigger.type = 'button';
  trigger.className = `${select.className.split(/\s+/).filter((c) => !/col-span|flex-1|^w-|sm:col/.test(c)).join(' ')} flex cursor-pointer items-center justify-between gap-2 text-left`;
  trigger.setAttribute('aria-haspopup', 'listbox');
  const label = document.createElement('span');
  label.className = 'truncate';
  trigger.append(label);
  trigger.insertAdjacentHTML('beforeend', CHEVRON);
  const pop = document.createElement('div');
  pop.hidden = true;
  pop.className = 'fixed z-[70] flex max-h-72 flex-col overflow-hidden rounded-xl border border-xl-line bg-white shadow-2xl';
  wrap.append(trigger, pop);
  select.before(wrap);
  select.classList.add('sr-only');
  select.tabIndex = -1;
  select.setAttribute('aria-hidden', 'true');
  wrap.append(select);

  const refresh = () => {
    const o = select.selectedOptions[0];
    label.textContent = o?.text.trim() || '';
    trigger.disabled = select.disabled;
    trigger.classList.toggle('text-label2', !o || o.value === '');
  };
  refresh();

  // Mã cũ gán select.value = ... / focus() trực tiếp: giữ nhãn đồng bộ.
  const proto = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!;
  Object.defineProperty(select, 'value', { get() { return proto.get!.call(this); }, set(v) { proto.set!.call(this, v); refresh(); }, configurable: true });
  select.focus = () => trigger.focus();
  select.addEventListener('change', refresh);
  select.form?.addEventListener('reset', () => setTimeout(refresh));

  let items: HTMLLIElement[] = [];
  let active = -1;
  let search: HTMLInputElement | null = null;
  let list: HTMLUListElement;

  const setActive = (i: number) => {
    if (!items.length) return;
    active = (i + items.length) % items.length;
    items.forEach((li, k) => { li.classList.toggle('bg-brand-peach/60', k === active); li.setAttribute('aria-selected', String(k === active)); });
    items[active].scrollIntoView({ block: 'nearest' });
  };
  const choose = (i: number) => {
    const opt = [...select.options].find((o) => o === (items[i] as any)?._opt);
    if (!opt) return;
    select.value = opt.value;
    select.dispatchEvent(new Event('input', { bubbles: true }));
    select.dispatchEvent(new Event('change', { bubbles: true }));
    close();
    trigger.focus();
  };
  const build = (q: string) => {
    const nq = norm(q.trim());
    list.replaceChildren();
    items = [];
    for (const o of select.options) {
      if (nq && !norm(o.text).includes(nq)) continue;
      const li = document.createElement('li');
      li.setAttribute('role', 'option');
      li.className = 'flex cursor-pointer items-center justify-between gap-2 rounded-lg px-3 py-2 text-base font-semibold hover:bg-brand-peach/60';
      li.innerHTML = '<span class="truncate"></span>' + (o.selected ? CHECK : '');
      li.firstElementChild!.textContent = o.text.trim() || '—';
      if (o.selected) li.classList.add('font-bold');
      (li as any)._opt = o;
      li.addEventListener('mousedown', (e) => { e.preventDefault(); choose(items.indexOf(li)); });
      list.append(li);
      items.push(li);
    }
    if (!items.length) list.innerHTML = '<li class="px-3 py-2 text-sm text-label2">Không có kết quả</li>';
    setActive(Math.max(0, items.findIndex((li) => (li as any)._opt.selected)));
    if (nq) setActive(0);
  };
  const place = () => {
    const r = trigger.getBoundingClientRect();
    const w = Math.min(Math.max(r.width, 224), innerWidth - 16);
    pop.style.width = `${w}px`;
    const h = pop.offsetHeight;
    let top = r.bottom + 4;
    if (top + h > innerHeight - 8) top = Math.max(8, r.top - h - 4);
    pop.style.left = `${Math.min(Math.max(8, r.left), innerWidth - w - 8)}px`;
    pop.style.top = `${top}px`;
  };
  function close() {
    if (pop.hidden) return;
    pop.hidden = true;
    trigger.setAttribute('aria-expanded', 'false');
    document.removeEventListener('mousedown', outside, true);
    removeEventListener('scroll', onScroll, true);
    removeEventListener('resize', close);
    if (openCloser === close) openCloser = null;
  }
  const outside = (e: Event) => { if (!wrap.contains(e.target as Node)) close(); };
  const onScroll = (e: Event) => { if (!pop.contains(e.target as Node)) close(); };
  const open = (prefill = '') => {
    if (trigger.disabled) return;
    openCloser?.();
    pop.replaceChildren();
    search = null;
    if (select.options.length > SEARCH_FROM) {
      search = document.createElement('input');
      search.className = 'input m-2 !min-h-9 !text-sm';
      search.placeholder = 'Gõ để tìm…';
      search.autocomplete = 'off';
      search.value = prefill;
      search.addEventListener('input', () => { build(search!.value); place(); });
      pop.append(search);
    }
    list = document.createElement('ul');
    list.setAttribute('role', 'listbox');
    list.className = 'overflow-auto p-1.5';
    pop.append(list);
    build(prefill);
    pop.hidden = false;
    trigger.setAttribute('aria-expanded', 'true');
    place();
    openCloser = close;
    document.addEventListener('mousedown', outside, true);
    addEventListener('scroll', onScroll, true);
    addEventListener('resize', close);
    (search ?? trigger).focus();
    if (search) search.setSelectionRange(prefill.length, prefill.length);
  };
  const keys = (e: KeyboardEvent) => {
    if (e.key === 'ArrowDown') { e.preventDefault(); setActive(active + 1); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); setActive(active - 1); }
    else if (e.key === 'Home') { e.preventDefault(); setActive(0); }
    else if (e.key === 'End') { e.preventDefault(); setActive(items.length - 1); }
    else if (e.key === 'Enter') { e.preventDefault(); if (items.length) choose(active); }
    else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); trigger.focus(); }
    else if (e.key === 'Tab') close();
  };
  trigger.addEventListener('click', () => (pop.hidden ? open() : close()));
  trigger.addEventListener('keydown', (e) => {
    if (pop.hidden) {
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'Enter' || e.key === ' ') { e.preventDefault(); open(); }
      else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); open(e.key); }
    } else keys(e);
  });
  pop.addEventListener('keydown', keys);
}

export function enhanceSelects(root: ParentNode = document) {
  root.querySelectorAll<HTMLSelectElement>('select').forEach(enhanceSelect);
}
