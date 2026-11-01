// Kéo mép phải tiêu đề cột để đổi độ rộng; nhấp đúp để về mặc định. Độ rộng nhớ theo trang + bảng (localStorage).
const MIN = 48;

const store = {
  get(k: string): number[] | null { try { return JSON.parse(localStorage.getItem(k) ?? 'null'); } catch { return null; } },
  set(k: string, v: number[] | null) { try { v ? localStorage.setItem(k, JSON.stringify(v)) : localStorage.removeItem(k); } catch { /* chế độ riêng tư: bỏ qua */ } },
};

function setup(table: HTMLTableElement, key: string) {
  const ths = [...table.querySelectorAll<HTMLTableCellElement>('thead th')];
  // Điện thoại: không kéo cột và không áp độ rộng đã lưu từ máy tính, để bảng co theo màn hình.
  if (ths.length < 2 || table.dataset.resizable || matchMedia('(max-width: 767px)').matches) return;
  table.dataset.resizable = '1';

  const apply = (w: number[]) => {
    table.style.tableLayout = 'fixed';
    ths.forEach((th, i) => (th.style.width = `${w[i]}px`));
    table.style.width = `${w.reduce((a, b) => a + b, 0)}px`;
    table.style.minWidth = '100%'; // luôn lấp đầy khung, không để hở bên phải
    table.style.maxWidth = 'none';
  };
  const reset = () => {
    table.style.tableLayout = table.style.width = table.style.maxWidth = table.style.minWidth = '';
    ths.forEach((th) => (th.style.width = ''));
    store.set(key, null);
  };
  const widths = () => ths.map((th) => th.getBoundingClientRect().width);

  const saved = store.get(key);
  if (saved && saved.length === ths.length) apply(saved);

  ths.slice(0, -1).forEach((th, i) => {
    const h = document.createElement('span');
    h.className = 'col-resizer';
    h.title = 'Kéo để đổi độ rộng cột · nhấp đúp để đặt lại';
    th.append(h);
    h.addEventListener('dblclick', reset);
    h.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      const w = widths();
      apply(w);
      const x0 = e.clientX, w0 = w[i];
      h.setPointerCapture(e.pointerId);
      h.classList.add('active');
      const move = (ev: PointerEvent) => { w[i] = Math.max(MIN, w0 + ev.clientX - x0); apply(w); };
      const up = () => {
        h.classList.remove('active');
        h.removeEventListener('pointermove', move);
        h.removeEventListener('pointerup', up);
        store.set(key, w);
      };
      h.addEventListener('pointermove', move);
      h.addEventListener('pointerup', up);
    });
  });
}

export function initResizableTables() {
  document.querySelectorAll<HTMLTableElement>('table.tbl').forEach((t, i) => setup(t, `cols:${location.pathname}:${i}`));
}
