const nf = new Intl.NumberFormat('vi-VN');
export const vnd = (n: number) => nf.format(Math.round(n));
export const dmy = (iso: string) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : '');
export const today = () => new Date(Date.now() + 7 * 3600_000).toISOString().slice(0, 10);
export const toInt = (s: unknown) => Number(String(s ?? '').replace(/[^\d-]/g, '')) || 0;
// Số lượng nhập kiểu Việt: "1.500" = 1500, "0,5" = 0.5; "0.5" (kiểu máy) vẫn hiểu là 0.5.
export const toQty = (s: unknown) => {
  const t = String(s ?? '').trim();
  if (t.includes(',')) return Number(t.replace(/\./g, '').replace(',', '.')) || 0;
  if (/^-?\d{1,3}(\.\d{3})+$/.test(t)) return Number(t.replace(/\./g, '')) || 0;
  return Number(t) || 0;
};
/** Hiển thị số lượng có chấm hàng nghìn, phẩy thập phân: 1500.5 → "1.500,5". */
export const fmtQty = (n: number | string) => {
  const [i, d] = String(n).split('.');
  return i.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (d ? `,${d}` : '');
};
