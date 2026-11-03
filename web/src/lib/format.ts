const nf = new Intl.NumberFormat('vi-VN');
export const vnd = (n: number) => nf.format(Math.round(n));
export const dmy = (iso: string) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : '');
export const today = () => new Date(Date.now() + 7 * 3600_000).toISOString().slice(0, 10);
export const toInt = (s: unknown) => Number(String(s ?? '').replace(/[^\d-]/g, '')) || 0;
export const round2 = (n: number) => Math.round(n * 100) / 100;
// Số lượng kiểu Việt, tối đa 2 số lẻ: "1.500" = 1500, "1,25" = 1.25; "0.5" (kiểu máy) vẫn hiểu là 0.5.
export const toQty = (s: unknown) => {
  const t = String(s ?? '').trim();
  if (t.includes(',')) return round2(Number(t.replace(/\./g, '').replace(',', '.')) || 0);
  if (/^-?\d{1,3}(\.\d{3})+$/.test(t)) return Number(t.replace(/\./g, '')) || 0;
  return round2(Number(t) || 0);
};
/** Hiển thị số lượng có chấm hàng nghìn, phẩy thập phân: 1500.5 → "1.500,5"; làm tròn 2 số lẻ vì cộng trừ số thực sinh đuôi kiểu 343.20000000000005. */
export const fmtQty = (n: number | string) => {
  const [i, d] = String(round2(Number(n) || 0)).split('.');
  return i.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (d ? `,${d}` : '');
};

// Số tiền bằng chữ cho phiếu in, vd 8550246 → "Tám triệu năm trăm năm mươi nghìn hai trăm bốn mươi sáu đồng".
// shortcut: chỉ đến hàng nghìn tỷ, đủ cho tiền đơn hàng.
const DIGITS = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
function triple(n: number, full: boolean) {
  const a = Math.floor(n / 100), b = Math.floor(n / 10) % 10, c = n % 10, w: string[] = [];
  if (full || a) w.push(DIGITS[a], 'trăm');
  if (b === 0 && c && (full || a)) w.push('linh');
  else if (b === 1) w.push('mười');
  else if (b > 1) w.push(DIGITS[b], 'mươi');
  if (c) w.push(c === 1 && b > 1 ? 'mốt' : c === 5 && b ? 'lăm' : DIGITS[c]);
  return w;
}
export function vndWords(n: number) {
  let v = Math.round(Math.abs(n));
  if (!v) return 'Không đồng';
  const units = ['', 'nghìn', 'triệu', 'tỷ', 'nghìn tỷ'], groups: number[] = [];
  while (v) { groups.push(v % 1000); v = Math.floor(v / 1000); }
  const w: string[] = [];
  for (let i = groups.length - 1; i >= 0; i--) {
    if (!groups[i]) continue;
    w.push(...triple(groups[i], i < groups.length - 1), units[i]);
  }
  const s = (n < 0 ? 'âm ' : '') + w.filter(Boolean).join(' ') + ' đồng';
  return s[0].toUpperCase() + s.slice(1);
}
