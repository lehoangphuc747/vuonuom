const nf = new Intl.NumberFormat('vi-VN');
export const vnd = (n: number) => nf.format(Math.round(n));
export const dmy = (iso: string) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : '');
export const today = () => new Date(Date.now() + 7 * 3600_000).toISOString().slice(0, 10);
export const toInt = (s: unknown) => Number(String(s ?? '').replace(/[^\d-]/g, '')) || 0;
export const toQty = (s: unknown) => Number(String(s ?? '').replace(',', '.')) || 0;
