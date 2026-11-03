// Định dạng số khi gõ — MỘT bộ xử lý dùng chung cho cả app (không để mỗi trang tự làm, tránh chồng chéo).
// - input.money: tiền, chấm hàng nghìn (1.000.000).
// - input[inputmode=decimal]: số lượng, chấm hàng nghìn + phẩy thập phân, tối đa 2 số lẻ; "." hoặc "," gõ vào đều là dấu thập phân; giữ "-" đứng đầu.
// Đang gõ bằng bộ gõ (Unikey/OpenKey/IME) thì KHÔNG sửa giá trị giữa chừng, chỉ định dạng khi gõ xong, nếu không ký tự bị chèn lặp.
const thousands = (s: string) => s.replace(/\B(?=(\d{3})+(?!\d))/g, '.');

function formatMoney(t: HTMLInputElement) {
  const fromEnd = t.value.length - (t.selectionStart ?? t.value.length);
  t.value = thousands(t.value.replace(/\D/g, ''));
  const p = Math.max(0, t.value.length - fromEnd);
  t.setSelectionRange(p, p);
}

function formatDecimal(t: HTMLInputElement, data: string) {
  const fromEnd = t.value.length - (t.selectionStart ?? t.value.length);
  let v = t.value;
  if (data === '.') { const p = (t.selectionStart ?? v.length) - 1; v = v.slice(0, p) + ',' + v.slice(p + 1); }
  // Dán / gõ nguyên chuỗi: "0.5" là thập phân, "1.500" là hàng nghìn.
  else if (data.length > 1 && data.includes('.') && !/^-?\d{1,3}(\.\d{3})+$/.test(v)) v = v.replace(/\./g, ',');
  const neg = /^\s*-/.test(v) ? '-' : '';
  const [ip, ...rest] = v.replace(/\./g, '').replace(/[^\d,]/g, '').split(',');
  t.value = neg + thousands(ip.replace(/^0+(?=\d)/, '')) + (rest.length ? ',' + rest.join('').slice(0, 2) : '');
  const p = Math.max(0, t.value.length - fromEnd);
  t.setSelectionRange(p, p);
}

function apply(t: HTMLInputElement, data: string) {
  if (t.readOnly) return;
  if (t.classList.contains('money')) formatMoney(t);
  else if (t.matches('input[inputmode=decimal]')) formatDecimal(t, data);
}

export function initNumberInputs() {
  if ((window as any).__numInputs) return; // tránh đăng ký lặp
  (window as any).__numInputs = true;
  document.addEventListener('input', (e) => {
    const ev = e as InputEvent;
    if (ev.isComposing || ev.inputType === 'insertCompositionText') return;
    apply(e.target as HTMLInputElement, ev.data ?? '');
  });
  document.addEventListener('compositionend', (e) => apply(e.target as HTMLInputElement, ''));
}
