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
  it('nợ cũ ghi thêm được cho cả khách đã có (không phải khi sửa đơn)', () => {
    expect(parseOrderForm(fd({ ...base, opening: '999' }), 'delivered', false).input.opening).toBe(999);
    expect(parseOrderForm(fd({ ...base, opening: '999' }), 'delivered', true).input.opening).toBe(0);
  });
  it('khách lẻ không ghi nợ cũ được', () => {
    const { errors } = parseOrderForm(fd({ ...base, customer_id: '', ship_name: '', opening: '999', discount_value: '0', deposit: '1.900.000' }), 'delivered', false);
    expect(errors).toContain('Chọn hoặc nhập tên khách để ghi nợ cũ (khách lẻ không có công nợ).');
  });
});
