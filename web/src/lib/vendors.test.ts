import { describe, expect, it } from 'vitest';
import { findVendor, vendorKey } from './vendors';

describe('vendorKey', () => {
  it('coi chữ hoa/thường và khoảng trắng thừa là cùng một vườn', () => {
    expect(vendorKey('  Vườn   Ba ')).toBe(vendorKey('vườn ba'));
    expect(findVendor([{ name: 'Vườn Ba' }], 'VƯỜN BA')?.name).toBe('Vườn Ba');
    expect(findVendor([{ name: 'Vườn Ba' }], 'Vườn Bảy')).toBeUndefined();
  });
});
