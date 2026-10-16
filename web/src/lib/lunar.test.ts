import { describe, it, expect } from 'vitest';
import { solarToLunar, lunarLabel } from './lunar';

describe('solarToLunar', () => {
  it('Tết Bính Ngọ 17/02/2026', () => expect(solarToLunar(17, 2, 2026)).toEqual({ day: 1, month: 1, year: 2026, leap: false }));
  it('Tết Ất Tỵ 29/01/2025', () => expect(solarToLunar(29, 1, 2025)).toEqual({ day: 1, month: 1, year: 2025, leap: false }));
  it('tháng 2 nhuận 2023: 22/03/2023', () => expect(solarToLunar(22, 3, 2023)).toEqual({ day: 1, month: 2, year: 2023, leap: true }));
  it('cuối năm âm: 16/02/2026 là 29/12/2025', () => expect(solarToLunar(16, 2, 2026)).toEqual({ day: 29, month: 12, year: 2025, leap: false }));
  it('lunarLabel', () => expect(lunarLabel('2026-02-17')).toBe('1/1 Âm lịch'));
});
