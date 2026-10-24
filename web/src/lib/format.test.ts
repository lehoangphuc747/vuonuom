import { describe, it, expect } from 'vitest';
import { vnd, dmy, toInt, toQty, fmtQty } from './format';

describe('format', () => {
  it('vnd', () => expect(vnd(1200000)).toBe('1.200.000'));
  it('vnd số âm', () => expect(vnd(-5000)).toBe('-5.000'));
  it('dmy', () => expect(dmy('2026-07-23')).toBe('23/07/2026'));
  it('dmy rỗng', () => expect(dmy('')).toBe(''));
  it('toInt', () => {
    expect(toInt('1.200.000')).toBe(1200000);
    expect(toInt('1,200,000 đ')).toBe(1200000);
    expect(toInt('')).toBe(0);
    expect(toInt(null)).toBe(0);
  });
  it('toQty', () => {
    expect(toQty('0,5')).toBe(0.5);
    expect(toQty('12')).toBe(12);
    expect(toQty('abc')).toBe(0);
    expect(toQty('1.500')).toBe(1500);
    expect(toQty('1.500,5')).toBe(1500.5);
    expect(toQty('0.5')).toBe(0.5);
    expect(fmtQty(1500.5)).toBe('1.500,5');
    expect(fmtQty(800)).toBe('800');
    expect(toQty('-1.500')).toBe(-1500);
    expect(toQty('-0,5')).toBe(-0.5);
    expect(fmtQty(-1500.5)).toBe('-1.500,5');
  });
});
