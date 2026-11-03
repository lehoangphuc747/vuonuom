import { describe, it, expect } from 'vitest';
import { vnd, dmy, toInt, toQty, fmtQty, vndWords } from './format';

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
    expect(toQty('1.25')).toBe(1.25);
    expect(toQty('3,159')).toBe(3.16);
    expect(fmtQty(1500.5)).toBe('1.500,5');
    expect(fmtQty('3.15')).toBe('3,15');
    expect(fmtQty(800)).toBe('800');
    expect(fmtQty(343.20000000000005)).toBe('343,2');
    expect(toQty('-1.500')).toBe(-1500);
    expect(toQty('-0,5')).toBe(-0.5);
    expect(fmtQty(-1500.5)).toBe('-1.500,5');
  });
});

describe('vndWords', () => {
  it.each([
    [0, 'Không đồng'],
    [950000, 'Chín trăm năm mươi nghìn đồng'],
    [8550246, 'Tám triệu năm trăm năm mươi nghìn hai trăm bốn mươi sáu đồng'],
    [1005000, 'Một triệu không trăm linh năm nghìn đồng'],
    [21015, 'Hai mươi mốt nghìn không trăm mười lăm đồng'],
    [2000000000, 'Hai tỷ đồng'],
  ])('%i', (n, s) => expect(vndWords(n)).toBe(s));
});
