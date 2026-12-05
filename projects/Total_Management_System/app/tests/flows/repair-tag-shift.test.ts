import { describe, it, expect } from 'vitest';
import { clampTagShift, tagShiftDots, tagShiftLabel, TAG_SHIFT_DEFAULT } from '@/lib/label/repair-tag-shift';

/** 2026-12-05 꼬리표 좌우 맞춤 — 실물이 오른쪽으로 2.5mm 쏠려 왼쪽으로 2.5mm(20칸) */
describe('복원수리 꼬리표 좌우 맞춤', () => {
  it('처음 값은 왼쪽 2.5mm = 20칸', () => {
    expect(TAG_SHIFT_DEFAULT).toBe(-2.5);
    expect(tagShiftDots(TAG_SHIFT_DEFAULT)).toBe(-20);
    expect(tagShiftLabel(TAG_SHIFT_DEFAULT)).toBe('왼쪽 2.5mm');
  });

  it('0.5mm 단위 · ±5mm 안 · 숫자가 아니면 처음 값', () => {
    expect(clampTagShift(0.3)).toBe(0.5);
    expect(clampTagShift(-0.2)).toBe(0);
    expect(Object.is(clampTagShift(-0.2), -0)).toBe(false);
    expect(clampTagShift(99)).toBe(5);
    expect(clampTagShift(-99)).toBe(-5);
    expect(clampTagShift('-1.5')).toBe(-1.5);
    expect([clampTagShift(null), clampTagShift(''), clampTagShift('abc'), clampTagShift(undefined)]).toEqual([-2.5, -2.5, -2.5, -2.5]);
  });

  it('0이면 기존과 똑같이(0칸) · 글', () => {
    expect(tagShiftDots(0)).toBe(0);
    expect(tagShiftDots(1)).toBe(8);
    expect([tagShiftLabel(0), tagShiftLabel(1), tagShiftLabel(-0.5)]).toEqual(['보정 없음', '오른쪽 1mm', '왼쪽 0.5mm']);
  });
});
