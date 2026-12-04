import { describe, it, expect } from 'vitest';
import { cautionReason, appendMemoLine, cautionLine, cautionReleaseLine, visibleTags, isCautionCustomer, cautionTitle } from '@/lib/customer/caution';

/** 2026-12-04 주의 고객 — 꼬리표 「주의」 + 메모 사유 한 줄. 화면엔 글자 없이 점만 */
describe('주의 고객 표시', () => {
  it('표시 → 메모 끝에 사유 한 줄, 앞 메모는 그대로', () => {
    const m = appendMemoLine('기존 메모\n둘째 줄  \n', cautionLine('2026-12-04', ' 상담 후 무리한 환불 요구 '));
    expect(m).toBe('기존 메모\n둘째 줄\n[주의 2026-12-04] 상담 후 무리한 환불 요구');
    expect(cautionReason(m)).toEqual({ date: '2026-12-04', reason: '상담 후 무리한 환불 요구' });
    expect(appendMemoLine(null, 'x')).toBe('x');
  });

  it('여러 번 표시하면 가장 최근 사유 · 해제 줄은 사유로 안 읽음', () => {
    const m = ['[주의 2026-10-01] 첫 사유', cautionReleaseLine('2026-11-01'), '[주의 2026-12-04] 둘째 사유'].join('\n');
    expect(cautionReason(m)?.reason).toBe('둘째 사유');
    expect(cautionReason(cautionReleaseLine('2026-11-01'))).toBeNull();
    expect(cautionReason(null)).toBeNull();
  });

  it('꼬리표 칩에서는 「주의」만 빠지고 데이터는 그대로', () => {
    const tags = ['VIP', '주의', '숨김'];
    expect(visibleTags(tags)).toEqual(['VIP', '숨김']);
    expect(tags).toEqual(['VIP', '주의', '숨김']);
    expect(isCautionCustomer(tags)).toBe(true);
    expect(isCautionCustomer(null)).toBe(false);
  });

  it('마우스 올림 글 — 사유 없으면 「주의 고객」만', () => {
    expect(cautionTitle({ date: '2026-12-04', reason: '약속 3회 불참' })).toBe('주의 고객 · 약속 3회 불참 (2026-12-04)');
    expect(cautionTitle(null)).toBe('주의 고객');
  });
});
