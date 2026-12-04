/**
 * 주의 고객 (2026-12-04 사장님 승인) — 상담·거래 중 주의가 필요했던 고객을 내부에서만 구분
 *
 * 「숨김」과 같은 방식: 표에 칸을 새로 만들지 않고 고객 꼬리표(tags)에 「주의」를 붙인다.
 * 사유는 고객 메모에 `[주의 YYYY-MM-DD] 사유` 한 줄로 남긴다(해제해도 지우지 않음 — 이력).
 * 고객 쪽(알림톡 · 고객 페이지 · 후기 · 정품확인)으로는 꼬리표를 꺼내지 않는다 — 내부 화면 전용.
 * 화면엔 「블랙리스트」 같은 글자 대신 작은 점만(매장에서 손님이 화면을 볼 수 있음). 사유는 마우스를 올려야 보인다.
 * 메모엔 사실만 적는다(개인정보 열람 요청 때 보여줘야 할 수 있음).
 */
export const CAUTION_TAG = '주의';

export function isCautionCustomer(tags: string[] | null | undefined): boolean {
  return Array.isArray(tags) && tags.includes(CAUTION_TAG);
}

/** 화면 꼬리표 칩에 글자로 보이지 않게 뺄 예약 꼬리표 (데이터에서는 지우지 않는다) */
export function visibleTags(tags: string[] | null | undefined): string[] {
  return (tags || []).filter((t) => t !== CAUTION_TAG);
}

const LINE_RE = /^\[주의 (\d{4}-\d{2}-\d{2})\]\s*(.*)$/;

/** 메모에서 가장 최근 주의 사유 — 없으면 null */
export function cautionReason(memo: string | null | undefined): { date: string; reason: string } | null {
  const lines = String(memo || '').split('\n');
  for (let i = lines.length - 1; i >= 0; i--) {
    const m = lines[i].trim().match(LINE_RE);
    if (m) return { date: m[1], reason: m[2].trim() };
  }
  return null;
}

/** 메모 끝에 한 줄 덧붙이기 (앞 내용은 그대로) */
export function appendMemoLine(memo: string | null | undefined, line: string): string {
  const base = String(memo || '').replace(/\s+$/, '');
  return base ? `${base}\n${line}` : line;
}

export const cautionLine = (dateKST: string, reason: string) => `[주의 ${dateKST}] ${reason.trim()}`;
export const cautionReleaseLine = (dateKST: string) => `[주의 해제 ${dateKST}]`;

/** 마우스를 올렸을 때 보일 글 */
export function cautionTitle(c: { date: string; reason: string } | null | undefined): string {
  if (!c) return '주의 고객';
  return `주의 고객 · ${c.reason || '사유 없음'} (${c.date})`;
}
