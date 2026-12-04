/**
 * 화면 안 알림 카드 (2026-12-04 사장님 승인 · B안 검은 카드) — 규칙만 모아 둔 곳(화면 없음, 시험 가능)
 *
 * TMS 를 보고 있을 때는 화면 오른쪽 아래 카드만, 안 보고 있을 때만 윈도우 알림 1개.
 * 카드는 누르지 않으면 계속 떠 있다(놓치지 않게). [나중에] = 접어 두기, ✕ = 닫기.
 */
export interface Notice {
  tag: string;
  title: string;
  body: string;
  url: string;
  at: number;        // 받은 시각(ms)
  snoozed?: boolean; // [나중에] 로 접어 둠
}

export interface NoticeInput { tag?: string | null; title?: string | null; body?: string | null; url?: string | null }

/** 카드 머리의 종류 글 — 알림이 여는 화면으로 정한다 */
export function noticeKind(url: string | null | undefined): string {
  const p = String(url || '');
  if (p.startsWith('/repairs')) return '복원수리';
  if (p.startsWith('/consultations')) return '상담';
  if (p.startsWith('/reviews')) return '후기';
  if (p.startsWith('/orders')) return '주문';
  if (p.startsWith('/contracts')) return '계약';
  if (p.startsWith('/sales')) return '판매';
  if (p.startsWith('/returns')) return '반품 · 교환';
  if (p.startsWith('/purchasing') || p.startsWith('/inventory')) return '재고 · 발주';
  return '알림';
}

/**
 * 새 알림을 목록에 넣는다(최신이 맨 앞).
 * - 같은 꼬리표(tag) + 같은 글 → 같은 알림이 두 길(푸시 · 실시간)로 온 것 → 그대로(두 번 안 뜸)
 * - 같은 꼬리표 + 다른 글 → 먼저 것을 바꿔치기(윈도우 알림과 같은 규칙)
 * - 30건 넘으면 오래된 것부터 뺀다
 */
export function addNotice(list: Notice[], input: NoticeInput, now: number): Notice[] {
  const title = String(input.title || '').trim();
  if (!title) return list;
  const n: Notice = { tag: input.tag || 'mamoru-push', title, body: String(input.body || ''), url: input.url || '/dashboard', at: now };
  const same = list.find((x) => x.tag === n.tag);
  if (same && same.title === n.title && same.body === n.body) return list;
  return [n, ...list.filter((x) => x.tag !== n.tag)].slice(0, 30);
}

export const removeNotice = (list: Notice[], tag: string) => list.filter((x) => x.tag !== tag);
export const removeByUrl = (list: Notice[], url: string) => list.filter((x) => x.url !== url);
export const snoozeNotice = (list: Notice[], tag: string) => list.map((x) => (x.tag === tag ? { ...x, snoozed: true } : x));
export const wakeAll = (list: Notice[]) => list.map((x) => (x.snoozed ? { ...x, snoozed: false } : x));

/** 「방금 / 3분 전 / 2시간 전」 */
export function noticeAgo(at: number, now: number): string {
  const m = Math.floor((now - at) / 60000);
  if (m < 1) return '방금';
  if (m < 60) return `${m}분 전`;
  const h = Math.floor(m / 60);
  return h < 24 ? `${h}시간 전` : `${Math.floor(h / 24)}일 전`;
}
