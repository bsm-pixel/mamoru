import { describe, it, expect } from 'vitest';
import { addNotice, removeNotice, removeByUrl, snoozeNotice, wakeAll, noticeKind, noticeAgo, type Notice } from '@/lib/notification/notice-cards';

/** 2026-12-04 화면 안 알림 카드(B안) — 같은 알림이 두 길(푸시 · 실시간)로 와도 한 번만 */
describe('화면 안 알림 카드 규칙', () => {
  const a = { tag: 'mamoru-as_visit_booked-AS-1', title: '새 매장방문 수리 접수', body: '점검손님 매장방문 수리 접수', url: '/repairs' };

  it('같은 꼬리표 · 같은 글은 한 번만, 최신이 맨 앞', () => {
    let l: Notice[] = [];
    l = addNotice(l, a, 1000);
    l = addNotice(l, a, 2000); // 다른 길로 한 번 더
    expect(l).toHaveLength(1);
    expect(l[0].at).toBe(1000);
    l = addNotice(l, { tag: 'mamoru-order-1', title: '새 아임웹 주문', body: '', url: '/orders' }, 3000);
    expect(l.map((x) => x.tag)).toEqual(['mamoru-order-1', a.tag]);
  });

  it('같은 꼬리표인데 글이 다르면 바꿔치기(후기처럼 꼬리표가 고정인 알림)', () => {
    let l = addNotice([], { tag: 'mamoru-review', title: '새 리뷰 ★5', body: '가', url: '/reviews' }, 1);
    l = addNotice(l, { tag: 'mamoru-review', title: '새 리뷰 ★4', body: '나', url: '/reviews' }, 2);
    expect(l).toHaveLength(1);
    expect(l[0].title).toBe('새 리뷰 ★4');
  });

  it('제목이 없으면 안 넣음 · 꼬리표 · 주소 기본값 · 30건까지만', () => {
    expect(addNotice([], { title: '  ' }, 1)).toEqual([]);
    expect(addNotice([], { title: '알림' }, 1)[0]).toMatchObject({ tag: 'mamoru-push', url: '/dashboard', body: '' });
    let l: Notice[] = [];
    for (let i = 0; i < 35; i++) l = addNotice(l, { tag: `t${i}`, title: `알림 ${i}` }, i);
    expect(l).toHaveLength(30);
    expect(l[0].tag).toBe('t34');
  });

  it('[나중에] 는 접어 두기, 다시 보기는 전부 펴기, 닫기 · 윈도우 알림으로 들어오면 그 건만 치움', () => {
    let l = addNotice(addNotice([], a, 1), { tag: 'b', title: '상담', url: '/consultations' }, 2);
    l = snoozeNotice(l, a.tag);
    expect(l.filter((x) => !x.snoozed).map((x) => x.tag)).toEqual(['b']);
    expect(wakeAll(l).every((x) => !x.snoozed)).toBe(true);
    expect(removeNotice(l, 'b').map((x) => x.tag)).toEqual([a.tag]);
    expect(removeByUrl(l, '/repairs').map((x) => x.tag)).toEqual(['b']);
  });

  it('종류 글 · 지난 시간', () => {
    expect([noticeKind('/repairs/abc'), noticeKind('/consultations'), noticeKind('/reviews'), noticeKind('/orders'), noticeKind('/contracts/1'), noticeKind('/dashboard'), noticeKind(null)])
      .toEqual(['복원수리', '상담', '후기', '주문', '계약', '알림', '알림']);
    expect([noticeAgo(0, 30_000), noticeAgo(0, 3 * 60_000), noticeAgo(0, 2 * 3600_000), noticeAgo(0, 50 * 3600_000)]).toEqual(['방금', '3분 전', '2시간 전', '2일 전']);
  });
});
