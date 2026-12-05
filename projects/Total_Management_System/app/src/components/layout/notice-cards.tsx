'use client';

import { useEffect, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import { X } from 'lucide-react';
import { addNotice, removeNotice, removeByUrl, snoozeNotice, wakeAll, noticeKind, noticeAgo, type Notice, type NoticeInput } from '@/lib/notification/notice-cards';

/** 같은 꼬리표의 윈도우(크롬) 알림이 떠 있으면 거둔다 — 서비스 워커를 거치지 않고 등록에서 바로 닫는다 */
function closeOsNotice(tag: string) {
  try {
    navigator.serviceWorker?.getRegistration()
      .then((reg) => reg?.getNotifications({ tag }))
      .then((ns) => ns?.forEach((n) => n.close()))
      .catch(() => { /* 없어도 됨 */ });
  } catch { /* 없어도 됨 */ }
}

const stamp = () => Date.now(); // 누른 시각(그릴 때가 아니라 눌렀을 때만 부른다)

/**
 * 화면 안 알림 카드 (2026-12-04 · B안 검은 카드)
 *
 * TMS 를 보고 있으면 윈도우 알림 대신 이 카드가 오른쪽 아래에 뜬다(휴대폰은 아래 메뉴 위).
 * 알림은 두 길로 들어온다 — 둘 다 받아 같은 꼬리표면 한 번만 보인다:
 *   ① 실시간(use-push-notifications 가 window 'mamoru:notice' 로 알림)
 *   ② 푸시(서비스 워커가 PUSH_IN_APP 로 물어봄 → 보이는 창이면 「띄웠다」고 답해 윈도우 알림을 막는다)
 * 대시보드 화면 묶음에만 둔다 — 고객이 보는 /contract(서명) · /diagnosis 에는 뜨지 않는다.
 */
export function NoticeCards() {
  const router = useRouter();
  const [list, setList] = useState<Notice[]>([]);
  const [showAll, setShowAll] = useState(false);
  const [now, setNow] = useState(() => Date.now());
  // 방금 닫거나 연 알림 — 같은 알림이 다른 길(예비 알림 3초 뒤)로 다시 와도 카드가 되살아나지 않게 20초 동안 기억
  const closedRef = useRef<Map<string, number>>(new Map());

  useEffect(() => {
    const justClosed = (tag?: string | null) => { const t = closedRef.current.get(tag || 'mamoru-push'); return !!t && Date.now() - t < 20_000; };
    const onNotice = (e: Event) => { const d = (e as CustomEvent<NoticeInput>).detail; if (justClosed(d?.tag)) return; setNow(Date.now()); setList((l) => addNotice(l, d, Date.now())); };
    window.addEventListener('mamoru:notice', onNotice);

    const onSw = (event: MessageEvent) => {
      const d = event.data;
      if (!d || typeof d !== 'object') return;
      if (d.type === 'PUSH_IN_APP') {
        if (!justClosed(d.tag)) { setNow(Date.now()); setList((l) => addNotice(l, d as NoticeInput, Date.now())); }
        // 지금 보이는 창일 때만 「띄웠다」 — 아무 창도 답하지 않으면 서비스 워커가 윈도우 알림을 띄운다
        if (document.visibilityState === 'visible') event.ports?.[0]?.postMessage('shown');
      } else if (d.type === 'NAVIGATE_FROM_NOTIFICATION' && typeof d.url === 'string') {
        // 윈도우 알림을 눌러 들어왔으면 그 1건의 카드만 치운다(2026-12-05 — 전엔 같은 화면으로 가는 카드를 전부 치웠다).
        //   꼬리표가 안 실려 오면(옛 서비스 워커가 아직 남은 기기) 예전처럼 주소로 치운다
        if (typeof d.tag === 'string' && d.tag) { closedRef.current.set(d.tag, Date.now()); setList((l) => removeNotice(l, d.tag)); }
        else setList((l) => removeByUrl(l, d.url));
      }
    };
    const sw = typeof navigator !== 'undefined' && 'serviceWorker' in navigator ? navigator.serviceWorker : null;
    sw?.addEventListener('message', onSw);
    const tick = setInterval(() => setNow(Date.now()), 60_000);
    return () => { window.removeEventListener('mamoru:notice', onNotice); sw?.removeEventListener('message', onSw); clearInterval(tick); };
  }, []);

  // 작업 표시줄 · 홈 화면 아이콘의 숫자 (앱으로 설치했을 때)
  useEffect(() => {
    const nav = navigator as Navigator & { setAppBadge?: (n: number) => Promise<void>; clearAppBadge?: () => Promise<void> };
    if (list.length > 0) nav.setAppBadge?.(list.length).catch(() => {});
    else nav.clearAppBadge?.().catch(() => {});
  }, [list.length]);

  // 2026-12-05 TMS 를 보고 있는 동안에는 카드만 — 안 보는 사이 떴던 같은 건의 윈도우 알림은 TMS 로 돌아오는 순간 거둔다
  //   (전엔 돌아오면 카드와 윈도우 알림이 같은 내용으로 나란히 떠 있었다)
  useEffect(() => {
    if (list.length === 0) return;
    const sweep = () => { if (document.visibilityState === 'visible') list.forEach((n) => closeOsNotice(n.tag)); };
    sweep();
    document.addEventListener('visibilitychange', sweep);
    window.addEventListener('focus', sweep);
    return () => { document.removeEventListener('visibilitychange', sweep); window.removeEventListener('focus', sweep); };
  }, [list]);

  // 카드를 열거나 닫으면 같은 건의 윈도우 알림도 같이 거둔다
  const close = (n: Notice) => { closedRef.current.set(n.tag, stamp()); closeOsNotice(n.tag); setList((l) => removeNotice(l, n.tag)); };
  const openIt = (n: Notice) => { close(n); router.push(n.url); };

  const active = list.filter((n) => !n.snoozed);
  const snoozed = list.length - active.length;
  if (list.length === 0) return null;
  const shown = showAll ? active : active.slice(0, 1);

  return (
    // 2026-12-05 PC 는 화면 가운데 아래에서 올라온다 — 오른쪽 아래는 윈도우(크롬) 알림 자리라 겹쳤다
    <div data-notice-cards aria-live="polite"
      className="fixed z-[80] right-3 left-3 bottom-[calc(4.25rem+env(safe-area-inset-bottom))] md:right-auto md:left-1/2 md:-translate-x-1/2 md:bottom-5 md:w-[360px] flex flex-col gap-2 pointer-events-none print:hidden">
      <div className={`flex flex-col gap-2 ${showAll ? 'max-h-[70vh] overflow-y-auto' : ''}`}>
        {shown.map((n) => (
          <div key={n.tag} data-notice-card className="animate-fadeIn pointer-events-auto bg-[#1A1A1A] text-white rounded-[4px] px-3.5 pt-3.5 pb-3">
            <div className="flex items-center gap-2 mb-2.5">
              {/* eslint-disable-next-line @next/next/no-img-element */}
              <img src="/icon-192.png" alt="" className="w-[18px] h-[18px] invert" />
              <span className="text-[11px] font-bold tracking-wide">{noticeKind(n.url)}</span>
              <span className="ml-auto text-[11px] text-[#8d8a85]">{noticeAgo(n.at, now)}</span>
              <button type="button" aria-label="알림 닫기" title="닫기" data-notice-close onClick={() => close(n)}
                className="w-6 h-6 -mr-1.5 flex items-center justify-center text-[#8d8a85] hover:text-white"><X size={14} /></button>
            </div>
            <p className="text-[15px] font-bold leading-snug break-keep">{n.title}</p>
            {n.body && <p className="mt-1 text-[12.5px] leading-relaxed text-[#BDBAB4] break-keep line-clamp-3">{n.body}</p>}
            <div className="flex gap-1.5 mt-3">
              <button type="button" data-notice-open onClick={() => openIt(n)}
                className="flex-1 h-9 md:h-8 rounded-[2px] bg-white text-[#1A1A1A] text-xs font-semibold hover:bg-[#EDEBE6] active:bg-[#DDDAD4]">바로 열기</button>
              <button type="button" data-notice-later onClick={() => setList((l) => snoozeNotice(l, n.tag))}
                className="h-9 md:h-8 px-3 rounded-[2px] border border-[#444] text-xs font-semibold text-[#BDBAB4] hover:border-[#777] hover:text-white">나중에</button>
            </div>
          </div>
        ))}
      </div>
      {(active.length > 1 || snoozed > 0) && (
        <div data-notice-more className="pointer-events-auto bg-[#1A1A1A] text-[#BDBAB4] rounded-[4px] px-3.5 py-2 text-[11px] flex items-center justify-between gap-2">
          <span className="truncate">
            {active.length > 1 && !showAll ? `「${active[1].title}」${active.length > 2 ? ` 외 ${active.length - 2}건` : ''}` : active.length > 1 ? `알림 ${active.length}건` : ''}
            {snoozed > 0 && `${active.length > 1 ? ' · ' : ''}미뤄 둔 알림 ${snoozed}건`}
          </span>
          <span className="flex items-center gap-2.5 shrink-0">
            {snoozed > 0 && <button type="button" data-notice-wake onClick={() => { setList(wakeAll); setShowAll(true); }} className="font-semibold text-white">다시 보기</button>}
            {active.length > 1 && <button type="button" onClick={() => setShowAll((v) => !v)} className="font-semibold text-white">{showAll ? '접기' : '모두 보기'}</button>}
          </span>
        </div>
      )}
    </div>
  );
}
