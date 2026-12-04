/**
 * 실시간 푸시 알림 훅
 *
 * 1. FCM 토큰 발급 → 서버 저장 (모바일 백그라운드 푸시)
 * 2. Supabase Realtime 구독 (포그라운드 알림음 + 브라우저 Notification)
 */

import { useEffect, useRef } from 'react';
import { useSetting } from './use-settings';
import { createClient } from '@/lib/supabase/client';

export function usePushNotifications() {
  const soundEnabled = useSetting<boolean>('notifications.sound_enabled', true);
  const subscribed = useRef(false);
  const fcmRegistered = useRef(false);
  const audioRef = useRef<HTMLAudioElement | null>(null);
  // 2026-12-04 대표 창 — TMS 창을 여러 개 열어 두면 창마다 알림 · 소리가 따로 나서 PC에 3개씩 쌓였다.
  //   브라우저 창 잠금(navigator.locks)을 쥔 창 하나만 예비 알림 · 소리를 맡는다. 그 창을 닫으면 다음 창이 자동으로 이어받는다.
  const isLeader = useRef(false);
  useEffect(() => {
    if (typeof navigator === 'undefined' || !('locks' in navigator)) { isLeader.current = true; return; } // 잠금 기능이 없으면 예전처럼
    let abort: AbortController | null = null;
    let release: () => void = () => {};
    const acquire = () => {
      if (abort) return;
      abort = new AbortController();
      const held = new Promise<void>((r) => { release = r; });
      navigator.locks.request('mamoru-push-leader', { signal: abort.signal }, () => { isLeader.current = true; return held; })
        .catch(() => { /* 창을 떠나 기다림을 그만둠 */ });
    };
    const drop = () => { isLeader.current = false; release(); abort?.abort(); abort = null; };
    // 페이지를 떠날 때(뒤로 가기 저장 포함) 반드시 내려놓는다 — 안 그러면 떠난 페이지가 쥔 채로 남아 아무 창도 알림을 못 맡는다
    const onShow = (e: PageTransitionEvent) => { if (e.persisted) acquire(); };
    window.addEventListener('pagehide', drop);
    window.addEventListener('pageshow', onShow);
    acquire();
    return () => { window.removeEventListener('pagehide', drop); window.removeEventListener('pageshow', onShow); drop(); };
  }, []);

  // FCM 토큰 발급 + 서버 등록 (1회)
  useEffect(() => {
    if (fcmRegistered.current) return;
    if (typeof window === 'undefined') return;
    if (!('serviceWorker' in navigator)) return;

    fcmRegistered.current = true;

    (async () => {
      try {
        // 🔴 2026-09-29: 등록 로직은 lib/firebase/register.ts 로 분리 (로그인 화면에서도 재등록)
        const { registerPushDevice } = await import('@/lib/firebase/register');
        await registerPushDevice({ allowPrompt: true });
      } catch (err) {
        console.error('[Push] FCM 토큰 등록 실패:', err);
      }
    })();
  }, []);

  // Supabase Realtime 구독 (포그라운드 알림)
  useEffect(() => {
    if (!soundEnabled || subscribed.current) return;
    if (typeof window === 'undefined') return;

    // 브라우저 알림 권한 요청
    if ('Notification' in window && Notification.permission === 'default') {
      Notification.requestPermission();
    }

    // 알림음 프리로드
    audioRef.current = new Audio('/notification.wav');
    audioRef.current.volume = 0.5;

    // Supabase Realtime 구독
    const supabase = createClient();
    const channel = supabase
      .channel('push-notifications')
      .on(
        'postgres_changes',
        { event: 'INSERT', schema: 'public', table: 'push_notifications' },
        (payload) => {
          const data = payload.new as { title: string; body: string; url?: string; tag?: string };
          if (!isLeader.current) return; // 대표 창이 아니면 아무것도 안 함(알림 · 소리는 대표 창 한 곳에서만)

          // 브라우저 알림 — 2026-11-22: 탭이 직접 띄우던 것(new Notification)을 서비스 워커로 옮김.
          //   윈도우 크롬은 탭이 띄운 알림과 서비스 워커(FCM)가 띄운 알림을 다른 출처로 봐서, 같은 tag 여도
          //   하나로 합치지 못하고 두 번 떴다(「각인 문구 도착」 2번). 같은 곳(서비스 워커)에서 같은 tag 로 띄우면
          //   먼저 뜬 것을 조용히 바꿔치기 한다. 누르면 서비스 워커의 notificationclick 이 data.url 로 연다.
          if ('Notification' in window && Notification.permission === 'granted') {
            const tag = data.tag || 'mamoru-push';
            const showInPage = () => {
              const notif = new Notification(data.title, { body: data.body, icon: '/icon-192.png', tag, requireInteraction: true });
              notif.onclick = () => { window.focus(); if (data.url) window.location.href = data.url; notif.close(); };
            };
            // 2026-12-04 예비 알림은 푸시(FCM)가 안 왔을 때만 — 3초 기다렸다가 같은 tag 알림이 이미 떠 있으면 띄우지 않는다.
            //   윈도우 크롬은 같은 tag 로 바꿔치기해도 팝업을 다시 띄워서, 푸시 1개 + 창 수만큼 쌓였다
            setTimeout(() => {
              const sw = 'serviceWorker' in navigator ? navigator.serviceWorker.getRegistration() : Promise.resolve(undefined);
              sw.then(async (reg) => {
                if (!reg) { showInPage(); return; }
                const shown = await reg.getNotifications({ tag }).catch(() => []);
                if (shown.length > 0) return; // 푸시가 이미 띄움
                return reg.showNotification(data.title, {
                  body: data.body, icon: '/icon-192.png', badge: '/icon-192.png', tag,
                  data: { url: data.url || '/dashboard', tag }, requireInteraction: true,
                });
              }).catch(showInPage);
            }, 3000);
          }

          // 알림음 재생
          if (audioRef.current) {
            audioRef.current.currentTime = 0;
            audioRef.current.play().catch(() => {});
          }
        }
      )
      .subscribe();

    subscribed.current = true;
    console.log('[Push] Realtime 구독 시작');

    return () => {
      supabase.removeChannel(channel);
      subscribed.current = false;
    };
  }, [soundEnabled]);
}
