/* eslint-disable no-undef */
// Firebase Messaging Service Worker — 백그라운드 푸시 알림 수신
//
// ⚠️ 외부 스크립트(gstatic firebase compat) 로드하지 않는다 — push 핸들러가
//    event.data.json() 파싱 + showNotification 만 쓰므로 firebase 라이브러리 불필요.
//    (느린/끊긴 회선서 importScripts 실패 → SW 설치 실패 → 알림 미수신 이던 문제 제거, 2026-08-01)
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));

// 메시지 수신 시 알림 표시 (백그라운드)
self.addEventListener('push', (event) => {
  if (!event.data) return;

  let payload;
  try {
    payload = event.data.json();
  } catch {
    payload = { notification: { title: 'MAMORU', body: event.data.text() } };
  }

  const notif = payload.notification || {};
  const title = notif.title || 'MAMORU TMS';
  // tag 우선순위: data.tag → notification.tag (webpush.notification 경로) → fallback
  // Realtime/window.Notification 경로와 동일 tag 사용 → 브라우저 자동 dedup
  const options = {
    body: notif.body || '',
    icon: '/icon-192.png',
    badge: '/icon-192.png',
    tag: payload.data?.tag || notif.tag || 'mamoru-default',
    data: payload.data || {},
    requireInteraction: true,
  };

  // 🔴 2026-09-29: 표시 직후 "받았음" 신호 → 서버가 2분 안에 휴대폰 수신을 확인 못 하면 사장님 메일
  //    (로그인 여부와 무관하게 동작 — /api/push/ack 는 무인증)
  event.waitUntil(
    deliver(title, options).then(() => ackReceived(payload.data?.nid))
  );
});

// 2026-12-04 화면 안 알림 카드(B안) — TMS 를 보고 있으면 윈도우 알림 대신 화면 안 카드로.
//   보이는 TMS 창에 「이 알림 띄울래?」(PUSH_IN_APP)를 묻고 1초 안에 「띄웠다」는 답이 오면 윈도우 알림을 띄우지 않는다.
//   답이 없으면(창이 없음 · 가려짐 · 카드가 없는 화면(/contract 서명 등) · 화면 고장) 예전처럼 윈도우 알림 — 알림을 놓치는 일은 없다.
async function askVisibleWindows(title, options) {
  let wins = [];
  try { wins = await self.clients.matchAll({ type: 'window', includeUncontrolled: true }); } catch { return false; }
  const visible = wins.filter((c) => {
    try { return c.visibilityState === 'visible' && new URL(c.url).origin === self.location.origin; } catch { return false; }
  });
  if (visible.length === 0) return false;
  return new Promise((resolve) => {
    let done = false;
    const finish = (v) => { if (!done) { done = true; resolve(v); } };
    setTimeout(() => finish(false), 1000);
    for (const c of visible) {
      try {
        const ch = new MessageChannel();
        ch.port1.onmessage = (e) => { if (e.data === 'shown') finish(true); };
        c.postMessage({ type: 'PUSH_IN_APP', title, body: options.body, url: (options.data && options.data.url) || '/dashboard', tag: options.tag }, [ch.port2]);
      } catch { /* 이 창은 건너뜀 */ }
    }
  });
}

async function deliver(title, options, skipIfShown) {
  if (await askVisibleWindows(title, options)) return;
  if (skipIfShown) {
    // 예비 길(실시간) — 같은 꼬리표 알림이 이미 떠 있으면 다시 띄우지 않는다(윈도우 크롬은 바꿔치기해도 팝업을 또 띄움)
    const shown = await self.registration.getNotifications({ tag: options.tag }).catch(() => []);
    if (shown.length > 0) return;
  }
  return self.registration.showNotification(title, options);
}

// 페이지가 Cache API 에 넣어둔 기기 id (SW 에선 localStorage 를 못 읽는다) — use-push-notifications 참고
async function readDeviceId() {
  try {
    const res = await caches.match('/__mamoru_device');
    return res ? await res.text() : '';
  } catch {
    return '';
  }
}

async function ackReceived(nid) {
  if (!nid) return;
  try {
    const deviceId = await readDeviceId();
    await fetch('/api/push/ack', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ nid, deviceId, ua: self.navigator.userAgent }),
    });
  } catch {
    // 신호 실패 = 서버 입장에선 미수신 → 메일이 한 번 더 올 뿐, 알림 누락은 없다
  }
}

// 브라우저가 푸시 구독을 교체/만료시킴 → 이 기기의 FCM 토큰이 죽는다.
// SW 안에선 새 FCM 토큰을 받을 수 없으므로(Firebase SDK 미탑재) 서버에 알려 사장님께 "앱 한 번 열기" 메일을 보낸다.
self.addEventListener('pushsubscriptionchange', (event) => {
  event.waitUntil((async () => {
    try {
      const deviceId = await readDeviceId();
      await fetch('/api/push/lost', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ deviceId }),
      });
    } catch { /* noop */ }
  })());
});

// 클라이언트에서 특정 tag 알림 회수 요청 수신
// { type: 'DISMISS', tag: 'mamoru-as_received-AS-YYYYMMDD-NNN' }
self.addEventListener('message', (event) => {
  const data = event.data || {};
  // 예비 윈도우 알림 요청(대표 창이 실시간으로 받은 것) — 푸시가 안 왔을 때만 뜬다
  if (data.type === 'FALLBACK_SHOW' && data.title && data.tag) {
    event.waitUntil(deliver(data.title, {
      body: data.body || '', icon: '/icon-192.png', badge: '/icon-192.png', tag: data.tag,
      data: { url: data.url || '/dashboard', tag: data.tag }, requireInteraction: true,
    }, true));
    return;
  }
  if (data.type === 'DISMISS' && data.tag) {
    event.waitUntil(
      self.registration.getNotifications({ tag: data.tag }).then((notifs) => {
        notifs.forEach((n) => n.close());
      })
    );
  }
});

// 알림 클릭 시 TMS 열기
// 우선순위: ① 이미 열린 same-origin TMS 인스턴스(PWA/탭)가 있으면 그걸 focus + navigate
//           ② 없을 때만 새 창 생성
// 어느 페이지에 있든 (sales/orders/customers/manual-invoices 등) 매칭되도록 origin 기준으로 매칭
self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const targetUrl = event.notification.data?.url || '/dashboard';
  const clickedTag = event.notification.tag || ''; // 2026-12-05 누른 알림 1건의 카드만 치우게 꼬리표를 같이 보낸다

  event.waitUntil((async () => {
    const allClients = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });

    // 같은 origin (TMS) 클라이언트 후보 — PWA standalone 인스턴스도 여기 포함됨
    const candidates = allClients.filter((c) => {
      try {
        return new URL(c.url).origin === self.location.origin;
      } catch {
        return false;
      }
    });

    if (candidates.length > 0) {
      // 가장 최근 활성화된 것이 일반적으로 배열 앞쪽이지만, focused 우선 → 그 외 첫 항목
      const focused = candidates.find((c) => c.focused) || candidates[0];

      // PWA standalone(Android Chrome 등)에서 focused.navigate() 가 막히는 경우 대비:
      // 클라이언트(NotificationNavigator)에 postMessage 로 navigate 요청 → Next.js router 가 처리 (2026-05-23 fix)
      try {
        focused.postMessage({ type: 'NAVIGATE_FROM_NOTIFICATION', url: targetUrl, tag: clickedTag });
      } catch {
        // postMessage 실패해도 navigate 시도는 진행
      }

      try {
        if ('navigate' in focused && typeof focused.navigate === 'function') {
          await focused.navigate(targetUrl);
        }
      } catch {
        // navigate 막힘 → postMessage 가 클라이언트에서 처리할 것
      }
      return focused.focus();
    }

    // 같은 origin 인스턴스가 전혀 없을 때만 새 창
    return self.clients.openWindow(targetUrl);
  })());
});
