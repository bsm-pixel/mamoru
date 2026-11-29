#!/usr/bin/env node
/**
 * 고객 페이지 자동 검사 (check:page) — 2026-11-29 작업실 47번
 *
 * 무엇을: page.mamoru.kr 고객 페이지를 폰 폭(360 · 390 · 412)으로 실제로 띄워 재고, 기준에 어긋나면 실패.
 *   기준 원본 = projects/brand/css/mamoru-page-standard.css · 대상 목록 = scripts/check-page/pages.json
 * 어떻게: 이 스크립트가 저장소를 작은 로컬 서버로 띄운다(file:/// 로 열지 않는다 — 그림·자료가 막혀 오판).
 *   자료가 있어야 보이는 화면(수리내역서 · 후기 쓰기 · 정품확인)은 시험용 가짜 자료로 띄운다(고객 자료 안 씀).
 * 쓰는 법:
 *   node scripts/check-page/check-page.mjs                 전부
 *   node scripts/check-page/check-page.mjs as/page_guide   이름에 이 글자가 든 쪽만
 *   --summary   쪽 · 규칙별 개수만     --json <파일>   결과를 파일로
 * 끝 코드: 실패 0이면 0, 하나라도 있으면 1 (올리기 전 훅이 이 값으로 막는다)
 */
import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const REPO = path.resolve(HERE, '../..');
const CONFIG = JSON.parse(fs.readFileSync(path.join(HERE, 'pages.json'), 'utf8'));
const ROOT = path.join(REPO, CONFIG.root);

// puppeteer-core 는 TMS 앱에 이미 설치돼 있다(새로 내려받지 않는다)
const require = createRequire(path.join(REPO, 'projects/Total_Management_System/app/package.json'));
const puppeteer = require('puppeteer-core');

const CHROME = process.env.CHROME_PATH || [
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  '/usr/bin/google-chrome',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
].find((p) => fs.existsSync(p));

const args = process.argv.slice(2);
const SUMMARY = args.includes('--summary');
const jsonIdx = args.indexOf('--json');
const JSON_OUT = jsonIdx >= 0 ? args[jsonIdx + 1] : null;
const FILTER = args.filter((a, i) => !a.startsWith('--') && !(jsonIdx >= 0 && i === jsonIdx + 1));

// ── 대상 쪽 고르기 (폴더 기준 — 새 쪽은 자동 포함) ──
function globToRe(g) { return new RegExp('^' + g.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '[^/]*') + '$'); }
function listPages() {
  const inc = CONFIG.include.map(globToRe);
  const exc = new Set(CONFIG.exclude);
  const out = [];
  for (const dir of new Set(CONFIG.include.map((g) => g.split('/')[0]))) {
    const abs = path.join(ROOT, dir);
    if (!fs.existsSync(abs)) continue;
    for (const f of fs.readdirSync(abs)) {
      const rel = `${dir}/${f}`;
      if (inc.some((re) => re.test(rel)) && !exc.has(rel)) out.push(rel);
    }
  }
  return out.sort().filter((p) => !FILTER.length || FILTER.some((f) => p.includes(f)));
}

// ── 시험용 가짜 자료 (실제 고객 아님) ──
const FIXTURES = {
  report: {
    match: /\/api\/repair\/report/,
    body: {
      success: true, as_id: 'AS-TEST-0001', customer_name: '시험고객', qty_mamoru: 1, qty_other: 1, total_scissors: 2,
      service_cost: 30000, shipping_fee: 0, total_amount: 30000, in_date: '2026. 11. 20.', out_date: '2026. 11. 22.', out_label: '전달일',
      worker: '마모루', comment: '', work_summary: '무뎌짐 2자루 복원',
      type_counts: { '블런트': 2 },
      scissors: [1, 2].map((n) => ({
        number: n, type: '블런트', photo: 'img/diagram/blunt-img1.webp', photo_marks: [], comment: '', worker: '마모루', v3: true,
        diagram: 'blunt', views: ['blade'], layers: [], layer_colors: {}, zoom_photos: [],
        wounds: [{ title: '날끝 무뎌짐', color: '#1A1A1A', desc: ['무뎌진 부분이 확인되어 복원했습니다'] }],
      })),
    },
  },
  review: { match: /\/api\/reviews\/info/, body: { name: '시험고객', typeLabel: '복원수리', date: '2026. 11. 20.' } },
  verify: { match: /\/api\/verify\//, body: { valid: true, product: { name: 'MAMORU 시험 가위 6.0', description: '시험용 제품 설명' }, details: { sold_at: '2026-11-01', sold_via: '매장' } } },
};

// ── 작은 정적 서버 ──
const TYPES = { '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.js': 'application/javascript', '.svg': 'image/svg+xml', '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.webp': 'image/webp', '.gif': 'image/gif', '.mp4': 'video/mp4', '.webm': 'video/webm', '.json': 'application/json', '.woff2': 'font/woff2', '.ico': 'image/x-icon' };
function startServer() {
  return new Promise((resolve) => {
    const srv = http.createServer((req, res) => {
      const u = decodeURIComponent(new URL(req.url, 'http://x').pathname);
      let f = path.join(REPO, u);
      if (!f.startsWith(REPO)) { res.writeHead(403); return res.end(); }
      if (fs.existsSync(f) && fs.statSync(f).isDirectory()) f = path.join(f, 'index.html');
      if (!fs.existsSync(f)) { res.writeHead(404); return res.end('없음'); }
      res.writeHead(200, { 'Content-Type': TYPES[path.extname(f).toLowerCase()] || 'application/octet-stream' });
      fs.createReadStream(f).pipe(res);
    });
    srv.listen(0, '127.0.0.1', () => resolve(srv));
  });
}

// ── 화면 안에서 재는 함수 (브라우저에서 실행) ──
function audit(pageLevel) {
  const W = window.innerWidth;
  const out = [];
  const SCALE = [16, 20, 24, 32, 64];
  const START = [0, 20, 36, 64]; // 0 끝까지 사진 · 20 본문 · 36 안내 틀(.mp-note 선 2 + 안쪽 14) · 64 번호 옆 글
  const desc = (el) => {
    let s = el.tagName.toLowerCase();
    if (el.id) s += '#' + el.id;
    const c = (typeof el.className === 'string' ? el.className : '').trim().split(/\s+/).filter(Boolean).slice(0, 2);
    if (c.length) s += '.' + c.join('.');
    const t = (el.innerText || el.getAttribute('aria-label') || el.getAttribute('alt') || '').replace(/\s+/g, ' ').trim().slice(0, 18);
    return t ? `${s} 「${t}」` : s;
  };
  const add = (rule, el, now, want) => out.push({ rule, el: typeof el === 'string' ? el : desc(el), now: String(now), want: String(want) });
  const cs = (el) => getComputedStyle(el);
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    if (r.width < 1 || r.height < 1) return false;
    for (let e = el; e && e.nodeType === 1; e = e.parentElement) {
      const s = cs(e);
      if (s.display === 'none' || s.visibility === 'hidden' || parseFloat(s.opacity) < 0.05) return false;
    }
    return true;
  };
  const inHScroll = (el) => { for (let e = el.parentElement; e && e !== document.body; e = e.parentElement) { const ox = cs(e).overflowX; if ((ox === 'auto' || ox === 'scroll') && e.scrollWidth > e.clientWidth + 1) return true; } return false; };
  const inFixedOverlay = (el) => { for (let e = el; e && e !== document.body; e = e.parentElement) { const s = cs(e); if (s.position === 'fixed' && e.getBoundingClientRect().height > window.innerHeight * 0.6) return true; } return false; };
  const colorOk = (el) => !!el.closest('[data-mp-color-ok]');
  // 사진 위에 떠 있는 표시 · 화면 덮는 창 · 장식(aria-hidden)은 줄 맞춤 검사에서 뺀다(글씨 크기 · 대비는 그대로 본다)
  const floating = (el) => { for (let e = el; e && e !== document.body; e = e.parentElement) { const p = cs(e).position; if (p === 'absolute' || p === 'fixed' || p === 'sticky') return true; if (e.getAttribute('aria-hidden') === 'true') return true; } return false; };
  const clamped = (el) => { for (let e = el; e && e !== document.body; e = e.parentElement) { const s = cs(e); if ((s.webkitLineClamp && s.webkitLineClamp !== 'none') || s.textOverflow === 'ellipsis') return true; } return false; };
  const parseRGB = (c) => { const m = c.match(/rgba?\(([^)]+)\)/); if (!m) return null; const p = m[1].split(/[ ,/]+/).filter(Boolean).map(Number); return { r: p[0], g: p[1], b: p[2], a: p.length > 3 ? p[3] : 1 }; };
  const lum = ({ r, g, b }) => { const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); }; return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b); };
  const blend = (fg, bg) => ({ r: fg.r * fg.a + bg.r * (1 - fg.a), g: fg.g * fg.a + bg.g * (1 - fg.a), b: fg.b * fg.a + bg.b * (1 - fg.a), a: 1 });
  const bgOf = (el) => {
    for (let e = el; e; e = e.parentElement) {
      const s = cs(e);
      if (s.backgroundImage && s.backgroundImage !== 'none' && !/gradient/.test(s.backgroundImage)) return null; // 사진 위 글자 — 판정 안 함
      const c = parseRGB(s.backgroundColor);
      if (c && c.a > 0.5) return c;
    }
    return { r: 255, g: 255, b: 255, a: 1 };
  };
  const chromatic = (c) => c && c.a > 0.05 && (Math.max(c.r, c.g, c.b) - Math.min(c.r, c.g, c.b)) > 14;
  const near = (v, list) => list.some((x) => Math.abs(v - x) <= 1);

  // 1) 가로 넘침
  if (document.documentElement.scrollWidth > W + 1) {
    let worst = null;
    for (const el of document.body.querySelectorAll('*')) { if (!visible(el) || inHScroll(el)) continue; const r = el.getBoundingClientRect(); if (r.right > W + 1 && (!worst || r.right > worst.r)) worst = { el, r: r.right }; }
    add('가로 넘침', worst ? worst.el : 'body', `${document.documentElement.scrollWidth}px`, `${W}px 이하`);
  }

  // 2) og:image · 3) 금칙어 — 쪽 단위라 탭마다 반복하지 않는다
  if (pageLevel) {
    // 아임웹에 붙여 넣는 조각(fragment)은 그 페이지의 머리를 쓰므로 og:image 검사 안 함
    if (!window.__mpFragment && !document.querySelector('meta[property="og:image"][content]')) add('대표 이미지 없음', 'head', 'og:image 없음', 'og:image');
    const html = document.documentElement.innerHTML.replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<!--[\s\S]*?-->/g, '').replace(/<[^>]+>/g, ' ');
    for (const w of ['할인', '특가']) if (html.includes(w)) add('금칙어', 'body', w, '사실만 적는 문장');
  }

  const all = [...document.body.querySelectorAll('*')].filter((el) => !['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'BR', 'svg'].includes(el.tagName) && !el.closest('svg') && visible(el));

  for (const el of all) {
    const s = cs(el);
    const r = el.getBoundingClientRect();
    const directText = [...el.childNodes].filter((n) => n.nodeType === 3).map((n) => n.textContent).join('').replace(/\s+/g, ' ').trim();
    const fs = parseFloat(s.fontSize);

    // 4) 글씨 크기 · 대비 · 넘침 · 한 글자 줄
    if (directText) {
      if (/[가-힣]/.test(directText) && fs < 12.95) add('한글 13px 미만', el, `${fs}px`, '13px 이상');
      if (fs < 18) {
        const bg = bgOf(el);
        const fg = parseRGB(s.color);
        if (bg && fg) {
          let op = 1; for (let e = el; e; e = e.parentElement) op *= parseFloat(cs(e).opacity);
          const c = blend({ ...fg, a: fg.a * op }, bg);
          const L1 = lum(c), L2 = lum(bg);
          const ratio = (Math.max(L1, L2) + 0.05) / (Math.min(L1, L2) + 0.05);
          if (ratio < 4.5) add('작은 글씨 대비 부족', el, `${ratio.toFixed(1)}:1 (${fs}px)`, '4.5:1 이상');
        }
      }
      if (el.scrollWidth > el.clientWidth + 1 && el.clientWidth > 0 && s.overflowX === 'visible' && s.display !== 'inline') add('글이 칸을 넘침', el, `${el.scrollWidth}px`, `${el.clientWidth}px 안`);
      // 한 글자만 다음 줄로
      const tn = [...el.childNodes].filter((n) => n.nodeType === 3 && n.textContent.trim()).pop();
      if (tn && /[가-힣A-Za-z0-9]/.test(tn.textContent) && !clamped(el)) {
        const txt = tn.textContent.replace(/\s+$/, '');
        const rng = document.createRange();
        const topAt = (i) => { rng.setStart(tn, i); rng.setEnd(tn, i + 1); const rr = rng.getClientRects()[0]; return rr ? rr.top : null; };
        const last = txt.length - 1; const lastTop = topAt(last);
        if (lastTop != null && el.getClientRects().length && r.height > fs * 1.9) {
          let n = 0, i = last;
          for (; i >= 0 && i > last - 8; i--) { const t = topAt(i); if (t == null || Math.abs(t - lastTop) > 2) break; if (/[가-힣A-Za-z0-9]/.test(txt[i])) n++; }
          if (n === 1 && i >= 0 && i > last - 8) add('한 글자만 다음 줄', el, `마지막 줄 「${txt.slice(i + 1).trim()}」`, '두 글자 이상');
        }
      }
    }

    // 5) 누르는 곳 44
    const interactive = el.matches('a[href], button, [role="tab"], [role="button"], input:not([type="hidden"]), select, textarea, summary, [onclick]');
    if (interactive && !el.parentElement.closest('a[href], button, [role="tab"], [role="button"], summary, [onclick]')) {
      let box = r; let target = el;
      if (el.matches('input[type="checkbox"], input[type="radio"]')) { const lb = el.closest('label') || (el.id && document.querySelector(`label[for="${el.id}"]`)); if (lb) { box = lb.getBoundingClientRect(); target = lb; } }
      const inlineInText = s.display === 'inline' && el.parentElement && [...el.parentElement.childNodes].some((n) => n.nodeType === 3 && n.textContent.trim());
      if (!inlineInText && box.height < 43.5) add('누르는 곳 44 미만', target, `${Math.round(box.width)}×${Math.round(box.height)}`, '높이 44 이상');
    }

    // 6) 모서리 0 · 2 · 4 (완전한 원은 통과)
    const rads = [s.borderTopLeftRadius, s.borderTopRightRadius, s.borderBottomRightRadius, s.borderBottomLeftRadius].map((v) => (v.includes('%') ? (parseFloat(v) / 100) * Math.min(r.width, r.height) : parseFloat(v)) || 0);
    const maxR = Math.max(...rads);
    if (maxR > 0 && !near(maxR, [2, 4]) && maxR < Math.min(r.width, r.height) / 2 - 1) add('모서리 0·2·4 밖', el, `${Math.round(maxR)}px`, '0 · 2 · 4px');

    // 7) 무채색만
    if (!colorOk(el)) {
      const cols = [['글자', s.color, directText], ['바탕', s.backgroundColor, true], ['선', parseFloat(s.borderTopWidth) || parseFloat(s.borderLeftWidth) ? s.borderTopColor : null, true]];
      for (const [k, v, use] of cols) { if (!use || !v) continue; const c = parseRGB(v); if (chromatic(c)) { add('무채색이 아닌 색', el, `${k} ${v}`, '브랜드 10색'); break; } }
    }

    // 8) 사진 설명글
    if (el.tagName === 'IMG' && !el.hasAttribute('alt')) add('사진 설명글(alt) 없음', el, 'alt 없음', 'alt');

    // 9) 왼쪽 · 오른쪽 시작선 (가로 스크롤 안 · 화면 덮는 창 안은 제외)
    const content = el.matches('p, h1, h2, h3, h4, h5, h6, li, img, table, figure, blockquote, video, iframe');
    if (content && !inHScroll(el) && !inFixedOverlay(el) && !floating(el)) {
      const bleed = r.left <= 0.5 && r.width >= W - 1;
      if (!bleed) {
        if (r.left > 0.5 && r.left < 19.5) add('왼쪽 여백 20 미만', el, `${Math.round(r.left)}px`, '20px');
        if (r.right > W - 19.5 && r.right <= W + 1) add('오른쪽 여백 20 미만', el, `${Math.round(W - r.right)}px`, '20px');
        // 줄 첫머리 요소(왼쪽에 같은 줄 형제가 없음)의 시작선은 20(본문) · 64(번호 옆 글) · 0(끝까지 사진)
        // 같은 줄 왼쪽에 다른 칸이 있으면 줄 첫머리가 아니다 — 부모만이 아니라 가까운 격자·가로줄(grid/flex, 4단계 위까지)의 다른 칸도 본다
        const leftNeighbor = (node) => [...(node.parentElement ? node.parentElement.children : [])].some((sib) => sib !== node && visible(sib) && (() => { const q = sib.getBoundingClientRect(); return q.right <= r.left + 1 && q.bottom > r.top + 2 && q.top < r.bottom - 2; })());
        let hasLeft = leftNeighbor(el);
        for (let n = el, i = 0; !hasLeft && n.parentElement && i < 4; n = n.parentElement, i++) { const d = cs(n.parentElement).display; if (/grid|flex/.test(d) && leftNeighbor(n)) hasLeft = true; }
        const firstInRow = r.left < W / 2 && !hasLeft;
        if (firstInRow && s.textAlign !== 'center' && !near(r.left, START) && el.matches('p, h1, h2, h3, h4, h5, h6, li, img, table, figure, blockquote')) add('시작선이 20·64 아님', el, `${Math.round(r.left)}px`, '20 · 64px');
      }
    }
  }

  // 10) 같은 종류 줄끼리 — 시작선 · 간격
  const sig = (e) => e ? e.tagName + '.' + (typeof e.className === 'string' ? e.className.trim().split(/\s+/).sort().join('.') : '') : '';
  const groups = new Map();
  for (const el of all) {
    if (!(typeof el.className === 'string' && el.className.trim()) || inHScroll(el) || floating(el)) continue;
    const gp = el.parentElement && el.parentElement.parentElement;
    if (!gp) continue;
    const key = gp; const k2 = sig(el) + '|' + sig(el.parentElement);
    if (!groups.has(key)) groups.set(key, new Map());
    const m = groups.get(key); if (!m.has(k2)) m.set(k2, []); m.get(k2).push(el);
  }
  const seen = new Set();
  for (const m of groups.values()) for (const [k2, els] of m) {
    if (els.length < 2 || seen.has(k2 + els[0].getBoundingClientRect().top)) continue;
    const rs = els.map((e) => ({ e, r: e.getBoundingClientRect() })).sort((a, b) => a.r.top - b.r.top);
    const stacked = rs.filter((x, i) => i === 0 || x.r.top > rs[i - 1].r.top + 2);
    if (stacked.length < 2) continue;
    const lefts = stacked.map((x) => Math.round(x.r.left));
    // 위아래로 겹쳐 놓인(같은 열) 것끼리만 비교 — 옆에 나란히 선 다른 열(2열 카드 등)은 시작선이 다른 게 정상
    const misaligned = stacked.some((a, i) => stacked.some((b, j) => j > i && Math.abs(a.r.left - b.r.left) > 2 && a.r.left < b.r.right && b.r.left < a.r.right));
    if (misaligned) { add('같은 줄끼리 시작선 다름', stacked[lefts.indexOf(Math.max(...lefts))].e, lefts.join(' / ') + 'px', '같은 값'); seen.add(k2 + els[0].getBoundingClientRect().top); }
    // 간격 — 바로 붙어 있는 같은 종류 형제끼리만(사이에 다른 요소가 끼면 재지 않음)
    const sameParent = stacked.every((x) => x.e.parentElement === stacked[0].e.parentElement);
    if (sameParent && stacked.length >= 2) {
      const gaps = []; for (let i = 1; i < stacked.length; i++) { const prev = stacked[i].e.previousElementSibling; if (prev === stacked[i - 1].e) gaps.push(Math.round(stacked[i].r.top - stacked[i - 1].r.bottom)); }
      const pos = gaps.filter((g) => g > 0);
      if (pos.length >= 2 && Math.max(...pos) - Math.min(...pos) > 2) add('같은 줄끼리 간격 다름', stacked[0].e, pos.join(' / ') + 'px', '같은 값');
      for (const g of pos) if (g >= 14 && !near(g, SCALE)) { add('간격이 16·20·24·32·64 밖', stacked[0].e, `${g}px`, SCALE.join(' · ')); break; }
    }
  }
  return out;
}

async function settle(page) {
  // 움직임을 먼저 멈춘 뒤(나타나기 효과가 바로 끝나게) 스크롤로 나타나는 요소를 다 깨운다
  await page.addStyleTag({ content: '*,*::before,*::after{animation-duration:0s!important;animation-delay:0s!important;transition:none!important;animation-timeline:auto!important}' });
  await page.evaluate(async () => {
    const H = () => document.documentElement.scrollHeight;
    for (let y = 0; y < H(); y += Math.round(window.innerHeight * 0.5)) { window.scrollTo(0, y); await new Promise((r) => setTimeout(r, 120)); }
    window.scrollTo(0, H()); await new Promise((r) => setTimeout(r, 200));
    window.scrollTo(0, 0);
  });
  await new Promise((r) => setTimeout(r, 600));
}

async function main() {
  if (!CHROME) { console.error('크롬을 찾지 못했습니다 (CHROME_PATH 로 지정)'); process.exit(2); }
  const pages = listPages();
  if (!pages.length) { console.log('검사할 쪽 없음'); return; }
  const srv = await startServer();
  const base = `http://127.0.0.1:${srv.address().port}/${CONFIG.root}/`;
  const browser = await puppeteer.launch({ executablePath: CHROME, headless: true, args: ['--no-sandbox', '--autoplay-policy=no-user-gesture-required'] });
  const results = [];
  try {
    for (const rel of pages) {
      const cfg = (CONFIG.pages || {})[rel] || {};
      for (const W of CONFIG.widths) {
        const page = await browser.newPage();
        // 조각(fragment)은 viewport 머리말이 없어(아임웹 페이지 것을 씀) 모바일 흉내를 내면 폭이 980으로 잡힌다 → 폭을 그대로 쓴다
        await page.setViewport({ width: W, height: 800, deviceScaleFactor: 1, isMobile: !cfg.fragment, hasTouch: true });
        page.on('dialog', (d) => d.dismiss().catch(() => {}));
        if (cfg.fragment) await page.evaluateOnNewDocument(() => { window.__mpFragment = true; });
        if (cfg.fixture) {
          const fx = FIXTURES[cfg.fixture];
          await page.setRequestInterception(true);
          page.on('request', (req) => {
            if (fx.match.test(req.url())) return req.respond({ status: 200, contentType: 'application/json', headers: { 'Access-Control-Allow-Origin': '*' }, body: JSON.stringify(fx.body) });
            req.continue();
          });
        }
        try {
          // url: 실제 운영 주소 형태가 파일 이름과 다를 때(예: verify/?t=…)
          await page.goto(base + (cfg.url || rel + (cfg.query || '')), { waitUntil: 'networkidle2', timeout: 45000 });
        } catch (e) { results.push({ page: rel, tab: '-', width: W, rule: '열리지 않음', el: '-', now: e.message.slice(0, 80), want: '열림' }); await page.close(); continue; }
        await new Promise((r) => setTimeout(r, 1200));
        const tabCount = cfg.tabs ? await page.$$eval(cfg.tabs, (els) => els.length) : 0;
        const runs = tabCount ? [...Array(tabCount).keys()] : [null];
        for (const t of runs) {
          let tabName = '-';
          if (t !== null) {
            tabName = await page.evaluate((sel, i) => { const b = document.querySelectorAll(sel)[i]; b.scrollIntoView({ block: 'center' }); b.click(); return (b.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 12) || `탭${i + 1}`; }, cfg.tabs, t);
            await new Promise((r) => setTimeout(r, 500));
          }
          await settle(page);
          const found = await page.evaluate(audit, t === null || t === 0);
          for (const f of found) results.push({ page: rel, tab: tabName, width: W, ...f });
        }
        await page.close();
      }
    }
  } finally { await browser.close(); srv.close(); }

  // 같은 문제는 폭을 묶어 한 줄로
  const merged = new Map();
  for (const r of results) {
    const k = [r.page, r.tab, r.rule, r.el, r.want].join('|');
    if (!merged.has(k)) merged.set(k, { ...r, widths: [] });
    const m = merged.get(k); m.widths.push(r.width); if (r.width === 360) m.now = r.now;
  }
  const rows = [...merged.values()];
  if (JSON_OUT) fs.writeFileSync(JSON_OUT, JSON.stringify(rows, null, 1));
  if (SUMMARY || rows.length > 400) {
    const cnt = {}; for (const r of rows) { cnt[r.page] = cnt[r.page] || {}; cnt[r.page][r.rule] = (cnt[r.page][r.rule] || 0) + 1; }
    for (const [p, m] of Object.entries(cnt)) { console.log(`■ ${p}`); for (const [k, v] of Object.entries(m).sort((a, b) => b[1] - a[1])) console.log(`   ${k}: ${v}`); }
  }
  if (!SUMMARY) {
    for (const r of rows.slice(0, 400)) console.log(`✗ ${r.page} | ${r.tab} | ${r.rule} | ${r.el} | 지금 ${r.now} | 기준 ${r.want} | 폭 ${r.widths.join('·')}`);
    if (rows.length > 400) console.log(`… 외 ${rows.length - 400}건 (--json 으로 전체)`);
  }
  console.log(`\n고객 페이지 검사: ${pages.length}쪽 · 폭 ${CONFIG.widths.join('·')} · 실패 ${rows.length}건`);
  process.exitCode = rows.length ? 1 : 0;
}

main().catch((e) => { console.error(e); process.exit(2); });
