// 화면 점검 (2026-11-16) — 실행: npm run check:screen   (빌드를 다시 하지 않으려면: npm run check:screen -- --skip-build)
//
// 왜 만들었나: 「주소에 건 붙이기」를 PC 로만 시험하고 배포했다가 휴대폰에서 닫은 상세가 다시 열렸다(2026-11-15).
//             npm run check(계산·흐름 점검)는 화면을 띄우지 않아 이런 문제를 못 잡는다.
//
// 하는 일: TMS 를 가짜 수파베이스(tests/screen/fake-supabase.mjs)에 붙여 따로 빌드(.next-check)하고,
//          실제 크롬으로 PC 폭 · 휴대폰 폭에서 열어 본다. 운영 자료 · 알림톡 · 택배 · 아임웹에는 닿지 않는다.
//
// 보는 것
//   PC     ① 화면마다 브라우저 탭 이름  ② 빠른 찾기(Ctrl+K)가 Esc 로 닫히고 초점이 밖으로 안 나감  ③ 계약서 유의사항 문구
//          · 카드 모양 목록의 방향키 · 숫자 칸 쉼표 표시
//   휴대폰 ④ 상세를 열고 닫으면 다시 열리지 않음(Esc · 뒤로 가기)  ⑤ 화면이 옆으로 넘치지 않음  ⑥ 화면이 깨지지 않음
import { spawn, spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import puppeteer from 'puppeteer-core';
import { startFakeSupabase, fakeSessionCookie } from './fake-supabase.mjs';

const APP_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const APP_PORT = 3123;
const DB_PORT = 3124;
const BASE = `http://localhost:${APP_PORT}`;
const DIST = '.next-check';
const SKIP_BUILD = process.argv.includes('--skip-build');

const CHROME = process.env.CHROME_PATH || [
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  '/usr/bin/google-chrome',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
].find((p) => fs.existsSync(p));

// 가짜 자료 — 실제 고객이 아니다
const FIXTURES = {
  tables: {
    customers: [
      { id: 'c-check-1', name: '점검고객가', phone: '010-0000-0001', phone_normalized: '01000000001', customer_type: 'B2C', company_name: '점검매장', postcode: '00001', address_road: '점검시 점검로 1', address_detail: '101호', tags: [], memo: null, created_at: '2026-11-01T00:00:00Z', updated_at: '2026-11-01T00:00:00Z', total_spent: 0, purchase_count: 0 },
      { id: 'c-check-2', name: '점검고객나', phone: '010-0000-0002', phone_normalized: '01000000002', customer_type: 'B2C', tags: ['주의'], memo: '[주의 2026-11-30] 점검 사유', // 2026-12-04 주의 고객 점검용
 created_at: '2026-11-02T00:00:00Z', updated_at: '2026-11-02T00:00:00Z', total_spent: 0, purchase_count: 0 },
      { id: 'c-check-3', name: '점검거래처', phone: '010-0000-0003', phone_normalized: '01000000003', customer_type: 'dealer', is_supplier: true, company_name: null, tags: [], memo: null, default_repair_price: 10000, created_at: '2026-11-03T00:00:00Z', updated_at: '2026-11-03T00:00:00Z', total_spent: 0, purchase_count: 0 },
      { id: 'c-check-4', name: '단가없는상사', phone: '010-0000-0004', phone_normalized: '01000000004', customer_type: 'dealer', company_name: null, tags: [], memo: null, default_repair_price: null, created_at: '2026-11-04T00:00:00Z', updated_at: '2026-11-04T00:00:00Z', total_spent: 0, purchase_count: 0 },
    ],
    // 고객 미리 보기 점검용 (2026-11-21) — 계약서 1건 · 복원수리 1건 · 메모 1건이 점검고객가에 붙어 있다
    contracts: [
      { id: 'ct-check-1', contract_number: 'CT-CHECK-001', customer_id: 'c-check-1', customer_name: '점검고객가', customer_phone: '010-0000-0001', status: 'signed', payment_method: 'card', final_amount: 500000, total_amount: 500000, created_at: '2026-11-05T00:00:00Z', updated_at: '2026-11-05T00:00:00Z' },
      // 2026-11-22 고객 서명 링크 · 각인 문구 대기 점검용
      { id: 'ct-check-2', contract_number: 'CT-CHECK-002', customer_id: null, customer_name: '링크고객', customer_phone: '010-0000-0002', status: 'draft', payment_method: 'transfer', final_amount: 300000, total_amount: 300000, discount_amount: 0, installment_months: 0, deposit_amount: 0, balance_amount: 0, signature_data: null, offline_sale_id: null, sign_token: '11111111-2222-4333-8444-555555555555', sign_link_at: '2026-11-22T01:00:00Z', engraving: true, engraving_status: 'pending', engraving_text: null, created_at: '2026-11-22T00:00:00Z', updated_at: '2026-11-22T00:00:00Z' },
    ],
    repairs: [
      { id: 'r-check-1', as_id: 'AS-CHECK-0001', customer_id: 'c-check-1', name: '점검고객가', phone: '01000000001', status: 'delivered', proceed_type: '직접발송', total_amount: 70000, qty_mamoru: 1, qty_other: 0, created_at: '2026-11-06T00:00:00Z', updated_at: '2026-11-06T00:00:00Z' },
      // 전체 출고 준비표 점검용 (2026-12-05) — 작업중 · 직접방문 건도 「수리할 것」 묶음에 나온다
      { id: 'r-check-3', as_id: 'AS-CHECK-0003', customer_id: null, name: '점검방문', phone: '01000000302', status: 'repairing', proceed_type: '직접방문', invoice_number: null, shipped_at: null, total_amount: 30000, qty_mamoru: 1, qty_other: 0, received_at: '2026-11-20T00:00:00Z', created_at: '2026-11-20T00:00:00Z', updated_at: '2026-11-20T00:00:00Z' },
      { id: 'r-check-2', as_id: 'AS-CHECK-0002', sale_id: 's-check-1', customer_id: null, name: '점검판매', phone: '01000000301', status: 'ready_to_ship', proceed_type: '출장수거', invoice_number: null, shipped_at: null, total_amount: 20000, qty_mamoru: 2, qty_other: 0, content_candidate: true, content_symptom: '날 끝 이빨 빠짐', content_before_shot: true, content_after_shot: false, content_consent: null, received_at: '2026-11-21T00:00:00Z', created_at: '2026-11-21T00:00:00Z', updated_at: '2026-11-21T00:00:00Z' },
    ],
    // 출장 주소 점검용 (2026-11-22) — 점검고객가(저장 주소 '점검시 점검로 1')가 다른 주소로 출장 요청
    consultations: [
      { id: 'k-check-1', unique_id: 'u-check-1', name: '점검고객가', phone: '01000000001', phone_normalized: '01000000001', consultation_type: 'field_request', status: 'pending_admin', customer_id: 'c-check-1', address_road: '점검시 다른로 9', address_detail: '9층', postcode: '00009', latitude: null, longitude: null, gas_raw: { days: '월' }, visit_date: null, visit_time: null, memo: null, admin_note: null, created_at: '2026-11-21T00:00:00Z', updated_at: '2026-11-21T00:00:00Z' },
    ],
    consultation_history: [],
    // 함께 맡은 가위 점검용 (2026-11-22) — 판매 1건에 작업완료 수리 1건이 연결돼 있다(repairs.sale_id)
    // 판매 입력 「최근 구매」 점검용 (2026-11-27) — 점검고객가가 점검가위 나를 산 판매 1건
    offline_sale_items: [
      { id: 'si-check-2', sale_id: 's-check-2', product_id: 'p-check-2', product_name: '점검가위 나', sku: 'CHK-002', awaiting_qty: 1, quantity: 1, unit_price: 980000, total_price: 980000, category: 'SCI', supply_amount: 890909, vat_amount: 89091 },
    ],
    offline_sales: [
      { id: 's-check-2', review_promised_at: '2026-11-10T08:00:00Z', review_promised_type: 'purchase', review_requested_at: '2026-11-10T08:21:51Z', sale_number: 'OS-CHECK-002', customer_id: 'c-check-1', customer_name: '점검고객가', customer_phone: '010-0000-0001', customer_type: 'B2C', sale_date: '2026-11-10', total_amount: 980000, discount_amount: 0, paid_amount: 980000, payment_method: 'card', payment_status: 'paid', delivery_method: 'pickup', invoice_number: null, shipped_at: '2026-11-10T00:00:00Z', delivered_at: '2026-11-10T00:00:00Z', cancelled_at: null, returned_at: null, memo: null, created_at: '2026-11-10T00:00:00Z', updated_at: '2026-11-10T00:00:00Z' },
      { id: 's-check-1', sale_number: 'OS-CHECK-001', customer_id: null, customer_name: '점검판매', customer_phone: '01000000301', customer_type: 'B2C', sale_date: new Date(Date.now() + 9 * 3600 * 1000).toISOString().slice(0, 10), total_amount: 150000, discount_amount: 0, paid_amount: 150000, payment_method: 'card', payment_status: 'paid', delivery_method: 'pickup', invoice_number: null, shipped_at: null, delivered_at: null, cancelled_at: null, returned_at: null, memo: null, created_at: new Date().toISOString(), updated_at: new Date().toISOString() },
    ],
    // 목록 기능 점검용 (2026-11-21) — 주문 3건(메모 바로 고치기 · Shift 범위 선택) · 반품 1건(5초 되돌리기)
    orders: [1, 2, 3].map((n) => ({ id: `o-check-${n}`, imweb_order_no: `2026000000000${n}`, orderer_name: `점검주문${n}`, orderer_phone: `0100000010${n}`, recipient_name: `점검주문${n}`, status: 'pay_done', paid_amount: 100000 * n, paid_at: '2026-11-20T00:00:00Z', ordered_at: `2026-11-2${n}T00:00:00Z`, invoice_number: null, admin_note: null, customer_id: null, created_at: `2026-11-2${n}T00:00:00Z` })),
    // 발주 배송비 점검용 (2026-12-01) — 클리퍼 2개 100,000 + 배송비 4,000 = 104,000
    purchase_orders: [
      { id: 'po-check-1', po_number: 'PO-CHECK-001', supplier_id: null, supplier_name: '점검매입', order_date: '2026-12-01', status: 'ordered', total_amount: 104000, balance_amount: 104000, deposit_amount: 0, shipping_fee: 4000, supply_amount: 90909, vat_amount: 9091, vat_type: 'included', is_vat_included: true, currency: 'KRW', exchange_rate: 1, memo: null, created_at: '2026-12-01T00:00:00Z', updated_at: '2026-12-01T00:00:00Z' },
    ],
    purchase_order_items: [
      { id: 'poi-check-1', po_id: 'po-check-1', product_id: null, product_name: '점검클리퍼', sku: null, quantity: 2, unit_price: 50000, total_price: 100000, received_quantity: null },
    ],
    // 제품군 이름 바꾸기 점검용 (2026-12-01) — 제품 「점검가위 가」의 제품군 CHKG 로 묶인 후기 1건
    reviews: [
      { id: 'v-check-1', review_id: 'RV-CHECK-1', type: 'purchase', subtype: null, name: '점검후기', stars: 5, content: '점검용 후기', photo_urls: [], status: 'approved', product: '점검가위 가', product_group: 'CHKG', meta: {}, source: 'tms', is_best: false, created_at: '2026-11-20T00:00:00Z', updated_at: '2026-11-20T00:00:00Z' },
    ],
    returns: [
      { id: 'rt-check-1', return_number: 'RT-CHECK-001', name: '점검반품', phone: '01000000201', status: 'requested', return_type: 'refund', product_name: '점검가위 가', serial_number: null, customer_id: null, source: 'sale', pickup_method: null, created_at: '2026-11-20T00:00:00Z', updated_at: '2026-11-20T00:00:00Z' },
    ],
    customer_notes: [
      { id: 'n-check-1', customer_id: 'c-check-1', body: '점검 메모 한 줄', category: null, created_at: '2026-11-07T00:00:00Z', deleted_at: null },
    ],
    products: [
      { id: 'p-check-1', name: '점검가위 가', sku: 'CHK-001', category: 'SCI', product_group: 'CHKG', price: 1250000, price_purchase: 400000, stock_quantity: 3, is_active: true, zone_raw: 3, zone_ready: 0, zone_display: 0, created_at: '2026-11-01T00:00:00Z', updated_at: '2026-11-01T00:00:00Z' },
      // 입고 대기 점검용 (2026-12-01) — 재고 0인 제품(발주 후 입고 전)
      { id: 'p-check-zero', name: '점검입고대기', sku: 'CHK-ZERO', category: 'SU', product_group: null, price: 190000, price_purchase: 125000, stock_quantity: 0, raw_stock: 0, is_active: true, zone_raw: 0, zone_ready: 0, zone_display: 0, created_at: '2026-10-01T00:00:00Z', updated_at: '2026-10-01T00:00:00Z' },
      { id: 'p-check-2', name: '점검가위 나', sku: 'CHK-002', category: 'SCI', product_group: null, price: 980000, price_purchase: 300000, stock_quantity: 5, is_active: true, zone_raw: 5, zone_ready: 0, zone_display: 0, created_at: '2026-11-02T00:00:00Z', updated_at: '2026-11-02T00:00:00Z' },
    ],
  },
  rpc: {},
};

// [주소, 탭 이름] — 탭 이름은 「이름 · TMS」 또는 「이름 (건수) · TMS」
const PAGES = [
  ['/dashboard', '대시보드'], ['/sales', '판매 관리'], ['/orders', '주문관리'], ['/repairs', '복원수리'],
  ['/consultations', '상담관리'], ['/customers', '고객 관리'], ['/products', '제품 관리'], ['/inventory', '재고'],
  ['/purchasing', '매입관리'], ['/suppliers', 'B2B 거래처'], ['/reviews', '리뷰관리'],
  ['/expenses', '경비 관리'], ['/cashflow', '입출금 관리'], ['/returns', '반품 · 교환'], ['/contracts', '전자 계약서'],
  ['/settings', '설정'],
];
// 메뉴를 눌러 옮겨 다닐 때(새로 고침 없이)도 이름이 남는지 볼 화면
const CLICK_THROUGH = ['/customers', '/products', '/reviews', '/suppliers', '/purchasing', '/settings', '/sales'];

const results = [];
const ok = (name) => { results.push({ name, pass: true }); console.log(`  통과  ${name}`); };
const fail = (name, why) => { results.push({ name, pass: false, why }); console.log(`  실패  ${name} — ${why}`); };
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function killTree(child) {
  if (!child || child.killed) return;
  if (process.platform === 'win32') spawnSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
  else child.kill('SIGTERM');
}

async function waitForApp(timeoutMs) {
  const until = Date.now() + timeoutMs;
  while (Date.now() < until) {
    try { const r = await fetch(`${BASE}/login`, { redirect: 'manual' }); if (r.status < 500) return true; } catch { /* 아직 안 떴다 */ }
    await sleep(500);
  }
  return false;
}

const titleOk = (title, name) => title === `${name} · TMS` || (title.startsWith(`${name} (`) && title.endsWith(' · TMS'));

async function newPage(browser, { mobile }) {
  const page = await browser.newPage();
  if (mobile) {
    await page.setViewport({ width: 390, height: 844, isMobile: true, hasTouch: true, deviceScaleFactor: 2 });
    await page.setUserAgent('Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1');
  } else {
    await page.setViewport({ width: 1440, height: 900 });
  }
  await page.setCookie({ name: 'sb-127-auth-token', value: fakeSessionCookie(), url: BASE });
  const errors = [];
  page.on('pageerror', (e) => errors.push(String(e.message || e).slice(0, 200)));
  return { page, errors };
}

const open = (page, url) => page.goto(BASE + url, { waitUntil: 'networkidle2', timeout: 60000 });
const broken = (page) => page.evaluate(() => /문제가 생겼습니다|Application error/.test(document.body.innerText));

async function pcChecks(browser) {
  console.log('\n[PC 1440]');
  const { page, errors } = await newPage(browser, { mobile: false });

  // ① 탭 이름 — 주소로 바로 열었을 때 (전엔 건수가 없는 화면 15곳이 「MAMORU TMS」로 돌아갔다)
  const wrong = [];
  for (const [url, name] of PAGES) {
    await open(page, url);
    if (!page.url().includes(url)) { wrong.push(`${url}: 다른 곳으로 넘어감(${new URL(page.url()).pathname})`); continue; }
    await sleep(700);
    const t = await page.title();
    if (!titleOk(t, name)) wrong.push(`${url}: 「${t}」`);
    if (await broken(page)) wrong.push(`${url}: 화면이 깨짐`);
  }
  if (wrong.length) fail('탭 이름 — 주소로 열었을 때', wrong.join(' / ')); else ok(`탭 이름 — 주소로 열었을 때 (${PAGES.length}개 화면)`);

  // ① 탭 이름 — 왼쪽 메뉴를 눌러 옮겨 다닐 때
  await open(page, '/dashboard');
  const wrong2 = [];
  for (const url of CLICK_THROUGH) {
    const name = PAGES.find((p) => p[0] === url)[1];
    const clicked = await page.evaluate((href) => {
      const a = Array.from(document.querySelectorAll(`a[href="${href}"]`)).find((el) => el.getClientRects().length > 0);
      if (!a) return false;
      a.click();
      return true;
    }, url);
    if (!clicked) { wrong2.push(`${url}: 메뉴에서 못 찾음`); continue; }
    try { await page.waitForFunction((u) => location.pathname === u, { timeout: 30000 }, url); } catch { wrong2.push(`${url}: 이동 안 됨`); continue; }
    await sleep(2500); // 이동 뒤 한참 있다가도 이름이 그대로인지
    const t = await page.title();
    if (!titleOk(t, name)) wrong2.push(`${url}: 「${t}」`);
  }
  if (wrong2.length) fail('탭 이름 — 메뉴를 눌러 옮길 때', wrong2.join(' / ')); else ok(`탭 이름 — 메뉴를 눌러 옮길 때 (${CLICK_THROUGH.length}개 화면)`);

  // ② 빠른 찾기 — 초점이 어디에 있든 Esc 한 번, Tab 을 눌러도 밖으로 안 나감
  await open(page, '/customers');
  const hasDialog = () => page.evaluate(() => !!document.querySelector('[role=dialog][aria-label="빠른 찾기"]'));
  await page.keyboard.down('Control'); await page.keyboard.press('KeyK'); await page.keyboard.up('Control');
  await sleep(300);
  if (!(await hasDialog())) fail('빠른 찾기 — Ctrl+K 로 열림', '창이 안 열림');
  else {
    for (let i = 0; i < 4; i++) await page.keyboard.press('Tab');
    const inside = await page.evaluate(() => !!document.activeElement?.closest('[role=dialog][aria-label="빠른 찾기"]'));
    if (inside) ok('빠른 찾기 — Tab 을 눌러도 초점이 창 안에 있음'); else fail('빠른 찾기 — 초점 가두기', '초점이 뒤쪽 화면으로 나감');
    await page.evaluate(() => { const el = document.activeElement; if (el instanceof HTMLElement) el.blur(); });
    await sleep(100);
    await page.keyboard.press('Escape');
    await sleep(300);
    if (await hasDialog()) fail('빠른 찾기 — 초점이 없어도 Esc 로 닫힘', '창이 남아 있음'); else ok('빠른 찾기 — 초점이 없어도 Esc 한 번으로 닫힘');
    // 찾는 글자를 넣은 뒤에도 묻지 않고 닫혀야 한다
    await page.keyboard.down('Control'); await page.keyboard.press('KeyK'); await page.keyboard.up('Control');
    await sleep(300);
    await page.keyboard.type('zz');
    await page.keyboard.press('Escape');
    await sleep(300);
    const left = await page.evaluate(() => ({ dialog: !!document.querySelector('[role=dialog][aria-label="빠른 찾기"]'), ask: /버릴까요/.test(document.body.innerText) }));
    if (left.dialog || left.ask) fail('빠른 찾기 — 글자를 넣은 뒤 Esc', left.ask ? '"버릴까요?"를 물음' : '창이 남아 있음'); else ok('빠른 찾기 — 글자를 넣은 뒤에도 Esc 한 번으로 닫힘');
  }

  // 고객 「총구매」·「거래 합계」 (2026-11-30) — 전엔 total_spent 칸을 아무도 안 채워 모두 「—」, 상세는 판매만 셌다
  await open(page, '/customers');
  try { await page.waitForFunction(() => /점검고객가/.test(document.body.innerText), { timeout: 15000 }); } catch { /* 아래에서 실패로 */ }
  const spent = await page.evaluate(() => {
    const el = Array.from(document.querySelectorAll('span, p')).find((e) => e.textContent?.trim() === '점검고객가');
    const row = el?.closest('tr, [role=row], [data-row], button, a, li') || el?.parentElement?.parentElement?.parentElement;
    return row ? row.textContent || '' : null;
  });
  if (spent === null) fail('고객 목록 — 총구매', '점검고객가 줄을 못 찾음');
  else if (!/\d{1,3}(,\d{3})+/.test(spent)) fail('고객 목록 — 총구매', `금액이 안 보임: ${spent.slice(0, 80)}`);
  else ok('고객 목록 — 총구매에 거래 합계가 보임');
  await page.evaluate(() => { const el = Array.from(document.querySelectorAll('span, p')).find((e) => e.textContent?.trim() === '점검고객가'); (el?.closest('tr, [role=row], button, a, li') || el)?.dispatchEvent(new MouseEvent('click', { bubbles: true })); });
  let tradeCard = false;
  try { await page.waitForFunction(() => /거래 합계/.test(document.body.innerText) && /복원수리 1/.test(document.body.innerText), { timeout: 10000 }); tradeCard = true; } catch { /* 아래 실패 */ }
  if (tradeCard) ok('고객 상세 — 「거래 합계」와 판매·복원수리 건수가 보임'); else fail('고객 상세 — 거래 합계', '「거래 합계」 또는 「복원수리 1」이 안 보임');

  // ③ 계약서 유의사항 — 두 화면이 같은 문구
  const need = ['받으신 날부터 5일 이내에는 교환·반품이 가능합니다', '문구 각인이 진행된 제품', '5일이 지난 뒤에는 교환·환불이 어렵습니다'];
  for (const url of ['/contracts/new', '/contract']) {
    await open(page, url);
    const text = await page.evaluate(() => document.body.innerText);
    const miss = need.filter((n) => !text.includes(n));
    const old = /어떠한 명분이든/.test(text);
    if (miss.length || old) fail(`계약서 유의사항 ${url}`, old ? '옛 문구가 남아 있음' : `빠진 문장: ${miss.join(' / ')}`); else ok(`계약서 유의사항 ${url}`);
  }

  // 계약서 — 링크로 보내기 · 이니셜 각인 · 제품 재고 (2026-11-22)
  await open(page, '/contracts/new');
  {
    const bad = [];
    const vis = (sel) => page.evaluate((s) => { const e = document.querySelector(s); return !!e && e.getClientRects().length > 0; }, sel);
    if (await vis('[data-engraving-notice]')) bad.push('각인을 체크하지 않았는데 안내가 보임');
    await page.click('[data-engraving-check]');
    await sleep(200);
    if (!(await vis('[data-engraving-notice]'))) bad.push('각인을 체크해도 안내가 안 보임');
    await page.click('[data-sign-mode] [data-mode="link"]');
    await sleep(200);
    if (!(await vis('[data-link-customer]'))) bad.push('링크 모드에서 고객 이름 칸이 없음');
    const sigShown = await page.evaluate(() => Array.from(document.querySelectorAll('main p')).some((p) => p.textContent === '구매자 서명' && p.getClientRects().length > 0));
    if (sigShown) bad.push('링크 모드인데 구매자 서명 칸이 보임');
    const label = await page.$eval('[data-contract-save]', (b) => b.textContent || '');
    if (!/서명 링크 만들기/.test(label)) bad.push(`저장 버튼 글자가 「${label}」`);
    // 제품 고르는 창에 재고
    await page.evaluate(() => Array.from(document.querySelectorAll('main button')).find((b) => (b.textContent || '').trim() === '탭하여 선택')?.click());
    try {
      await page.waitForSelector('[data-stock]', { timeout: 4000 });
      const t = await page.evaluate(() => Array.from(document.querySelectorAll('[data-stock]')).map((b) => b.textContent || '').join(' | '));
      if (!/새 제품 3개/.test(t)) bad.push(`재고가 안 보임: ${t.slice(0, 80)}`);
    } catch { bad.push('제품 고르는 창이 안 열림'); }
    await page.keyboard.press('Escape');
    if (bad.length) fail('계약서 — 링크로 보내기 · 각인 · 재고', bad.join(' / ')); else ok('계약서 — 링크 모드(서명 칸 숨김) · 각인 체크 때만 안내 · 제품 창에 재고');
  }
  // 계약서 — 글자는 입력 칸 · 최종 서명 한 번(화면 전체 서명판) · 뗀 뒤 선이 이어지지 않음 (2026-11-23 t-261123-sign-ux)
  await open(page, '/contracts/new');
  {
    const bad = [];
    await page.waitForSelector('[data-customer-fields] #ct-phone', { timeout: 8000 }).catch(() => {});
    if (!(await page.$('[data-customer-fields] #ct-phone'))) bad.push('성함·연락처·주소 입력 칸이 없음');
    if (await page.evaluate(() => document.querySelectorAll('main canvas').length)) bad.push('손글씨 칸(canvas)이 아직 화면에 있음');
    await page.click('#ct-phone');
    await page.keyboard.type('01012345678');
    const phone = await page.$eval('#ct-phone', (e) => e.value);
    if (phone !== '010-1234-5678') bad.push(`연락처 자동 하이픈이 「${phone}」`);
    if (!(await page.$eval('[data-sign-pad="buyer"] [data-sign-open]', (b) => b.disabled))) bad.push('확인 체크 전인데 [서명하기]가 눌림');
    await page.click('[data-confirm-check]');
    await sleep(150);
    await page.click('[data-sign-pad="buyer"] [data-sign-open]');
    try {
      await page.waitForSelector('[data-sign-overlay] canvas', { timeout: 3000 });
      const box = await (await page.$('[data-sign-overlay] canvas')).boundingBox();
      if (box.width < 300 || box.height < 300) bad.push(`서명판이 화면 전체가 아님 (${Math.round(box.width)}×${Math.round(box.height)})`);
      await page.mouse.move(box.x + 30, box.y + 150); await page.mouse.down();
      for (let i = 0; i < 15; i++) await page.mouse.move(box.x + 30 + i * 10, box.y + 150 + Math.sin(i) * 25);
      await page.mouse.up();
      await page.mouse.move(box.x + box.width - 4, box.y + 150);
      const edge = await page.evaluate(() => { const c = document.querySelector('[data-sign-overlay] canvas'); const d = c.getContext('2d').getImageData(c.width - 16, 0, 16, c.height).data; let n = 0; for (let i = 3; i < d.length; i += 4) if (d[i]) n++; return n; });
      if (edge) bad.push('손을 뗀 뒤 선이 칸 끝까지 이어짐');
      await page.click('[data-sign-done]');
      await sleep(200);
      if (await page.$('[data-sign-overlay]')) bad.push('[완료] 뒤에도 서명판이 남음');
      if (!(await page.$('[data-sign-pad="buyer"] [data-sign-preview] img'))) bad.push('완료한 서명이 작은 그림으로 안 보임');
    } catch { bad.push('[서명하기]를 눌러도 서명판이 안 열림'); }
    if (bad.length) fail('계약서 — 입력 칸 · 최종 서명 한 번', bad.join(' / ')); else ok('계약서 — 성함·연락처·주소는 입력 칸, 확인 체크 뒤 화면 전체 서명판, 뗀 뒤 선 안 이어짐');
  }
  page.once('dialog', (d) => { d.accept().catch(() => {}); }); // 서명한 채로 떠나면 「저장하지 않은 내용」을 묻는다 — 떠나기
  await open(page, '/contracts/ct-check-2');
  {
    const bad = [];
    try { await page.waitForSelector('[data-sign-link-card]', { timeout: 8000 }); } catch { bad.push('「고객 서명 링크」 칸이 없음'); }
    const t = await page.evaluate(() => document.querySelector('main')?.textContent || '');
    if (!/page_sign\.html\?t=11111111/.test(t)) bad.push('링크 주소가 안 보임');
    if (!/문구 기다리는 중/.test(t)) bad.push('각인 「문구 기다리는 중」이 안 보임');
    if (bad.length) fail('계약서 상세 — 서명 링크 · 각인', bad.join(' / ')); else ok('계약서 상세 — 서명 링크 주소 · 각인 문구 대기');
  }

  // ④-PC 카드 모양 목록에서도 ↓ 로 줄을 고른다 (제품)
  await open(page, '/products');
  await sleep(500);
  const rowCount = await page.evaluate(() => document.querySelectorAll('[data-list-row]').length);
  if (rowCount < 2) fail('제품 목록 — 방향키', `줄 표시가 ${rowCount}개뿐`);
  else {
    await page.evaluate(() => { const el = document.activeElement; if (el instanceof HTMLElement) el.blur(); });
    await page.keyboard.press('ArrowDown');
    await sleep(400);
    await page.keyboard.press('ArrowDown');
    await sleep(400);
    const sel = await page.evaluate(() => {
      const rows = Array.from(document.querySelectorAll('[data-list-row]'));
      return { idx: rows.findIndex((r) => r.getAttribute('data-selected') === 'true'), id: new URLSearchParams(location.search).get('id') };
    });
    if (sel.idx !== 1 || !sel.id) fail('제품 목록 — ↓ 두 번이면 둘째 줄', `고른 줄 ${sel.idx}, 주소 id=${sel.id}`); else ok('제품 목록(카드 모양) — ↓ 로 줄 이동');
  }

  // 제품군 바꾸기 — 묶인 후기가 있으면 저장 전에 「후기도 옮길까요?」, 둘 다 닫으면 저장 안 함 (2026-12-01)
  await open(page, '/products?id=p-check-1');
  {
    const bad = [];
    let patched = 0;
    const onReq = (r) => { if (/\/api\/products\/(p-check-1|group)/.test(r.url()) && r.method() !== 'GET') patched++; };
    page.on('request', onReq);
    await sleep(800);
    const edited = await page.evaluate(() => { const b = Array.from(document.querySelectorAll('button')).find((e) => (e.textContent || '').trim() === '수정'); if (!b) return false; b.click(); return true; });
    if (!edited) bad.push('[수정] 버튼을 못 찾음');
    else {
      await sleep(500);
      const typed = await page.evaluate(() => {
        const el = document.querySelector('input[data-product-group]');
        if (!el) return false;
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, '피오나점검');
        el.dispatchEvent(new Event('input', { bubbles: true }));
        return true;
      });
      if (!typed) bad.push('제품군 칸을 못 찾음');
      else {
        await sleep(200);
        await page.evaluate(() => Array.from(document.querySelectorAll('button')).find((e) => (e.textContent || '').trim() === '저장')?.click());
        const bodyHas = (re) => page.waitForFunction((src) => new RegExp(src).test(document.body.textContent || ''), { timeout: 5000 }, re).then(() => true).catch(() => false);
        if (!(await bodyHas('후기 1개도 「피오나점검」로 옮길까요'))) bad.push('「후기 1개도 옮길까요?」 창이 안 뜸');
        else {
          const clickClose = () => page.evaluate(() => { const b = Array.from(document.querySelectorAll('button')).filter((e) => (e.textContent || '').trim() === '닫기').pop(); b?.click(); return !!b; });
          await clickClose();
          if (!(await bodyHas('제품만 「피오나점검」로 바꿀까요'))) bad.push('「제품만 바꿀까요?」 창이 안 뜸');
          else { await clickClose(); await sleep(600); if (patched > 0) bad.push(`둘 다 닫았는데 저장 요청 ${patched}건이 나감`); }
        }
      }
    }
    page.off('request', onReq);
    if (bad.length) fail('제품군 바꾸기 — 후기 옮기기 묻기', bad.join(' / ')); else ok('제품군 바꾸기 — 묶인 후기가 있으면 「후기도 옮길까요?」, 닫으면 저장 안 함');
  }

  // 매입처로도 쓰는 딜러 — 제품 등록의 매입처 칸에 「납품처」 표시와 함께 나오고, 그냥 딜러는 안 나온다 (2026-12-01)
  await open(page, '/products/new');
  {
    const bad = [];
    await sleep(500);
    const opened = await page.evaluate(() => {
      const box = document.querySelector('[data-supplier-select]');
      if (!box) return false; box.click(); return true;
    });
    if (!opened) bad.push('매입처 칸을 못 찾음');
    else {
      await sleep(800);
      const items = await page.evaluate(() => Array.from(document.querySelectorAll('[data-supplier-select] ~ div .overflow-y-auto button')).map((b) => (b.textContent || '').trim()));
      if (!items.some((t) => t.includes('점검거래처') && t.includes('납품처'))) bad.push(`「점검거래처 · 납품처」가 목록에 없음: ${items.join(' | ')}`);
      if (items.some((t) => t.includes('단가없는상사'))) bad.push('매입처로 안 쓰는 딜러까지 나옴');
    }
    if (bad.length) fail('매입처로도 쓰는 거래처 — 매입처 칸', bad.join(' / ')); else ok('매입처로도 쓰는 거래처 — 제품 등록 매입처 칸에 「납품처」 표시와 함께 나옴');
  }

  // 발주 배송비 — 상세에 「배송비 (별도) 4,000원」 줄과 배송비 포함 총액 104,000원 (2026-12-01)
  await open(page, '/purchasing');
  {
    const bad = [];
    await sleep(600);
    const row = await page.evaluateHandle(() => { const all = Array.from(document.querySelectorAll('main *')).filter((e) => (e.textContent || '').includes('점검매입')); return all.find((e) => !Array.from(e.children).some((c) => (c.textContent || '').includes('점검매입'))); });
    if (!row.asElement()) bad.push('발주 줄을 못 찾음');
    else {
      await row.asElement().click();
      try {
        await page.waitForSelector('[data-po-shipping]', { timeout: 6000 });
        const t = await page.$eval('[data-po-shipping]', (e) => e.textContent || '');
        if (!/배송비/.test(t) || !/4,000/.test(t)) bad.push(`배송비 줄 내용이 다름: ${t}`);
        const body = await page.evaluate(() => document.body.textContent || '');
        if (!/104,000/.test(body)) bad.push('배송비 포함 총액 104,000원이 안 보임');
        if (!/90,909/.test(body)) bad.push('공급가액이 품목 기준(90,909)이 아님');
      } catch { bad.push('상세에 배송비 줄이 안 보임'); }
    }
    if (bad.length) fail('발주 배송비 — 상세 표시', bad.join(' / ')); else ok('발주 배송비 — 상세에 배송비 줄 · 배송비 포함 총액 · 공급가액은 품목 기준');
  }

  // 입고 대기 (2026-12-01) — ① 판매 목록 칩 ② 상세의 「입고 대기 1개」 · [재고에서 빼기] ③ 재고 0 제품을 담고 등록하면 먼저 묻고, 닫으면 저장 안 함
  await open(page, '/sales');
  {
    const bad = [];
    await sleep(800);
    const chip = await page.evaluate(() => Array.from(document.querySelectorAll('[data-awaiting-chip]')).map((e) => e.textContent || ''));
    if (!chip.some((t) => /입고 대기 1/.test(t))) bad.push(`목록에 「입고 대기 1」 칩이 없음(${chip.join('|')})`);
    const row = await page.evaluateHandle(() => { const all = Array.from(document.querySelectorAll('main *')).filter((e) => (e.textContent || '').includes('점검고객가')); return all.find((e) => !Array.from(e.children).some((c) => (c.textContent || '').includes('점검고객가'))); });
    if (!row.asElement()) bad.push('판매 줄을 못 찾음');
    else {
      await row.asElement().click();
      try {
        await page.waitForSelector('[data-awaiting-item]', { timeout: 6000 });
        if (!(await page.$('[data-fulfill-awaiting]'))) bad.push('[재고에서 빼기]가 없음');
      } catch { bad.push('상세에 「입고 대기 1개」가 안 보임'); }
    }
    if (bad.length) fail('입고 대기 — 목록 칩 · 상세 표시', bad.join(' / ')); else ok('입고 대기 — 판매 목록 칩 · 상세 「입고 대기 1개」 · [재고에서 빼기]');
  }
  {
    const bad = [];
    const acceptLeave = (d) => { d.accept().catch(() => {}); };
    page.on('dialog', acceptLeave);
    let wrote = 0;
    const onReq = (r) => { if (r.method() === 'POST' && /\/api\/sales(\?|$)/.test(r.url())) wrote++; };
    page.on('request', onReq);
    await open(page, '/sales/new');
    await sleep(700);
    const CUSTIN = 'input[placeholder="고객명 또는 전화번호 검색..."]';
    if (await page.$(CUSTIN)) {
      await page.click(CUSTIN); await page.keyboard.type('점검고객');
      try { await page.waitForFunction(() => Array.from(document.querySelectorAll('button')).some((b) => /점검고객가/.test(b.textContent || '')), { timeout: 8000 }); } catch { /* 아래 */ }
      await page.evaluate(() => Array.from(document.querySelectorAll('button')).find((b) => /점검고객가/.test(b.textContent || ''))?.click());
      await sleep(400);
    }
    const PS = 'input[placeholder="제품 이름 · SKU 검색 또는 바코드 스캔"]';
    if (!(await page.$(PS))) bad.push('제품 검색 칸을 못 찾음');
    else {
      await page.click(PS); await page.keyboard.type('점검입고대기'); await sleep(400); await page.keyboard.press('Enter');
      try { await page.waitForFunction(() => /점검입고대기/.test(document.getElementById('mm-cart')?.textContent || ''), { timeout: 5000 }); }
      catch { bad.push('장바구니에 안 담김'); }
      await page.evaluate(() => Array.from(document.querySelectorAll('button')).find((b) => /^판매 등록/.test((b.textContent || '').trim()))?.click());
      let asked = false;
      try { await page.waitForFunction(() => /재고가 모자랍니다/.test(document.body.textContent || '') && /입고 대기 1개/.test(document.body.textContent || ''), { timeout: 5000 }); asked = true; } catch { bad.push('「재고가 모자랍니다 — 입고 대기 1개」 창이 안 뜸'); }
      if (asked) {
        await page.evaluate(() => { const b = Array.from(document.querySelectorAll('button')).filter((e) => (e.textContent || '').trim() === '닫기').pop(); b?.click(); });
        await sleep(800);
        if (wrote > 0) bad.push(`닫았는데 판매 저장 요청 ${wrote}건이 나감`);
      }
    }
    page.off('request', onReq);
    await page.evaluate(() => { try { localStorage.removeItem('tms.draft.sale-new'); } catch { /* 무시 */ } });
    await open(page, '/dashboard');
    page.off('dialog', acceptLeave);
    if (bad.length) fail('입고 대기 — 판매 입력에서 먼저 묻기', bad.join(' / ')); else ok('입고 대기 — 재고 0 제품을 등록하면 「입고 대기로 등록할까요?」, 닫으면 저장 안 함');
  }

  // 금액 칸 — 치는 동안 칸 안에 쉼표가 찍히고 글자 · 음수는 안 들어간다 (제품 등록의 소매가)
  await open(page, '/products/new');
  const hasMoney = await page.evaluate(() => { const el = document.querySelector('input[inputmode=numeric]'); if (!el) return false; el.focus(); return true; });
  if (!hasMoney) fail('금액 칸 쉼표', '금액 칸을 못 찾음');
  else {
    await page.keyboard.type('-12a50000');
    await sleep(150);
    const v1 = await page.evaluate(() => document.activeElement.value);
    for (let i = 0; i < 3; i++) await page.keyboard.press('Backspace');
    await sleep(150);
    const v2 = await page.evaluate(() => document.activeElement.value);
    if (v1 !== '1,250,000' || v2 !== '1,250') fail('금액 칸 쉼표', `「${v1}」 → 지운 뒤 「${v2}」`); else ok('금액 칸 — 칸 안에 쉼표(1,250,000), 글자 · 음수는 안 들어감');
  }

  // 금액이 아닌 숫자 칸(수량 · 일수 등)에 큰 수를 치면 쉼표 붙은 값이 칸 위에 뜬다
  let numPage = null;
  for (const url of ['/products/new', '/settings?tab=repair', '/settings']) {
    await open(page, url);
    await sleep(300);
    if (await page.evaluate(() => { const el = Array.from(document.querySelectorAll('input[type=number]')).find((e) => e.getClientRects().length > 0 && !e.disabled); if (!el) return false; el.focus(); el.select(); return true; })) { numPage = url; break; }
  }
  if (!numPage) fail('숫자 칸 쉼표 표시', '숫자 칸을 못 찾음');
  else {
    await page.keyboard.type('12500');
    await sleep(200);
    const bubbles = () => page.evaluate(() => Array.from(document.querySelectorAll('body > div[aria-hidden=true]')).filter((d) => getComputedStyle(d).display !== 'none' && /^[\d,]+$/.test(d.textContent || '') && (d.textContent || '').includes(',')).map((d) => d.textContent));
    const shown = await bubbles();
    await page.evaluate(() => { const el = document.activeElement; if (el instanceof HTMLElement) el.blur(); });
    await sleep(100);
    const after = await bubbles();
    if (!shown.length) fail('숫자 칸 쉼표 표시', `${numPage}: 표시가 뜨지 않음`); else if (after.length) fail('숫자 칸 쉼표 표시', '칸을 떠나도 남아 있음'); else ok('숫자 칸(금액 아님) — 큰 수를 치면 칸 위에 쉼표 표시, 떠나면 사라짐');
  }

  // 수리내역서 버튼 (2026-12-05) — 글자 링크가 아니라 버튼, 누르면 작성 창이 열림
  await open(page, '/repairs?id=r-check-2');
  {
    const bad = [];
    try {
      await page.waitForSelector('[data-inspection-open]', { timeout: 8000 });
      const b = await page.$eval('[data-inspection-open]', (e) => { const r = e.getBoundingClientRect(); return { h: r.height, w: r.width, t: (e.textContent || '').trim() }; });
      if (!/^수리내역서 (작성|수정)/.test(b.t)) bad.push(`버튼 글이 「${b.t}」`);
      if (b.h < 36) bad.push(`PC 버튼 높이 ${b.h}px (36 이상이어야 함)`);
      if (b.w < 150) bad.push(`PC 버튼 폭 ${Math.round(b.w)}px (글자 링크처럼 좁음)`);
      await page.click('[data-inspection-open]');
      await page.waitForFunction(() => Array.from(document.querySelectorAll('h2,h3')).some((h) => (h.textContent || '').trim() === '수리내역서'), { timeout: 8000 });
      await page.keyboard.press('Escape');
      await sleep(400);
    } catch { bad.push('[수리내역서 작성] 버튼이 없거나 눌러도 작성 창이 안 뜸'); }
    if (bad.length) fail('복원수리 — 수리내역서 버튼', bad.join(' / ')); else ok('복원수리 — 수리내역서가 버튼으로 보이고 누르면 작성 창이 열림');
  }

  // 복원수리 콘텐츠 후보 (2026-11-26 작업실 19번) — 상세 카드 · 작업 후 촬영 확인 줄 · 머리줄 목록
  await open(page, '/repairs?id=r-check-2');
  try { await page.waitForFunction(() => /후보로 표시/.test(document.body.textContent || ''), { timeout: 8000 }); } catch { /* 아래 실패 */ }
  {
    const t = await page.evaluate(() => document.body.textContent || '');
    if (!/후보로 표시/.test(t)) fail('복원수리 — 콘텐츠 후보 카드', '상세에 카드가 없음');
    else if (!/작업 후 사진 찍었나요/.test(t)) fail('복원수리 — 작업 후 촬영 확인', '작업완료 후보 건에 확인 줄이 안 뜸');
    else if (/작업 전 사진 찍었나요/.test(t)) fail('복원수리 — 작업 전 촬영 확인', '이미 찍은 작업 전 확인이 또 뜸');
    else ok('복원수리 — 콘텐츠 후보 카드 + 작업 후 촬영 확인 줄(작업 전은 찍어서 안 뜸)');
    const btn = await page.$('button[title="콘텐츠 후보 목록"]');
    if (!btn) fail('복원수리 — 콘텐츠 후보 목록', '머리줄 버튼 없음');
    else {
      await btn.click();
      let listed = false;
      try { await page.waitForFunction(() => Array.from(document.querySelectorAll('dialog[open] td')).some((td) => /AS-CHECK-0002/.test(td.textContent || '')), { timeout: 8000 }); listed = true; } catch { /* 아래 실패 */ }
      if (listed) ok('복원수리 — 콘텐츠 후보 목록에 후보 건이 보임'); else fail('복원수리 — 콘텐츠 후보 목록', '목록에 후보 건이 없음');
      await page.keyboard.press('Escape');
    }
  }

  // 고객 검색 목록에 매장명 (2026-11-23 같은 이름 고객 구분)
  await open(page, '/sales/new');
  await sleep(500);
  const CUST = 'input[placeholder="고객명 또는 전화번호 검색..."]';
  if (!(await page.$(CUST))) fail('고객 검색 — 매장명 표시', '검색 칸을 못 찾음');
  else {
    await page.click(CUST);
    await page.keyboard.type('점검고객');
    let shown = false;
    try { await page.waitForFunction(() => Array.from(document.querySelectorAll('button')).some((b) => /점검고객가/.test(b.textContent || '') && /· 점검매장/.test(b.textContent || '')), { timeout: 8000 }); shown = true; } catch { /* 아래 실패 */ }
    if (shown) ok('고객 검색 — 이름 · 번호 옆에 매장명이 보임'); else fail('고객 검색 — 매장명 표시', '「· 점검매장」이 안 보임');
    await page.keyboard.press('Escape');
  }

  // 판매 입력 순서 (2026-11-27) — 고객이 먼저: 처음 커서는 고객 칸 · PC는 고객 칸이 제품보다 왼쪽 ·
  //   고객을 고르면 커서가 제품 검색 칸으로 가고, 그 고객이 산 제품이 「최근 구매」로 목록 맨 위 · 세로 모니터(1080)는 고객 → 제품 → 장바구니 → 결제
  {
    const bad = [];
    const acceptLeave = (d) => { d.accept().catch(() => {}); };
    page.on('dialog', acceptLeave);
    await open(page, '/sales/new');
    await sleep(700);
    const focusId = await page.evaluate(() => document.activeElement?.id || document.activeElement?.tagName || '');
    if (focusId !== 'sale-customer-input') bad.push(`처음 커서가 「${focusId}」`);
    const pos = await page.evaluate(() => {
      const c = document.getElementById('sale-customer-input')?.getBoundingClientRect();
      const p = document.getElementById('sale-products')?.getBoundingClientRect();
      return c && p ? { c: c.left, p: p.left } : null;
    });
    if (!pos) bad.push('고객 칸 · 제품 칸을 못 찾음');
    else if (!(pos.c < pos.p)) bad.push('PC에서 고객 칸이 제품보다 왼쪽이 아님');
    await page.click(CUST).catch(() => {});
    await page.keyboard.type('점검고객가');
    try {
      await page.waitForFunction(() => Array.from(document.querySelectorAll('button')).some((b) => /점검고객가/.test(b.textContent || '') && /· 점검매장/.test(b.textContent || '')), { timeout: 8000 });
      await page.evaluate(() => Array.from(document.querySelectorAll('button')).find((b) => /점검고객가/.test(b.textContent || '') && /· 점검매장/.test(b.textContent || ''))?.click());
      await sleep(300);
      const ph = await page.evaluate(() => document.activeElement?.getAttribute('placeholder') || '');
      if (!ph.startsWith('제품 이름')) bad.push(`고객을 고른 뒤 커서가 제품 검색이 아님(「${ph}」)`);
      try {
        await page.waitForFunction(() => {
          const first = document.querySelector('#sale-products tbody tr');
          return !!first && /점검가위 나/.test(first.textContent || '') && !!first.querySelector('[data-recent-buy]');
        }, { timeout: 8000 });
      } catch { bad.push('고객이 산 제품(점검가위 나)이 「최근 구매」로 맨 위에 안 보임'); }
    } catch { bad.push('고객을 고르지 못함'); }
    // 세로 모니터 폭 — 위에서부터 고객 → 제품 → 장바구니 → 결제
    await page.setViewport({ width: 1080, height: 1800 });
    await sleep(500);
    const order = await page.evaluate(() => {
      const top = (el) => el ? el.getBoundingClientRect().top + window.scrollY : null;
      const h3 = (t) => Array.from(document.querySelectorAll('main h3')).find((h) => (h.textContent || '').trim().startsWith(t));
      return { cust: top(h3('고객 정보')), prod: top(document.getElementById('sale-products')), cart: top(document.getElementById('mm-cart')), pay: top(h3('결제 정보')) };
    });
    if (Object.values(order).some((v) => v == null)) bad.push('세로 폭에서 칸을 못 찾음');
    else if (!(order.cust < order.prod && order.prod < order.cart && order.cart < order.pay)) bad.push(`세로 폭 순서가 다름 (고객 ${Math.round(order.cust)} · 제품 ${Math.round(order.prod)} · 장바구니 ${Math.round(order.cart)} · 결제 ${Math.round(order.pay)})`);
    if (process.env.SCREEN_SHOT_DIR) await page.screenshot({ path: path.join(process.env.SCREEN_SHOT_DIR, 'sale_new_1080.png'), fullPage: true });
    await page.setViewport({ width: 1440, height: 900 });
    if (process.env.SCREEN_SHOT_DIR) { await sleep(400); await page.screenshot({ path: path.join(process.env.SCREEN_SHOT_DIR, 'sale_new_1440.png') }); }
    await page.evaluate(() => { try { localStorage.removeItem('tms.draft.sale-new'); } catch { /* 무시 */ } });
    await open(page, '/dashboard');
    page.off('dialog', acceptLeave);
    if (bad.length) fail('판매 입력 — 고객 먼저', bad.join(' / ')); else ok('판매 입력 — 고객 먼저: 첫 커서 · PC 왼쪽 · 고른 뒤 제품 검색 · 최근 구매 맨 위 · 세로 폭 순서');
  }

  // 판매 입력 수리비 한 곳 (2026-11-27) — 직접 입력에 [복원수리] 분류 버튼이 없고, 복원수리 입력의 「추가 작업」으로 넣은 금액이 장바구니에 보인다
  {
    const bad = [];
    const acceptLeave = (d) => { d.accept().catch(() => {}); };
    page.on('dialog', acceptLeave);
    await open(page, '/sales/new');
    await sleep(600);
    const toggle = await page.evaluate(() => {
      const h = Array.from(document.querySelectorAll('main h3')).find((x) => (x.textContent || '').includes('직접 입력'));
      if (!h || !h.parentElement) return null;
      return Array.from(h.parentElement.querySelectorAll('button')).some((b) => (b.textContent || '').trim() === '복원수리');
    });
    if (toggle === null) bad.push('직접 입력 칸을 못 찾음');
    else if (toggle) bad.push('직접 입력에 [복원수리] 분류 버튼이 남아 있음');
    const nameInput = await page.$('[data-rep-extra] input[aria-label="추가 작업 이름"]');
    const priceInput = await page.$('[data-rep-extra] input[aria-label="추가 작업 금액"]');
    if (!nameInput || !priceInput) bad.push('「추가 작업」 칸을 못 찾음');
    else {
      await nameInput.click(); await page.keyboard.type('날 변형 교정');
      await priceInput.click(); await page.keyboard.type('20000');
      await page.evaluate(() => Array.from(document.querySelectorAll('[data-rep-extra] button')).find((b) => (b.textContent || '').trim() === '추가')?.click());
      try {
        await page.waitForFunction(() => /복원수리 추가 · 날 변형 교정/.test(document.getElementById('mm-cart')?.textContent || '') && /20,000/.test(document.getElementById('mm-cart')?.textContent || ''), { timeout: 5000 });
      } catch { bad.push('장바구니에 「복원수리 추가 · 날 변형 교정 20,000원」이 안 보임'); }
    }
    await page.evaluate(() => { try { localStorage.removeItem('tms.draft.sale-new'); } catch { /* 무시 */ } });
    await open(page, '/dashboard');
    page.off('dialog', acceptLeave);
    if (bad.length) fail('판매 입력 — 수리비 한 곳', bad.join(' / ')); else ok('판매 입력 — 수리비 한 곳: 직접 입력은 제품만 · 추가 작업이 장바구니에 담김');
  }

  // 거래처 매출 입력 — 거래처 검색에서 ↓ · Enter 로 고른다 (결과가 1건이어도)
  await open(page, '/sales/new?mode=b2b');
  await sleep(500);
  const PARTNER = 'input[placeholder="거래처 검색 (2자 이상)"]';
  if (!(await page.$(PARTNER))) fail('거래처 매출 — 거래처 검색 칸', '칸을 못 찾음');
  else {
    await page.click(PARTNER);
    await page.keyboard.type('점검');
    try { await page.waitForFunction(() => Array.from(document.querySelectorAll('button')).some((b) => /점검거래처/.test(b.textContent || '')), { timeout: 8000 }); } catch { /* 아래에서 실패로 잡힌다 */ }
    await page.keyboard.press('ArrowDown');
    await sleep(150);
    const lit = await page.evaluate(() => Array.from(document.querySelectorAll('button')).some((b) => /점검거래처/.test(b.textContent || '') && b.className.includes('bg-neutral-100')));
    await page.keyboard.press('Enter');
    await sleep(300);
    const picked = await page.evaluate((sel) => document.querySelector(sel)?.value, PARTNER);
    if (!lit) fail('거래처 매출 — ↓ 를 누르면 줄이 강조됨', '강조가 안 됨');
    else if (picked !== '점검거래처') fail('거래처 매출 — Enter 로 거래처 고르기', `칸 값 「${picked}」`);
    else ok('거래처 매출 — 거래처 검색에서 ↓ · Enter 로 고름(결과 1건)');

    // 복원수리 단가 — 단가 10,000 거래처를 골랐다가 단가 없는 거래처로 바꾸면 8,000 으로 돌아온다 (2026-11-16 앞 거래처 단가가 남던 문제)
    const repairPrice = () => page.evaluate(() => {
      const label = Array.from(document.querySelectorAll('label')).find((l) => (l.textContent || '').trim() === '단가 (원)');
      return label?.parentElement?.querySelector('input')?.value ?? null;
    });
    const first = await repairPrice();
    await page.click(PARTNER);
    await page.keyboard.down('Control'); await page.keyboard.press('KeyA'); await page.keyboard.up('Control');
    await page.keyboard.type('단가없는');
    try { await page.waitForFunction(() => Array.from(document.querySelectorAll('button')).some((b) => /단가없는상사/.test(b.textContent || '')), { timeout: 8000 }); } catch { /* 아래에서 실패로 잡힌다 */ }
    await page.keyboard.press('Enter');
    await sleep(300);
    const picked2 = await page.evaluate((sel) => document.querySelector(sel)?.value, PARTNER);
    const second = await repairPrice();
    if (first !== '10,000') fail('거래처 매출 — 거래처 기본 단가 자동 적용', `단가 칸 「${first}」`);
    else if (picked2 !== '단가없는상사') fail('거래처 매출 — 거래처 바꾸기', `칸 값 「${picked2}」`);
    else if (second !== '8,000') fail('거래처 매출 — 단가 없는 거래처로 바꾸면 8,000', `단가 칸 「${second}」`);
    else ok('거래처 매출 — 복원수리 단가: 10,000 거래처 → 단가 없는 거래처로 바꾸면 8,000');
  }

  // 전체 출고 준비표 — 버튼은 머리줄에 하나, 어느 화면에서나 열린다
  const dup = [];
  for (const url of ['/orders', '/sales', '/repairs']) {
    await open(page, url);
    await sleep(300);
    const c = await page.evaluate(() => ({
      inMain: Array.from(document.querySelectorAll('main button')).filter((b) => !b.closest('header') && /전체 출고 준비표/.test(b.textContent || '')).length,
      top: document.querySelectorAll('button[aria-label="전체 출고 준비표"]').length,
    }));
    if (c.inMain > 0) dup.push(`${url}: 화면 안에 버튼이 ${c.inMain}개 남음`);
    if (c.top !== 1) dup.push(`${url}: 머리줄 버튼 ${c.top}개`);
  }
  await open(page, '/customers');
  await page.click('button[aria-label="전체 출고 준비표"]');
  await sleep(500);
  const prepOpen = await page.evaluate(() => /출고 준비표/.test(Array.from(document.querySelectorAll('.fixed')).map((e) => e.textContent).join(' ')));
  if (!prepOpen) dup.push('고객 화면에서 눌러도 창이 안 열림');
  // 2026-11-23 거래처 납품 탭(거래처 건도 같이 인쇄)
  const hasDlTab = await page.evaluate(() => Array.from(document.querySelectorAll('.fixed button')).some((b) => /거래처 납품/.test(b.textContent || '')));
  if (!hasDlTab) dup.push('「거래처 납품」 탭이 없음');
  if (dup.length) fail('전체 출고 준비표 — 머리줄 한 곳', dup.join(' / ')); else ok('전체 출고 준비표 — 버튼은 머리줄 하나, 다른 화면(고객)에서도 열림');
  // 2026-12-05 복원수리 탭 — 작업중(직접방문 포함)이 「수리할 것」으로 위에, 작업완료가 「출고 준비」로 아래에
  {
    await page.evaluate(() => { Array.from(document.querySelectorAll('.fixed button')).find((b) => /^복원수리/.test((b.textContent || '').trim()))?.click(); });
    await sleep(300);
    const g = await page.evaluate(() => ({
      heads: Array.from(document.querySelectorAll('[data-prep-group]')).map((e) => e.getAttribute('data-prep-group')),
      work: Array.from(document.querySelectorAll('[data-prep-row="수리할 것"]')).map((e) => e.textContent || ''),
      ship: Array.from(document.querySelectorAll('[data-prep-row="출고 준비"]')).map((e) => e.textContent || ''),
    }));
    const bad = [];
    if (g.heads.join('|') !== '수리할 것|출고 준비') bad.push(`묶음 제목 순서: ${g.heads.join('|') || '없음'}`);
    const w = g.work.find((t) => /점검방문/.test(t));
    if (!w) bad.push('작업중 건(점검방문)이 「수리할 것」에 없음');
    else { if (!/방문/.test(w.replace('점검방문', ''))) bad.push('직접방문 건에 「방문」 표시가 없음'); if (!/접수 \d+일째/.test(w)) bad.push(`접수 며칠째 표시가 없음: ${w}`); }
    if (!g.ship.some((t) => /점검판매/.test(t))) bad.push('작업완료 건(점검판매)이 「출고 준비」에 없음');
    if (bad.length) fail('전체 출고 준비표 — 복원수리 작업중 건', bad.join(' / ')); else ok('전체 출고 준비표 — 복원수리: 작업중(방문 포함)은 「수리할 것」, 작업완료는 「출고 준비」');
  }
  await page.keyboard.press('Escape');

  // 주문 목록 — 메모를 줄에서 바로 고친다 · Shift 로 범위 선택 (2026-11-21)
  await open(page, '/orders');
  {
    const bad = [];
    const rowOf = (name) => page.evaluateHandle((n) => Array.from(document.querySelectorAll('main tr[data-list-row]')).find((r) => (r.textContent || '').includes(n)), name);
    const row1 = (await rowOf('점검주문1')).asElement();
    if (!row1) bad.push('주문 줄을 못 찾음');
    else {
      await row1.hover();
      const memoBtn = await row1.$('button[data-inline-memo]');
      if (!memoBtn) bad.push('줄에 「+ 메모」가 없음');
      else {
        const wait = page.waitForRequest((r) => r.url().includes('/api/orders/o-check-1/memo') && r.method() === 'POST', { timeout: 8000 }).catch(() => null);
        await memoBtn.click();
        await page.keyboard.type('점검 메모');
        await page.keyboard.press('Enter');
        const req = await wait;
        if (!req) bad.push('Enter 를 눌러도 저장 요청이 안 나감');
        else if (JSON.parse(req.postData() || '{}').admin_note !== '점검 메모') bad.push(`저장한 글이 다름: ${req.postData()}`);
        if (new URL(page.url()).searchParams.get('id')) bad.push('메모를 눌렀는데 상세가 열림');
      }
      // Shift 범위: 첫 줄 체크 → Shift 누른 채 셋째 줄 체크 → 3건
      const checks = await page.$$('main input[data-row-check]');
      if (checks.length < 3) bad.push(`체크박스 ${checks.length}개`);
      else {
        await checks[0].click();
        await page.keyboard.down('Shift'); await checks[2].click(); await page.keyboard.up('Shift');
        await sleep(300);
        const n = await page.evaluate(() => document.querySelectorAll('main input[data-row-check]:checked').length);
        if (n !== 3) bad.push(`Shift 범위 선택 뒤 체크 ${n}개(3개여야 함)`);
        if (!/3건 선택됨/.test(await page.evaluate(() => document.querySelector('main')?.textContent || ''))) bad.push('「3건 선택됨」이 안 보임');
      }
    }
    if (bad.length) fail('주문 목록 — 메모 바로 고치기 · Shift 범위 선택', bad.join(' / ')); else ok('주문 목록 — 메모를 줄에서 고침(Enter 저장) · Shift 로 3건 선택');
  }

  // 함께 맡은 가위 — 판매 [고객 수령 완료] 창에 「가위도 같이 전달 완료」가 켜진 채 뜨고, 누르면 그 가위 id 가 같이 나간다 (2026-11-22)
  await open(page, '/sales');
  {
    const bad = [];
    // 판매 목록은 카드 보기 · 표 보기 두 가지 — 이름이 적힌 가장 안쪽 칸을 누른다(누름이 줄로 올라간다)
    const row = await page.evaluateHandle(() => { const all = Array.from(document.querySelectorAll('main *')).filter((e) => (e.textContent || '').includes('점검판매')); return all.find((e) => !Array.from(e.children).some((c) => (c.textContent || '').includes('점검판매'))); });
    if (!row.asElement()) bad.push('판매 줄을 못 찾음');
    else {
      await row.asElement().click();
      await sleep(900);
      const clicked = await page.evaluate(() => { const b = Array.from(document.querySelectorAll('main button')).find((e) => (e.textContent || '').trim() === '고객 수령 완료'); if (!b) return false; b.click(); return true; });
      if (!clicked) bad.push('[고객 수령 완료] 버튼을 못 찾음');
      else {
        try {
          await page.waitForSelector('[data-handover-repairs]', { timeout: 5000 });
          const info = await page.$eval('[data-handover-repairs]', (e) => ({ text: e.textContent || '', checked: e.querySelector('input')?.checked }));
          if (!info.text.includes('AS-CHECK-0002')) bad.push(`창에 가위 번호가 없음: ${info.text}`);
          if (!info.checked) bad.push('「가위도 같이」가 꺼진 채로 뜸');
          const wait = page.waitForRequest((r) => r.url().includes('/api/sales/s-check-1') && r.method() === 'PATCH', { timeout: 8000 }).catch(() => null);
          await page.evaluate(() => Array.from(document.querySelectorAll('button')).find((e) => (e.textContent || '').trim() === '수령 완료')?.click());
          const req = await wait;
          if (!req) bad.push('수령 완료 요청이 안 나감');
          else {
            const sent = JSON.parse(req.postData() || '{}');
            if (sent.action !== 'mark_delivered' || sent.mode !== 'pickup') bad.push(`요청이 다름: ${req.postData()}`);
            if (JSON.stringify(sent.repair_ids) !== JSON.stringify(['r-check-2'])) bad.push(`가위 id 가 같이 안 나감: ${req.postData()}`);
            // 2026-11-30 후기 요청은 서버가 1초쯤 늦게 보낸다 — 몇 초 뒤 판매 상세를 한 번 더 읽어야 「보냄」이 보인다
            await sleep(2000);
            // 판매 상세는 표(offline_sales)에서 바로 읽는다
            const again = await page.waitForRequest((r) => r.url().includes('/offline_sales') && r.url().includes('s-check-1') && r.method() === 'GET', { timeout: 6000 }).catch(() => null);
            if (!again) bad.push('수령 완료 몇 초 뒤 판매 상세를 다시 읽지 않음(후기 요청 「보냄」이 안 뜸)');
          }
        } catch { bad.push('창에 「함께 맡은 가위도 같이 전달 완료」가 안 보임'); }
      }
    }
    if (bad.length) fail('함께 맡은 가위 — 판매 수령 완료 때 같이 닫기', bad.join(' / ')); else ok('함께 맡은 가위 — 판매 [고객 수령 완료] 한 번으로 가위도 같이 전달 완료');
  }

  // 후기 요청을 이미 보낸 판매 — 「후기 요청 보냄 시각」이 보이고 버튼은 「다시 보내기」(2026-11-30)
  await open(page, '/sales');
  {
    const bad = [];
    const row = await page.evaluateHandle(() => { const all = Array.from(document.querySelectorAll('main *')).filter((e) => (e.textContent || '').includes('점검고객가')); return all.find((e) => !Array.from(e.children).some((c) => (c.textContent || '').includes('점검고객가'))); });
    if (!row.asElement()) bad.push('판매 줄을 못 찾음');
    else {
      await row.asElement().click();
      await sleep(1200);
      const info = await page.evaluate(() => ({
        text: document.querySelector('main')?.textContent || '',
        btns: Array.from(document.querySelectorAll('main button')).map((b) => (b.textContent || '').trim()),
      }));
      if (!/후기 요청 보냄/.test(info.text)) bad.push('「후기 요청 보냄」이 안 보임');
      if (!info.btns.includes('다시 보내기')) bad.push('「다시 보내기」 버튼이 없음');
      if (info.btns.includes('후기 요청')) bad.push('보낸 건인데 「후기 요청」 버튼이 그대로');
    }
    if (bad.length) fail('후기 요청 보낸 판매 — 보낸 시각 · 다시 보내기', bad.join(' / ')); else ok('후기 요청 보낸 판매 — 「후기 요청 보냄」 시각과 「다시 보내기」가 보임');
  }

  // 함께 맡은 가위 꼬리표 (2026-12-01) — 판매 상세에서 시리얼 라벨처럼 바로 [꼬리표] → 출력 창
  await open(page, '/sales');
  {
    const bad = [];
    await sleep(600);
    const row = await page.evaluateHandle(() => { const all = Array.from(document.querySelectorAll('main *')).filter((e) => (e.textContent || '').includes('점검판매')); return all.find((e) => !Array.from(e.children).some((c) => (c.textContent || '').includes('점검판매'))); });
    if (!row.asElement()) bad.push('판매 줄을 못 찾음');
    else {
      await row.asElement().click();
      try {
        await page.waitForSelector('[data-sale-repair-tag]', { timeout: 6000 });
        await page.click('[data-sale-repair-tag]');
        await page.waitForFunction(() => /꼬리표 출력 ·/.test(document.body.textContent || '') && /AS-CHECK-0002|점검판매/.test(document.body.textContent || ''), { timeout: 8000 });
        // 2026-12-05 좌우 맞춤 — 처음 값 왼쪽 2.5mm, 오른쪽 버튼 한 번 = 0.5mm
        const shift0 = await page.$eval('[data-tag-shift-value]', (e) => e.textContent || '').catch(() => '');
        if (shift0 !== '왼쪽 2.5mm') bad.push(`꼬리표 좌우 맞춤 처음 값이 「${shift0}」 (왼쪽 2.5mm 여야 함)`);
        await page.click('[data-tag-shift-right]');
        await sleep(300);
        const shift1 = await page.$eval('[data-tag-shift-value]', (e) => e.textContent || '').catch(() => '');
        if (shift1 !== '왼쪽 2mm') bad.push(`꼬리표 좌우 맞춤 [오른쪽] 한 번 뒤 「${shift1}」 (왼쪽 2mm 여야 함)`);
        await page.click('[data-tag-shift-left]');
        await sleep(300);
        await page.keyboard.press('Escape');
      } catch { bad.push('「함께 맡은 가위」 옆 [꼬리표] 또는 출력 창이 안 뜸'); }
    }
    if (bad.length) fail('함께 맡은 가위 — 판매 상세 꼬리표', bad.join(' / ')); else ok('함께 맡은 가위 — 판매 상세에서 [꼬리표] → 꼬리표 출력 창');
  }

  // 5초 되돌리기 — 반품 취소를 누르고 [되돌리기] 를 누르면 취소되지 않는다 (2026-11-21)
  await open(page, '/returns');
  {
    const bad = [];
    let patched = 0;
    const onReq = (r) => { if (r.url().includes('/api/returns/rt-check-1') && r.method() === 'PATCH') patched++; };
    page.on('request', onReq);
    const row = await page.evaluateHandle(() => Array.from(document.querySelectorAll('main [data-list-row]')).find((r) => (r.textContent || '').includes('점검반품')));
    if (!row.asElement()) bad.push('반품 줄을 못 찾음');
    else {
      await row.asElement().click();
      await sleep(600);
      // 위험 구역은 「⋯ 더 보기」로 접혀 있다 — 먼저 펼친다
      await page.evaluate(() => Array.from(document.querySelectorAll('main button[aria-expanded="false"]')).filter((e) => /더 보기/.test(e.textContent || '')).forEach((e) => e.click()));
      await sleep(300);
      const clicked = await page.evaluate(() => { const b = Array.from(document.querySelectorAll('main button')).find((e) => (e.textContent || '').trim() === '반품 취소'); if (!b) return false; b.click(); return true; });
      if (!clicked) bad.push('[반품 취소] 버튼을 못 찾음');
      else {
        try { await page.waitForSelector('button[data-undo]', { timeout: 4000 }); } catch { bad.push('[되돌리기] 가 안 보임'); }
        await page.evaluate(() => document.querySelector('button[data-undo]')?.click());
        await sleep(6000);
        if (patched > 0) bad.push('되돌렸는데 취소 요청이 나감');
        // 되돌리지 않으면 5초 뒤 실제로 실행돼야 한다(미뤄 둔 일이 사라지면 안 된다)
        await page.evaluate(() => Array.from(document.querySelectorAll('main button')).find((e) => (e.textContent || '').trim() === '반품 취소')?.click());
        await sleep(6500);
        if (patched !== 1) bad.push(`되돌리지 않았는데 취소 요청이 ${patched}번`);
      }
    }
    page.off('request', onReq);
    if (bad.length) fail('5초 되돌리기 — 반품 취소', bad.join(' / ')); else ok('5초 되돌리기 — 반품 취소를 되돌리면 실행되지 않음');
  }

  // 화면 안 알림 카드 (2026-12-04 · B안) — 같은 알림이 두 번 와도 카드 1장 · 둘째 건은 「모두 보기」로 묶임 · [나중에] · [바로 열기] 로 이동
  await open(page, '/dashboard');
  {
    const bad = [];
    const send = (d) => page.evaluate((x) => window.dispatchEvent(new CustomEvent('mamoru:notice', { detail: x })), d);
    const count = () => page.evaluate(() => document.querySelectorAll('[data-notice-card]').length);
    try {
      // 2026-12-05 윈도우 알림 거두기 확인용 — 떠 있는 윈도우 알림을 흉내 낸다(닫힌 꼬리표를 window.__closed 에 모음)
      await page.evaluate(() => {
        window.__closed = [];
        navigator.serviceWorker.getRegistration = async () => ({ getNotifications: async ({ tag }) => [{ close() { window.__closed.push(tag); } }] });
      });
      const one = { tag: 'check-notice-1', title: '점검 매장방문 수리 접수', body: '점검손님 매장방문 수리 접수', url: '/repairs' };
      await send(one); await send(one);
      await page.waitForSelector('[data-notice-card]', { timeout: 4000 });
      if ((await count()) !== 1) bad.push(`같은 알림 두 번인데 카드 ${await count()}장`);
      await sleep(300);
      if (!(await page.evaluate(() => window.__closed.includes('check-notice-1')))) bad.push('보고 있는 화면에 카드가 떴는데 같은 건의 윈도우 알림을 안 거둠');
      const t = await page.evaluate(() => document.querySelector('[data-notice-card]')?.textContent || '');
      { // 2026-12-05 PC 는 화면 가운데 아래 — 오른쪽 아래(윈도우 알림 자리)와 겹치지 않게
        await sleep(400);
        const pos = await page.evaluate(() => { const r = document.querySelector('[data-notice-card]').getBoundingClientRect(); return { mid: (r.left + r.right) / 2, vw: window.innerWidth, gapBottom: window.innerHeight - r.bottom, right: r.right }; });
        if (Math.abs(pos.mid - pos.vw / 2) > 4) bad.push(`카드가 가운데가 아님(중심 ${Math.round(pos.mid)} / 화면 ${pos.vw})`);
        if (pos.gapBottom < 0 || pos.gapBottom > 120) bad.push(`카드가 아래쪽이 아님(아래 여백 ${Math.round(pos.gapBottom)})`);
      }
      if (!t.includes('복원수리') || !t.includes('점검 매장방문 수리 접수')) bad.push(`카드 글이 다름: ${t.slice(0, 60)}`);
      await send({ tag: 'check-notice-2', title: '점검 상담 접수', body: '', url: '/consultations' });
      await sleep(300);
      if ((await count()) !== 1) bad.push(`두 건일 때 펼친 카드 ${await count()}장(1장이어야)`);
      const more = await page.evaluate(() => document.querySelector('[data-notice-more]')?.textContent || '');
      if (process.env.SHOT_DIR) await page.screenshot({ path: process.env.SHOT_DIR + '/notice-pc.png' }); // 눈으로 볼 때만
      if (!more.includes('점검 매장방문 수리 접수') || !more.includes('모두 보기')) bad.push(`묶음 줄이 다름: ${more}`);
      await page.evaluate(() => document.querySelector('[data-notice-later]')?.click()); // 맨 위(상담)를 미룸
      await sleep(300);
      const after = await page.evaluate(() => ({ card: document.querySelector('[data-notice-card]')?.textContent || '', more: document.querySelector('[data-notice-more]')?.textContent || '' }));
      if (!after.card.includes('점검 매장방문 수리 접수')) bad.push('[나중에] 뒤에 다음 카드가 안 올라옴');
      if (!after.more.includes('미뤄 둔 알림 1건')) bad.push(`미뤄 둔 건수가 안 보임: ${after.more}`);
      await page.evaluate(() => document.querySelector('[data-notice-open]')?.click());
      await page.waitForFunction(() => window.location.pathname === '/repairs', { timeout: 8000 });
      if ((await count()) !== 0) bad.push('[바로 열기] 뒤에도 카드가 남음');
    } catch (e) { bad.push(`카드가 안 뜨거나 이동 안 됨: ${String(e).slice(0, 80)}`); }
    if (bad.length) fail('화면 안 알림 카드', bad.join(' / ')); else ok('화면 안 알림 카드 — 같은 알림 1장 · 묶음 · [나중에] · [바로 열기] 로 이동');
  }

  // 윈도우 알림을 눌러 들어오면 그 1건의 카드만 치움 (2026-12-05) — 같은 화면으로 가는 다른 카드는 남는다
  await open(page, '/dashboard');
  {
    const bad = [];
    try {
      const send = (d) => page.evaluate((x) => window.dispatchEvent(new CustomEvent('mamoru:notice', { detail: x })), d);
      await send({ tag: 'check-click-1', title: '점검 상담 접수 가', body: '', url: '/consultations' });
      await send({ tag: 'check-click-2', title: '점검 상담 접수 나', body: '', url: '/consultations' });
      await page.waitForSelector('[data-notice-more]', { timeout: 4000 });
      await page.evaluate(() => navigator.serviceWorker.dispatchEvent(new MessageEvent('message', { data: { type: 'NAVIGATE_FROM_NOTIFICATION', url: '/dashboard', tag: 'check-click-2' } })));
      await sleep(400);
      const left = await page.evaluate(() => Array.from(document.querySelectorAll('[data-notice-card]')).map((e) => e.textContent || '').join('|'));
      if (!left.includes('점검 상담 접수 가')) bad.push(`누르지 않은 카드가 안 남음: ${left.slice(0, 60)}`);
      if (left.includes('점검 상담 접수 나')) bad.push('누른 알림의 카드가 안 치워짐');
      await page.evaluate(() => document.querySelector('[data-notice-close]')?.click());
    } catch (e) { bad.push(`점검 실패: ${String(e).slice(0, 80)}`); }
    if (bad.length) fail('윈도우 알림 누름 — 그 1건만 치움', bad.join(' / ')); else ok('윈도우 알림 누름 — 그 1건의 카드만 치우고 나머지는 남음');
  }

  // 알림 대표 창 (2026-12-04) — TMS 창을 여러 개 열어도 알림 · 소리는 한 창만 맡는다. 맡은 창을 닫으면 다른 창이 이어받는다
  {
    const bad = [];
    const extra = [];
    try {
      for (let i = 0; i < 2; i++) { const { page: p } = await newPage(browser, { mobile: false }); await open(p, '/dashboard'); extra.push(p); }
      await open(page, '/dashboard');
      await sleep(1500);
      const q = () => page.evaluate(async () => { const s = await navigator.locks.query(); const f = (a) => (a || []).filter((l) => l.name === 'mamoru-push-leader').length; return { held: f(s.held), pending: f(s.pending) }; });
      const a = await q();
      if (a.held !== 1 || a.pending !== 2) bad.push(`창 3개인데 맡은 창 ${a.held} · 기다리는 창 ${a.pending}`);
      await extra[0].close(); extra.shift();
      await sleep(1000);
      const b = await q();
      if (b.held !== 1 || b.pending !== 1) bad.push(`창 하나 닫은 뒤 맡은 창 ${b.held} · 기다리는 창 ${b.pending}`);
    } catch (e) { bad.push(`점검 실패: ${String(e).slice(0, 80)}`); }
    for (const p of extra) await p.close().catch(() => {});
    if (bad.length) fail('알림 대표 창', bad.join(' / ')); else ok('알림 대표 창 — 창 3개 열어도 1개만 맡음 · 닫으면 다음 창이 이어받음');
  }

  // 주의 고객 (2026-12-04) — 목록엔 「주의」 글자 없이 작은 점만(사유는 마우스 올림), 상세 맨 위엔 사유 한 줄
  await open(page, '/customers');
  {
    const bad = [];
    try {
      await page.waitForFunction(() => (document.querySelector('main')?.textContent || '').includes('점검고객나'), { timeout: 8000 });
      await page.waitForSelector('[data-caution-dot]', { timeout: 6000 });
      const r = await page.evaluate(() => {
        const dots = Array.from(document.querySelectorAll('[data-caution-dot]')).filter((d) => d.getBoundingClientRect().width > 0);
        const rowOf = (d) => { let n = d; for (let k = 0; k < 8 && n; k++) { n = n.parentElement; if ((n?.textContent || '').includes('점검고객')) return n.textContent || ''; } return ''; };
        return { n: dots.length, titles: dots.map((d) => d.getAttribute('title')), rows: dots.map(rowOf), word: Array.from(document.querySelectorAll('main span')).some((s) => s.children.length === 0 && s.textContent === '주의') };
      });
      if (r.n === 0) bad.push('목록에 점이 안 보임');
      if (r.rows.some((t) => t.includes('점검고객가'))) bad.push('주의 아닌 고객에도 점');
      if (!r.titles.every((t) => (t || '').includes('점검 사유'))) bad.push(`점의 사유 글이 다름: ${r.titles.join('|')}`);
      if (r.word) bad.push('「주의」 글자가 칩으로 보임');
    } catch { bad.push('목록에 주의 점이 안 뜸'); }
    await open(page, '/customers?id=c-check-2');
    try {
      await page.waitForSelector('[data-caution-line]', { timeout: 8000 });
      const t = await page.evaluate(() => Array.from(document.querySelectorAll('[data-caution-line]')).map((e) => e.textContent || '').join('|'));
      if (!t.includes('점검 사유')) bad.push(`상세 한 줄에 사유가 없음: ${t}`);
    } catch { bad.push('상세 맨 위 주의 한 줄이 안 보임'); }
    if (bad.length) fail('주의 고객 표시', bad.join(' / ')); else ok('주의 고객 — 목록은 작은 점만 · 상세 맨 위 사유 한 줄');
  }

  // 5초 되돌리기 — 고객 메모를 지우면 [되돌리기] 가 뜨고, 누르면 되살리는 요청이 나간다 (2026-11-22)
  await open(page, '/customers?id=c-check-1');
  {
    const bad = [];
    let del = 0, restore = 0;
    const onReq = (r) => { if (r.url().includes('/api/customer-notes?id=n-check-1')) { if (r.method() === 'DELETE') del++; if (r.method() === 'PATCH') restore++; } };
    page.on('request', onReq);
    try {
      await page.waitForFunction(() => (document.querySelector('main')?.textContent || '').includes('점검 메모 한 줄'), { timeout: 8000 });
      const clicked = await page.evaluate(() => {
        const row = Array.from(document.querySelectorAll('main *')).find((e) => e.children.length === 0 && (e.textContent || '').includes('점검 메모 한 줄'));
        let n = row; for (let k = 0; k < 6 && n; k++) { n = n.parentElement; const b = n?.querySelector('button[aria-label="삭제"]'); if (b) { b.click(); return true; } }
        return false;
      });
      if (!clicked) bad.push('메모 [삭제] 버튼을 못 찾음');
      else {
        await page.waitForSelector('button[data-undo]', { timeout: 4000 });
        await page.evaluate(() => document.querySelector('button[data-undo]')?.click());
        await sleep(800);
        if (del !== 1) bad.push(`지우는 요청 ${del}번`);
        if (restore !== 1) bad.push(`[되돌리기] 를 눌러도 되살리는 요청이 ${restore}번`);
      }
    } catch { bad.push('메모가 안 보이거나 [되돌리기] 가 안 뜸'); }
    page.off('request', onReq);
    if (bad.length) fail('5초 되돌리기 — 고객 메모 삭제', bad.join(' / ')); else ok('5초 되돌리기 — 고객 메모를 지운 뒤 [되돌리기] 로 되살림');
  }

  // 임시 저장 — 쓰다가 새로고침하면 「작성하던 내용이 있습니다」 → 이어서 쓰기 (2026-11-21 발주, 11-22 판매 입력 · 계약서 추가)
  for (const [url, key, label] of [['/purchasing/new', 'purchase-new', '발주 작성'], ['/sales/new', 'sale-new', '판매 입력'], ['/contracts/new', 'contract-new', '계약서 작성']]) {
    await open(page, url);
    const bad = [];
    const acceptLeave = (d) => { d.accept().catch(() => {}); };
    page.on('dialog', acceptLeave);
    const memo = await page.$('main input[placeholder="메모 (선택)"]');
    if (!memo) bad.push('메모 칸을 못 찾음');
    else {
      await memo.click();
      await page.keyboard.type('점검 임시 저장');
      await sleep(1200);
      await page.reload({ waitUntil: 'networkidle2' });
      try {
        await page.waitForSelector('[data-draft-banner]', { timeout: 8000 });
        await page.evaluate(() => Array.from(document.querySelectorAll('[data-draft-banner] button')).find((b) => (b.textContent || '').trim() === '이어서 쓰기')?.click());
        await sleep(400);
        const v = await page.$eval('main input[placeholder="메모 (선택)"]', (e) => e.value);
        if (v !== '점검 임시 저장') bad.push(`이어서 쓰기 뒤 메모가 「${v}」`);
        if (await page.$('[data-draft-banner]')) bad.push('이어서 쓴 뒤에도 안내가 남음');
      } catch { bad.push('새로고침 뒤 안내가 안 보임'); }
      // 뒷정리: 다음 점검에 남지 않게 초안을 지운다
      await page.evaluate((k) => { try { localStorage.removeItem('tms.draft.' + k); } catch { /* 무시 */ } }, key);
    }
    await open(page, '/dashboard');
    page.off('dialog', acceptLeave);
    if (bad.length) fail(`임시 저장 — ${label}`, bad.join(' / ')); else ok(`임시 저장 — ${label}: 새로고침 뒤 「이어서 쓰기」로 되살아남`);
  }

  // 출장 주소 — 접수 주소가 고객 정보 주소와 다르면 확인 창, [그대로 두기] 를 고르면 기록 / [수정] 으로 주소 고치기 칸 (2026-11-22)
  await open(page, '/consultations/k-check-1');
  {
    const bad = [];
    try {
      await page.waitForSelector('[data-ask-mismatch]', { timeout: 8000 });
      const txt = await page.$eval('[data-ask-mismatch]', (e) => e.textContent || '');
      if (!txt.includes('점검시 점검로 1') || !txt.includes('점검시 다른로 9')) bad.push(`창에 두 주소가 다 안 보임: ${txt.slice(0, 120)}`);
      const wait = page.waitForRequest((r) => r.url().includes('/api/consultation/k-check-1') && r.method() === 'PATCH', { timeout: 8000 }).catch(() => null);
      await page.evaluate(() => Array.from(document.querySelectorAll('[data-ask-mismatch] button')).find((b) => (b.textContent || '').trim() === '그대로 두기')?.click());
      const req = await wait;
      if (!req) bad.push('[그대로 두기] 를 눌러도 요청이 안 나감');
      else if (JSON.parse(req.postData() || '{}').address_to_customer !== 'keep') bad.push(`요청이 다름: ${req.postData()}`);
    } catch { bad.push('접수 주소가 달라도 확인 창이 안 뜸'); }
    await sleep(500);
    const edit = await page.$('[data-address-edit]');
    if (!edit) bad.push('주소 [수정] 버튼이 없음');
    else {
      await edit.click();
      try { await page.waitForSelector('[data-address-form]', { timeout: 4000 }); } catch { bad.push('[수정] 을 눌러도 주소 고치기 칸이 안 열림'); }
    }
    if (bad.length) fail('출장 주소 — 다른 주소 확인 창 · 주소 고치기', bad.join(' / ')); else ok('출장 주소 — 접수 주소가 다르면 확인 창 · [수정] 으로 주소 고치기 칸');
  }

  // 고객 미리 보기 — 목록의 고객 이름에 마우스를 올리면 작은 카드, 벗어나면 사라진다 (2026-11-21)
  await open(page, '/contracts');
  {
    const bad = [];
    const name = await page.evaluateHandle(() => Array.from(document.querySelectorAll('main [data-customer-peek]')).find((e) => /점검고객가/.test(e.textContent || '') && e.getClientRects().length > 0));
    if (!name.asElement()) bad.push('계약서 목록에서 고객 이름을 못 찾음');
    else {
      await name.asElement().hover();
      try {
        await page.waitForFunction(() => /고객 열기/.test(document.getElementById('customer-peek-card')?.textContent || ''), { timeout: 8000 });
        const t = await page.evaluate(() => document.getElementById('customer-peek-card')?.textContent || '');
        if (!/미수금/.test(t)) bad.push('카드에 미수금이 없음');
        if (!/복원수리/.test(t)) bad.push('최근 거래에 복원수리가 안 보임');
        if (!/점검 메모 한 줄/.test(t)) bad.push('마지막 메모가 안 보임');
        const href = await page.evaluate(() => document.querySelector('#customer-peek-card a')?.getAttribute('href') || '');
        if (href !== '/customers/c-check-1') bad.push(`[고객 열기] 주소가 ${href}`);
      } catch { bad.push('마우스를 올려도 카드가 안 뜸'); }
      await page.mouse.move(5, 5);
      await sleep(600);
      if (await page.evaluate(() => !!document.getElementById('customer-peek-card'))) bad.push('마우스를 치워도 카드가 남음');
    }
    if (bad.length) fail('고객 미리 보기 — 이름에 마우스 올리기', bad.join(' / ')); else ok('고객 미리 보기 — 유형 · 미수금 · 최근 거래 · 마지막 메모 · [고객 열기]');
  }

  // 고객 검색 — 상세 주소에 적힌 말로도 찾고, 두 글자부터 찾는다 (2026-11-20)
  await open(page, '/customers');
  {
    const bad = [];
    const rowsText = () => page.evaluate(() => document.querySelector('main')?.textContent || '');
    const box = await page.$('main input[data-list-search]');
    await box.click();
    await page.keyboard.type('점');
    await sleep(900);
    let t = await rowsText();
    if (!/두 글자 이상 입력하면 찾습니다/.test(t)) bad.push('한 글자일 때 안내가 안 보임');
    if (!/점검고객나/.test(t)) bad.push('한 글자인데 목록이 걸러짐');
    await page.keyboard.down('Control'); await page.keyboard.press('KeyA'); await page.keyboard.up('Control');
    await page.keyboard.type('101호');
    try { await page.waitForFunction(() => { const x = document.querySelector('main')?.textContent || ''; return /점검고객가/.test(x) && !/점검고객나/.test(x); }, { timeout: 8000 }); } catch { bad.push('상세 주소(101호)로 찾았는데 그 고객만 남지 않음'); }
    t = await rowsText();
    if (!/주소\s*101호/.test(t)) bad.push('주소에서 걸린 까닭(주소 101호)이 목록에 안 보임');
    if (bad.length) fail('고객 검색 — 상세 주소 · 두 글자부터', bad.join(' / ')); else ok('고객 검색 — 상세 주소에 적힌 말로 찾음, 한 글자는 안내만');
  }

  // 빠른 송장 — 받는 곳을 이번 송장에서만 바꿔 보낸다 (2026-11-18). 발급 요청은 가로채서 내용만 본다(택배사에 닿지 않는다)
  await open(page, '/manual-invoices');
  await sleep(500);
  {
    const bad = [];
    let sent = null;
    await page.setRequestInterception(true);
    const onReq = (req) => {
      if (req.method() === 'POST' && req.url().endsWith('/api/manual-invoices')) {
        sent = JSON.parse(req.postData() || '{}');
        req.respond({ status: 200, contentType: 'application/json', body: JSON.stringify({ success: true, invoice: { id: 'mi-1', invoice_number: '000000000000', customer_name: sent.receiver?.name || '', customer_phone: sent.receiver?.phone || '', receiver_postcode: sent.receiver?.postcode || '', receiver_address_road: sent.receiver?.address_road || '', receiver_address_detail: sent.receiver?.address_detail || '', goods_name: sent.goods_name } }) });
      } else req.continue();
    };
    page.on('request', onReq);
    const clickText = (t) => page.evaluate((text) => { const b = Array.from(document.querySelectorAll('main button')).find((e) => (e.textContent || '').trim() === text); b?.click(); return !!b; }, t);
    const setVal = async (label, v) => { const sel = `main input[aria-label="${label}"]`; await page.click(sel); await page.keyboard.down('Control'); await page.keyboard.press('KeyA'); await page.keyboard.up('Control'); await page.keyboard.type(v); };
    try {
      const search = await page.$('main input[type="text"]');
      await search.click();
      await page.keyboard.type('점검고객가');
      await page.waitForFunction(() => Array.from(document.querySelectorAll('main button, main li, main [role="option"]')).some((b) => /점검고객가/.test(b.textContent || '')), { timeout: 8000 });
      await page.evaluate(() => { const el = Array.from(document.querySelectorAll('main button, main li, main [role="option"]')).find((b) => /점검고객가/.test(b.textContent || '')); el?.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); el?.click(); });
      await sleep(400);
      const shown = await page.evaluate(() => document.querySelector('main')?.textContent || '');
      if (!/점검시 점검로 1/.test(shown)) bad.push('고른 뒤 저장된 주소가 안 보임');
      if (!(await clickText('받는 곳 바꾸기'))) bad.push('[받는 곳 바꾸기] 버튼이 없음');
      else {
        await sleep(200);
        await setVal('받는 사람', '대신받는분');
        await setVal('받는 사람 연락처', '010-9999-0000');
        await setVal('상세 주소', '909호');
        await sleep(150);
        const note = await page.evaluate(() => document.querySelector('main')?.textContent || '');
        if (!/이 주소를 고객 정보에도 저장/.test(note)) bad.push('고객 정보에도 저장 선택이 안 보임');
        await clickText('확인');
        await sleep(200);
        const sum = await page.evaluate(() => document.querySelector('main')?.textContent || '');
        if (!/대신받는분/.test(sum) || !/이번 송장만 이 정보로 나갑니다/.test(sum)) bad.push('바꾼 내용이 요약에 안 보임');
        await page.click('main input[placeholder^="예: 샘플"]');
        await page.keyboard.type('점검 품목');
        await clickText('ALPS 송장 발급');
        await sleep(600);
        if (!sent) bad.push('발급 요청이 나가지 않음');
        else {
          const r = sent.receiver || {};
          if (sent.customer_id !== 'c-check-1' || r.name !== '대신받는분' || r.phone !== '010-9999-0000' || r.postcode !== '00001' || r.address_road !== '점검시 점검로 1' || r.address_detail !== '909호') bad.push(`보낸 내용이 다름 ${JSON.stringify(sent)}`);
          if (sent.save_address_to_customer !== false) bad.push('고르지 않았는데 고객 정보 저장이 켜짐');
        }
      }
    } catch (e) { bad.push(String(e.message || e).slice(0, 150)); }
    page.off('request', onReq);
    await page.setRequestInterception(false);
    if (bad.length) fail('빠른 송장 — 받는 곳 바꾸기', bad.join(' / ')); else ok('빠른 송장 — 받는 곳(이름 · 연락처 · 상세 주소)을 바꿔 발급, 고객 정보는 그대로');
  }

  // 일정 — 메뉴에서 빠졌고(2026-11-16), 등록 버튼 · 다가오는 일정은 대시보드 달력 오른쪽 칸에 있다. 옛 주소는 대시보드로 간다
  await open(page, '/schedule');
  await sleep(500);
  const sch = await page.evaluate(() => {
    const btn = (t) => Array.from(document.querySelectorAll('main button')).filter((b) => (b.textContent || '').trim() === t).length;
    return {
      path: location.pathname,
      menu: Array.from(document.querySelectorAll('a[href="/schedule"]')).length,
      consult: btn('상담 일정 등록'), repair: btn('복원수리 방문 예약'),
      upcoming: /다가오는 일정/.test(document.querySelector('main')?.textContent || ''),
    };
  });
  const schBad = [];
  if (sch.path !== '/dashboard') schBad.push(`옛 주소가 ${sch.path} 에 머묾`);
  if (sch.menu) schBad.push('메뉴에 일정이 남음');
  if (sch.consult !== 1 || sch.repair !== 1) schBad.push(`등록 버튼 ${sch.consult}/${sch.repair}개`);
  if (!sch.upcoming) schBad.push('다가오는 일정이 없음');
  if (!schBad.length) {
    await page.evaluate(() => Array.from(document.querySelectorAll('main button')).find((b) => (b.textContent || '').trim() === '상담 일정 등록')?.click());
    await sleep(500);
    const opened = await page.evaluate(() => /일정 수동 등록/.test(document.body.textContent || ''));
    if (!opened) schBad.push('상담 일정 등록 창이 안 열림');
    await page.keyboard.press('Escape');
    await sleep(300);
  }
  if (schBad.length) fail('일정 — 대시보드로 합침', schBad.join(' / ')); else ok('일정 — 메뉴에서 빠짐, 옛 주소는 대시보드로, 등록 버튼 · 다가오는 일정은 대시보드에');

  // 세로로 세운 모니터(폭 1,060) — 빈 상세 칸이 접혀 목록이 넓게 쓰이고, 칸 안 글자가 세로로 꺾이지 않는다 (2026-11-22)
  //   실제 사고: 빈 칸이 440px 을 차지해 목록이 500px 로 눌렸고 상태 · 금액 · 전화번호가 글자 단위로 줄바꿈됐다.
  {
    const bad = [];
    await page.setViewport({ width: 1060, height: 1300 });
    for (const url of ['/orders', '/customers', '/repairs', '/contracts']) {
      await open(page, url);
      await sleep(400);
      const r = await page.evaluate(() => {
        const main = document.querySelector('main');
        const table = main?.querySelector('table');
        const rows = Array.from(main?.querySelectorAll('tr[data-list-row]') || []);
        // 한 칸 안에서 글자 단위로 꺾인 칸: 글자가 3자 이상인데 폭이 24px 도 안 되는 잎 요소
        const broken = rows.flatMap((tr) => Array.from(tr.querySelectorAll('td *'))).filter((e) => e.children.length === 0 && (e.textContent || '').trim().length >= 3 && e.getBoundingClientRect().width > 0 && e.getBoundingClientRect().width < 24).length;
        return { rows: rows.length, tableW: table ? Math.round(table.getBoundingClientRect().width) : 0, broken, hint: /목록에서 .{2,12} 선택하세요/.test(main?.innerText || '') };
      });
      if (r.rows === 0) continue; // 가짜 자료가 없는 화면은 건너뛴다
      if (r.hint) bad.push(`${url}: 빈 상세 칸이 그대로 보임`);
      if (r.tableW < 800) bad.push(`${url}: 목록 폭 ${r.tableW}px (800 이상이어야 함)`);
      if (r.broken > 0) bad.push(`${url}: 글자가 세로로 꺾인 칸 ${r.broken}개`);
      // 줄을 고르면 상세가 열려야 한다
      await page.evaluate(() => document.querySelector('main tr[data-list-row]')?.click());
      await sleep(700);
      if (!new URL(page.url()).searchParams.get('id')) bad.push(`${url}: 줄을 눌러도 상세가 안 열림`);
      const after = await page.evaluate(() => Array.from(document.querySelectorAll('main tr[data-list-row] td *')).filter((e) => e.children.length === 0 && (e.textContent || '').trim().length >= 3 && e.getBoundingClientRect().width > 0 && e.getBoundingClientRect().width < 24).length);
      if (after > 0) bad.push(`${url}: 상세가 열린 뒤 글자가 세로로 꺾인 칸 ${after}개`);
      await page.keyboard.press('Escape');
    }
    await page.setViewport({ width: 1440, height: 900 });
    if (bad.length) fail('세로 모니터(1,060) — 목록이 넓게 쓰이고 글자가 꺾이지 않음', bad.join(' / ')); else ok('세로 모니터(1,060) — 빈 상세 칸은 접히고, 칸 안 글자가 세로로 꺾이지 않음');
  }

  if (errors.length) fail('PC — 화면 오류 없음', [...new Set(errors)].slice(0, 5).join(' / ')); else ok('PC — 화면 오류 없음');
  await page.close();
}

async function mobileChecks(browser) {
  console.log('\n[휴대폰 390]');
  const { page, errors } = await newPage(browser, { mobile: true });

  // ④ 상세 열기 → 닫기 → 다시 열리지 않음
  await open(page, '/customers');
  const tapRow = async (name) => {
    const pt = await page.evaluate((n) => {
      const el = Array.from(document.querySelectorAll('span, p, div, td')).find((e) => e.children.length === 0 && e.textContent.trim() === n && e.getClientRects().length > 0);
      if (!el) return null;
      const r = el.getBoundingClientRect();
      return { x: r.x + r.width / 2, y: r.y + r.height / 2 };
    }, name);
    if (!pt) return false;
    await page.touchscreen.tap(pt.x, pt.y);
    return true;
  };
  const state = () => page.evaluate(() => ({ path: location.pathname, id: new URLSearchParams(location.search).get('id') }));
  // 옆에서 밀려 나오는 창이 열려 있는가 — 화면 안에 들어와 있는 고정 창
  const panelOpen = () => page.evaluate(() => Array.from(document.querySelectorAll('div.fixed.right-0.top-0')).some((el) => el.classList.contains('translate-x-0')));

  if (!(await tapRow('점검고객가'))) fail('휴대폰 — 고객 목록이 보임', '가짜 고객 줄을 못 찾음');
  else {
    await sleep(600);
    let s = await state();
    if (s.id !== 'c-check-1' || !(await panelOpen())) fail('휴대폰 — 줄을 누르면 상세가 열림', `주소 id=${s.id}, 창 열림=${await panelOpen()}`);
    else {
      ok('휴대폰 — 줄을 누르면 상세가 열리고 주소에 건이 붙음');
      await page.keyboard.press('Escape');
      await sleep(1200);
      s = await state();
      if (s.id || (await panelOpen())) fail('휴대폰 — 닫은 상세가 다시 열리지 않음(Esc)', `주소 id=${s.id}, 창 열림=${await panelOpen()}`);
      else ok('휴대폰 — 닫은 상세가 다시 열리지 않음(Esc)');

      await tapRow('점검고객나');
      await sleep(600);
      s = await state();
      if (s.id !== 'c-check-2') fail('휴대폰 — 닫은 뒤 다른 줄 열기', `주소 id=${s.id}`);
      else {
        await page.goBack({ waitUntil: 'networkidle2' }).catch(() => {});
        await sleep(1200);
        s = await state();
        if (s.path !== '/customers' || s.id || (await panelOpen())) fail('휴대폰 — 뒤로 가기 = 상세만 닫힘', `주소 ${s.path} id=${s.id}, 창 열림=${await panelOpen()}`);
        else ok('휴대폰 — 뒤로 가기 = 상세만 닫히고 목록에 남음');
      }
    }
  }

  // ⑤ 옆으로 넘침 · ⑥ 깨짐
  const over = [];
  for (const [url] of PAGES) {
    await open(page, url);
    await sleep(400);
    const m = await page.evaluate(() => ({ w: document.documentElement.scrollWidth, vw: window.innerWidth }));
    if (m.w > m.vw + 1) over.push(`${url}: ${m.w - m.vw}px 넘침`);
    if (await broken(page)) over.push(`${url}: 화면이 깨짐`);
  }
  if (over.length) fail('휴대폰 — 옆으로 넘치지 않음', over.join(' / ')); else ok(`휴대폰 — 옆으로 넘치지 않음 (${PAGES.length}개 화면)`);

  // 휴대폰 알림 카드 (2026-12-04) — 화면 폭 안 · 아래 메뉴를 가리지 않음 · 버튼이 눌림
  await open(page, '/dashboard');
  {
    const bad = [];
    try {
      await page.evaluate(() => window.dispatchEvent(new CustomEvent('mamoru:notice', { detail: { tag: 'check-m-1', title: '점검 매장방문 수리 접수 — 이름이 아주 긴 고객님의 접수 알림입니다', body: '점검손님 매장방문 수리 접수 · 내용이 길어도 화면 밖으로 나가지 않아야 합니다', url: '/repairs' } })));
      await page.waitForSelector('[data-notice-card]', { timeout: 4000 });
      if (process.env.SHOT_DIR) await page.screenshot({ path: process.env.SHOT_DIR + '/notice-mobile.png' });
      const m = await page.evaluate(() => {
        const r = document.querySelector('[data-notice-card]').getBoundingClientRect();
        const nav = Array.from(document.querySelectorAll('nav')).map((n) => n.getBoundingClientRect()).filter((b) => b.width > 0 && b.bottom >= window.innerHeight - 2).sort((x, y) => x.top - y.top)[0];
        const btn = document.querySelector('[data-notice-open]').getBoundingClientRect();
        return { left: r.left, right: r.right, bottom: r.bottom, vw: window.innerWidth, navTop: nav ? nav.top : null, btnH: btn.height, over: document.documentElement.scrollWidth - window.innerWidth };
      });
      if (m.left < 0 || m.right > m.vw) bad.push(`카드가 화면 밖(${Math.round(m.left)}~${Math.round(m.right)} / ${m.vw})`);
      if (m.over > 1) bad.push(`옆으로 ${m.over}px 넘침`);
      if (m.navTop != null && m.bottom > m.navTop + 1) bad.push(`아래 메뉴를 ${Math.round(m.bottom - m.navTop)}px 가림`);
      if (m.btnH < 34) bad.push(`버튼 높이 ${m.btnH}px`);
      await page.evaluate(() => document.querySelector('[data-notice-close]')?.click());
      await sleep(300);
      if (await page.evaluate(() => document.querySelectorAll('[data-notice-card]').length)) bad.push('✕ 로 안 닫힘');
    } catch (e) { bad.push(`카드가 안 뜸: ${String(e).slice(0, 80)}`); }
    if (bad.length) fail('휴대폰 — 알림 카드', bad.join(' / ')); else ok('휴대폰 — 알림 카드: 화면 폭 안 · 아래 메뉴 안 가림 · ✕ 로 닫힘');
  }

  // 휴대폰 수리내역서 버튼 (2026-12-05) — 손가락으로 누를 크기(44px) · 화면 폭 안
  await open(page, '/repairs/r-check-2');
  {
    const bad = [];
    try {
      await page.waitForSelector('[data-inspection-open]', { timeout: 8000 });
      const b = await page.$eval('[data-inspection-open]', (e) => { const r = e.getBoundingClientRect(); return { h: r.height, w: r.width, l: r.left, r: r.right, vw: window.innerWidth }; });
      if (b.h < 44) bad.push(`버튼 높이 ${b.h}px (44 이상이어야 함)`);
      if (b.w < 200) bad.push(`버튼 폭 ${Math.round(b.w)}px (좁음)`);
      if (b.l < 0 || b.r > b.vw) bad.push('버튼이 화면 밖으로 나감');
    } catch { bad.push('수리내역서 버튼이 안 보임'); }
    if (bad.length) fail('휴대폰 — 수리내역서 버튼', bad.join(' / ')); else ok('휴대폰 — 수리내역서 버튼: 높이 44px 이상 · 화면 폭 안');
  }

  // 휴대폰 계약서 작성 — 넘침 없음 · 입력 칸 글자 16px(아이폰 확대 방지) · 서명판이 화면 전체 (2026-11-23 t-261123-sign-ux)
  await open(page, '/contracts/new');
  {
    const bad = [];
    await page.waitForSelector('#ct-phone', { timeout: 8000 }).catch(() => bad.push('입력 칸이 없음'));
    const m = await page.evaluate(() => ({ w: document.documentElement.scrollWidth, vw: window.innerWidth, fs: parseFloat(getComputedStyle(document.getElementById('ct-phone')).fontSize) }));
    if (m.w > m.vw + 1) bad.push(`${m.w - m.vw}px 옆으로 넘침`);
    if (m.fs < 16) bad.push(`입력 칸 글자 ${m.fs}px (16 미만이면 아이폰이 확대)`);
    if (process.env.SCREEN_SHOT_DIR) await page.screenshot({ path: path.join(process.env.SCREEN_SHOT_DIR, 'm_contract_new.png'), fullPage: true });
    await page.click('[data-confirm-check]');
    await page.click('[data-sign-pad="buyer"] [data-sign-open]');
    try {
      await page.waitForSelector('[data-sign-overlay] canvas', { timeout: 3000 });
      const b = await (await page.$('[data-sign-overlay] canvas')).boundingBox();
      if (b.width < 380 || b.height < 500) bad.push(`서명판 ${Math.round(b.width)}×${Math.round(b.height)} — 화면 전체가 아님`);
      if (process.env.SCREEN_SHOT_DIR) await page.screenshot({ path: path.join(process.env.SCREEN_SHOT_DIR, 'm_contract_pad.png') });
      await page.keyboard.press('Escape');
    } catch { bad.push('서명판이 안 열림'); }
    if (bad.length) fail('휴대폰 — 계약서 작성', bad.join(' / ')); else ok('휴대폰 — 계약서 작성: 넘침 없음 · 입력 글자 16px · 서명판 화면 전체');
  }

  if (errors.length) fail('휴대폰 — 화면 오류 없음', [...new Set(errors)].slice(0, 5).join(' / ')); else ok('휴대폰 — 화면 오류 없음');
  await page.close();
}

async function main() {
  if (!CHROME) { console.error('크롬을 찾지 못했습니다. CHROME_PATH 로 위치를 알려 주세요.'); process.exit(2); }
  const db = await startFakeSupabase(FIXTURES, DB_PORT);

  // 운영 값은 전부 가짜로 덮는다 — .env.local 보다 여기 값이 먼저다
  const env = {
    ...process.env,
    TMS_CHECK_DIST: DIST,
    NEXT_PUBLIC_SUPABASE_URL: db.url,
    NEXT_PUBLIC_SUPABASE_ANON_KEY: 'check-anon',
    SUPABASE_SERVICE_ROLE_KEY: 'check-service',
    IMWEB_API_KEY: '', IMWEB_API_SECRET: '',
    LOTTE_API_URL: `${db.url}/none`, LOTTE_CANCEL_API_URL: `${db.url}/none`, LOTTE_TRACK_API_URL: `${db.url}/none`, LOTTE_CLIENT_KEY: '',
    KAKAO_REST_API_KEY: '', MAKE_WEBHOOK_URL: '', MAKE_REPAIR_WEBHOOK_URL: '',
    CRON_SECRET: 'check', BANK_WEBHOOK_SECRET: 'check',
    NEXT_TELEMETRY_DISABLED: '1',
  };
  const next = path.join(APP_DIR, 'node_modules', 'next', 'dist', 'bin', 'next');

  let server;
  let browser;
  let code = 1;
  try {
    if (!SKIP_BUILD || !fs.existsSync(path.join(APP_DIR, DIST, 'BUILD_ID'))) {
      console.log('점검용 빌드를 만드는 중… (1~2분)');
      const b = spawnSync(process.execPath, [next, 'build'], { cwd: APP_DIR, env, encoding: 'utf-8' });
      if (b.status !== 0) { console.error((b.stdout || '').slice(-3000)); console.error((b.stderr || '').slice(-3000)); throw new Error('점검용 빌드 실패'); }
    }
    server = spawn(process.execPath, [next, 'start', '-p', String(APP_PORT)], { cwd: APP_DIR, env, stdio: 'ignore' });
    if (!(await waitForApp(60000))) throw new Error('점검용 서버가 뜨지 않았습니다');

    browser = await puppeteer.launch({ executablePath: CHROME, headless: true, args: ['--no-sandbox'] });
    await pcChecks(browser);
    await mobileChecks(browser);

    const failed = results.filter((r) => !r.pass);
    console.log(`\n화면 점검: ${results.length - failed.length}개 통과 · ${failed.length}개 실패`);
    if (db.writes.length) console.log(`(참고) 점검 중 쓰기 요청 ${db.writes.length}건 — 가짜 서버가 받기만 함: ${[...new Set(db.writes)].join(', ')}`);
    code = failed.length ? 1 : 0;
  } catch (e) {
    console.error('화면 점검을 끝내지 못했습니다:', e.message || e);
    code = 2;
  } finally {
    if (browser) await browser.close().catch(() => {});
    killTree(server);
    await db.close();
  }
  process.exit(code);
}

main();
