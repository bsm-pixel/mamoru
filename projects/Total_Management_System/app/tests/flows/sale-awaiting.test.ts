import { describe, it, expect, vi, beforeEach } from 'vitest';
import { ctx, jsonReq, idParam, settle } from '../helpers/setup';
import { computeBackorder } from '@/lib/sales/awaiting';

/**
 * 2026-12-01 입고 대기 판매 (마이그 176 offline_sale_items.awaiting_qty)
 * 재고가 모자란 채(발주 후 입고 전) 판매 → 판매는 기록, 모자란 수량은 재고 · 아임웹을 건드리지 않고 기다렸다가
 * 발주 입고 때 그 판매 몫부터 채운다. 아임웹 재고 변화량(+/−)까지 확인한다.
 */
const imweb: Array<[number, number]> = [];
vi.mock('@/lib/imweb/client', async (orig) => ({
  ...(await orig<Record<string, unknown>>()),
  updateImwebStock: vi.fn(async (no: number, delta: number) => { imweb.push([no, delta]); return { ok: true }; }),
}));
beforeEach(() => { imweb.length = 0; });

const P = (over: Record<string, unknown> = {}) => ({ id: 'ex9', name: 'EX9', sku: 'SU005', stock_quantity: 0, raw_stock: 0, imweb_product_no: '777', ...over });
const prod = () => ctx.db.one('products', 'ex9')!;
const items = () => ctx.db.rows('offline_sale_items') as Array<{ id: string; sale_id: string; awaiting_qty?: number; quantity: number }>;
const imwebSum = () => imweb.filter(([n]) => n === 777).reduce((s, [, d]) => s + d, 0);

async function sell(qty: number, opts: { backorder?: boolean; name?: string } = {}) {
  const { POST } = await import('@/app/api/sales/route');
  const res = await POST(jsonReq('/api/sales', 'POST', {
    sale: { customer_name: opts.name || '점검손님', sale_date: '2026-12-01', total_amount: 190000 * qty, discount_amount: 0, paid_amount: 190000 * qty, payment_method: 'cash', payment_status: 'paid' },
    items: [{ product_id: 'ex9', product_name: 'EX9', quantity: qty, unit_price: 190000, total_price: 190000 * qty, ...(opts.backorder ? { backorder: true } : {}) }],
  }));
  const body = await res.json();
  expect(res.status, JSON.stringify(body)).toBe(200);
  await settle();
  return body as { sale: { id: string }; saleNumber: string; awaitingQty: number };
}
async function receive(qty: number, poId = 'po1') {
  ctx.db.seed('purchase_orders', [{ id: poId, po_number: `PO-${poId}`, supplier_name: '최영철', status: 'ordered', total_amount: 125000 * qty, balance_amount: 125000 * qty, deposit_amount: 0, vat_type: 'included', exchange_rate: 1 }]);
  ctx.db.seed('purchase_order_items', [{ id: `${poId}-i`, po_id: poId, product_id: 'ex9', product_name: 'EX9', quantity: qty, unit_price: 125000, total_price: 125000 * qty, received_quantity: null }]);
  const { PATCH } = await import('@/app/api/purchasing/[id]/route');
  const res = await PATCH(jsonReq(`/api/purchasing/${poId}`, 'PATCH', { status: 'received' }), idParam(poId));
  const body = await res.json();
  expect(res.status, JSON.stringify(body)).toBe(200);
  return body as { awaiting: Array<{ sale_number: string; qty: number }> };
}
const salePatch = async (id: string, body: Record<string, unknown>) => {
  const { PATCH } = await import('@/app/api/sales/[id]/route');
  const res = await PATCH(jsonReq(`/api/sales/${id}`, 'PATCH', body), idParam(id));
  await settle();
  return res;
};

describe('입고 대기 계산(computeBackorder)', () => {
  it('모자란 만큼만, 동의한 줄만, 시리얼 줄 · 재고 미사용 제외', () => {
    expect(computeBackorder([{ product_id: 'a', quantity: 3, backorder: true }], { a: 1 })).toEqual([2]);
    expect(computeBackorder([{ product_id: 'a', quantity: 3 }], { a: 1 })).toEqual([0]);                    // 동의 안 함
    expect(computeBackorder([{ product_id: 'a', quantity: 2, backorder: true }], { a: 5 })).toEqual([0]);   // 충분
    expect(computeBackorder([{ product_id: 'a', quantity: 2, backorder: true }], { a: -1 })).toEqual([0]);  // 재고 미사용
    expect(computeBackorder([{ product_id: 'a', quantity: 1, backorder: true, serial_ids: ['s1'] }], { a: 0 })).toEqual([0]); // 시리얼 줄
    // 같은 제품 두 줄: 시리얼 줄 1 + 일반 줄 2, 재고 1 → 일반 줄에 2
    expect(computeBackorder([
      { product_id: 'a', quantity: 1, serial_ids: ['s1'], backorder: true },
      { product_id: 'a', quantity: 2, backorder: true },
    ], { a: 1 })).toEqual([0, 2]);
  });
});

describe('입고 대기 판매 — 재고 · 아임웹', () => {
  it('재고 0에서 판매(입고 대기 동의) → 판매는 기록, 재고 0 그대로, 아임웹 안 건드림', async () => {
    ctx.db.seed('products', [P()]);
    const r = await sell(1, { backorder: true });
    expect(r.awaitingQty).toBe(1);
    expect(items()[0].awaiting_qty).toBe(1);
    expect(prod().stock_quantity).toBe(0);
    expect(prod().raw_stock).toBe(0);
    expect(imweb).toEqual([]);
  });

  it('→ 발주 1개 입고: 손님 몫으로 바로 넘어가 재고 0 · 아임웹 변화 0 · 입고 대기 0 (사장님 질문의 정답)', async () => {
    ctx.db.seed('products', [P()]);
    const r = await sell(1, { backorder: true });
    const rc = await receive(1);
    expect(prod().stock_quantity).toBe(0);
    expect(prod().raw_stock).toBe(0);
    expect(imwebSum()).toBe(0);
    expect(items()[0].awaiting_qty).toBe(0);
    expect(rc.awaiting).toEqual([{ sale_number: r.saleNumber, product_name: 'EX9', qty: 1 }]);
  });

  it('→ 발주 3개 입고: 1개는 손님 몫, 2개만 재고 · 아임웹 +2', async () => {
    ctx.db.seed('products', [P()]);
    await sell(1, { backorder: true });
    await receive(3);
    expect(prod().stock_quantity).toBe(2);
    expect(prod().raw_stock).toBe(2);
    expect(imwebSum()).toBe(2);
  });

  it('일부만 모자람: 재고 1에 3개 판매 → 지금 1개 빼고(아임웹 −1) 2개 입고 대기', async () => {
    ctx.db.seed('products', [P({ stock_quantity: 1, raw_stock: 1 })]);
    await sell(3, { backorder: true });
    expect(prod().stock_quantity).toBe(0);
    expect(items()[0].awaiting_qty).toBe(2);
    expect(imwebSum()).toBe(-1);
  });

  it('오래된 판매부터 채운다: A(1개) · B(2개) 대기 → 2개 입고 → A 0 · B 1, 재고 0', async () => {
    ctx.db.seed('products', [P()]);
    ctx.db.seed('offline_sales', [
      { id: 'sA', sale_number: 'OS-A', cancelled_at: null, returned_at: null, created_at: '2026-12-01T01:00:00Z' },
      { id: 'sB', sale_number: 'OS-B', cancelled_at: null, returned_at: null, created_at: '2026-12-01T02:00:00Z' },
    ]);
    // 판매 품목에는 created_at 칸이 없다(운영 DB 기준) — 순서는 판매의 created_at
    ctx.db.seed('offline_sale_items', [
      { id: 'iB', sale_id: 'sB', product_id: 'ex9', quantity: 2, awaiting_qty: 2 },
      { id: 'iA', sale_id: 'sA', product_id: 'ex9', quantity: 1, awaiting_qty: 1 },
    ]);
    await receive(2);
    expect(ctx.db.one('offline_sale_items', 'iA')!.awaiting_qty).toBe(0);
    expect(ctx.db.one('offline_sale_items', 'iB')!.awaiting_qty).toBe(1);
    expect(prod().stock_quantity).toBe(0);
    expect(imwebSum()).toBe(0);
  });

  it('입고 전에 판매 취소 → 재고 그대로 · 입고 대기 지움 → 나중 입고는 전부 재고 · 아임웹 +1', async () => {
    ctx.db.seed('products', [P()]);
    const r = await sell(1, { backorder: true });
    const c = await salePatch(r.sale.id, { action: 'cancel', reason: '점검' });
    expect(c.status, JSON.stringify(await c.clone().json())).toBe(200);
    expect(prod().stock_quantity).toBe(0);
    expect(items()[0].awaiting_qty).toBe(0);
    expect(imwebSum()).toBe(0);
    await receive(1);
    expect(prod().stock_quantity).toBe(1);
    expect(imwebSum()).toBe(1);
  });

  it('일부 뺀 뒤 취소 → 실제로 뺀 1개만 되돌림(아임웹 +1)', async () => {
    ctx.db.seed('products', [P({ stock_quantity: 1, raw_stock: 1 })]);
    const r = await sell(3, { backorder: true });
    await salePatch(r.sale.id, { action: 'cancel', reason: '점검' });
    expect(prod().stock_quantity).toBe(1);
    expect(prod().raw_stock).toBe(1);
    expect(imwebSum()).toBe(0); // −1 뒤 +1
  });

  it('반품도 실제로 뺀 수량만 되돌림', async () => {
    ctx.db.seed('products', [P({ stock_quantity: 1, raw_stock: 1 })]);
    const r = await sell(3, { backorder: true });
    const ret = await salePatch(r.sale.id, { action: 'return', reason: '점검' });
    expect(ret.status, JSON.stringify(await ret.clone().json())).toBe(200);
    expect(prod().stock_quantity).toBe(1);
    expect(items()[0].awaiting_qty).toBe(0);
  });

  it('발주가 아닌 길로 들어온 뒤 [재고에서 빼기] → 재고 −1 · 아임웹 −1 · 입고 대기 0', async () => {
    ctx.db.seed('products', [P()]);
    const r = await sell(1, { backorder: true });
    ctx.db.one('products', 'ex9')!.stock_quantity = 1; // 재고 조정으로 1개 들어온 상황
    ctx.db.one('products', 'ex9')!.raw_stock = 1;
    const res = await salePatch(r.sale.id, { action: 'fulfill_awaiting' });
    expect(res.status).toBe(200);
    expect((await res.json()).qty).toBe(1);
    expect(prod().stock_quantity).toBe(0);
    expect(imwebSum()).toBe(-1);
    expect(items()[0].awaiting_qty).toBe(0);
  });

  it('입고 대기 남은 채 [고객 수령 완료] → 그때 재고에서 뺀다', async () => {
    ctx.db.seed('products', [P({ stock_quantity: 1, raw_stock: 1 })]);
    ctx.db.seed('offline_sales', [{ id: 'sD', sale_number: 'OS-D', customer_name: '점검', cancelled_at: null, returned_at: null, delivered_at: null, delivery_method: 'pickup' }]);
    ctx.db.seed('offline_sale_items', [{ id: 'iD', sale_id: 'sD', product_id: 'ex9', quantity: 1, awaiting_qty: 1 }]);
    const res = await salePatch('sD', { action: 'mark_delivered', mode: 'pickup' });
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    expect(prod().stock_quantity).toBe(0);
    expect(ctx.db.one('offline_sale_items', 'iD')!.awaiting_qty).toBe(0);
    expect(imwebSum()).toBe(-1);
  });

  it('입고 대기가 남은 판매는 품목 수정(다시 만들기)을 막는다', async () => {
    ctx.db.seed('products', [P()]);
    const r = await sell(1, { backorder: true });
    const res = await salePatch(r.sale.id, { action: 'rebuild_sale', items: [], sale_info: { total_amount: 0, payment_method: 'cash' } });
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatch(/입고 대기/);
  });

  it('동의 없이 재고 0 판매 → 예전처럼(입고 대기 없음) — 화면이 항상 먼저 묻는다', async () => {
    ctx.db.seed('products', [P()]);
    const r = await sell(1);
    expect(r.awaitingQty).toBe(0);
    expect(items()[0].awaiting_qty ?? 0).toBe(0);
  });

  it('재고 미사용(-1) 제품은 입고 대기를 만들지 않고 -1 그대로', async () => {
    ctx.db.seed('products', [P({ stock_quantity: -1 })]);
    const r = await sell(2, { backorder: true });
    expect(r.awaitingQty).toBe(0);
    expect(prod().stock_quantity).toBe(-1);
    expect(imweb).toEqual([]);
  });

  it('재고가 충분하면 입고 대기 없이 평소대로(아임웹 −수량)', async () => {
    ctx.db.seed('products', [P({ stock_quantity: 5, raw_stock: 5 })]);
    const r = await sell(2, { backorder: true });
    expect(r.awaitingQty).toBe(0);
    expect(prod().stock_quantity).toBe(3);
    expect(imwebSum()).toBe(-2);
  });
});
