import { describe, it, expect } from 'vitest';
import { ctx, jsonReq, idParam } from '../helpers/setup';

/** 2026-12-01 — 납품하던 딜러에게서 사 오는 품목이 있는데 매입처 선택 칸에 안 나오던 문제 (마이그 174 is_supplier) */
describe('매입처로도 쓰는 거래처', () => {
  function seed() {
    const base = { merged_into_id: null, tags: [], created_at: '2026-11-01T00:00:00Z' };
    ctx.db.seed('customers', [
      { ...base, id: 'sup', name: '원래매입처', customer_type: 'supplier', is_supplier: false },
      { ...base, id: 'dl1', name: '사오는딜러', customer_type: 'dealer', is_supplier: true },
      { ...base, id: 'dl2', name: '그냥딜러', customer_type: 'dealer', is_supplier: false },
      { ...base, id: 'rt', name: '소매고객', customer_type: 'retail', is_supplier: false },
    ]);
  }
  const ids = (b: { customers: Array<{ id: string }> }) => b.customers.map((c) => c.id).sort();

  it('매입처 목록: 매입처 유형 + 「매입처로도 씀」 딜러가 함께, 표시 안 한 딜러·소매는 빠짐', async () => {
    seed();
    const { GET } = await import('@/app/api/customers/route');
    const body = await (await GET(jsonReq('/api/customers?type=supplier', 'GET'))).json();
    expect(ids(body)).toEqual(['dl1', 'sup']);
  });

  it('고객 목록 · 딜러 목록에서는 그 딜러가 그대로 나옴(납품에 지장 없음)', async () => {
    seed();
    const { GET } = await import('@/app/api/customers/route');
    const all = await (await GET(jsonReq('/api/customers', 'GET'))).json();
    expect(ids(all)).toEqual(['dl1', 'dl2', 'rt']);
    const dealers = await (await GET(jsonReq('/api/customers?type=dealer', 'GET'))).json();
    expect(ids(dealers)).toEqual(['dl1', 'dl2']);
  });

  it('켜고 끄기: 참/거짓만 저장된다', async () => {
    seed();
    const { PATCH } = await import('@/app/api/customers/[id]/route');
    const on = await PATCH(jsonReq('/api/customers/dl2', 'PATCH', { is_supplier: true }), idParam('dl2'));
    expect(on.status).toBe(200);
    expect(ctx.db.one('customers', 'dl2')?.is_supplier).toBe(true);
    await PATCH(jsonReq('/api/customers/dl2', 'PATCH', { is_supplier: 'yes' }), idParam('dl2'));
    expect(ctx.db.one('customers', 'dl2')?.is_supplier).toBe(false);
    expect(ctx.db.one('customers', 'dl2')?.customer_type).toBe('dealer'); // 유형은 그대로
  });
});
