import { describe, it, expect } from 'vitest';
import { ctx, jsonReq } from '../helpers/setup';

/** 2026-12-01 — 제품군을 A2 → 피오나로 바꾸면 A2로 저장된 예전 후기가 상세에서 빠지던 문제 */
describe('제품군 이름 바꾸기(후기 같이 옮기기)', () => {
  function seed() {
    ctx.db.seed('products', [
      { id: 'p1', name: 'A2 6.0', product_group: 'A2' },
      { id: 'p2', name: 'A2 5.5', product_group: 'A2' },
      { id: 'p3', name: 'R4', product_group: 'R4' },
    ]);
    ctx.db.seed('reviews', [
      { id: 'v1', product_group: 'A2' },
      { id: 'v2', product_group: 'A2' },
      { id: 'v3', product_group: 'R4' },
      { id: 'v4', product_group: null },
    ]);
  }

  it('묶인 후기 수와, 함께 바꾸는 제품을 뺀 다른 제품 수를 알려 준다', async () => {
    seed();
    const { GET } = await import('@/app/api/products/group/route');
    const one = await (await GET(jsonReq('/api/products/group?group=A2&exclude=p1', 'GET'))).json();
    expect(one).toEqual({ reviews: 2, otherProducts: 1 });
    const both = await (await GET(jsonReq('/api/products/group?group=A2&exclude=p1,p2', 'GET'))).json();
    expect(both).toEqual({ reviews: 2, otherProducts: 0 });
    const none = await (await GET(jsonReq('/api/products/group?group=없는군', 'GET'))).json();
    expect(none).toEqual({ reviews: 0, otherProducts: 0 });
  });

  it('이름을 바꾸면 그 제품군의 제품·후기만 전부 새 이름으로, 다른 제품군·빈 후기는 그대로', async () => {
    seed();
    const { POST } = await import('@/app/api/products/group/route');
    const res = await POST(jsonReq('/api/products/group', 'POST', { from: 'A2', to: '피오나' }));
    const body = await res.json();
    expect(res.status, JSON.stringify(body)).toBe(200);
    expect(body).toMatchObject({ ok: true, products: 2, reviews: 2 });
    const prods = ctx.db.rows('products') as Array<{ id: string; product_group: string | null }>;
    const revs = ctx.db.rows('reviews') as Array<{ id: string; product_group: string | null }>;
    expect(prods.filter((p) => p.product_group === '피오나').map((p) => p.id).sort()).toEqual(['p1', 'p2']);
    expect(prods.find((p) => p.id === 'p3')?.product_group).toBe('R4');
    expect(revs.filter((r) => r.product_group === '피오나').map((r) => r.id).sort()).toEqual(['v1', 'v2']);
    expect(revs.find((r) => r.id === 'v3')?.product_group).toBe('R4');
    expect(revs.find((r) => r.id === 'v4')?.product_group).toBeNull();
  });

  it('빈 이름 · 같은 이름은 거절한다(아무것도 안 바뀜)', async () => {
    seed();
    const { POST } = await import('@/app/api/products/group/route');
    expect((await POST(jsonReq('/api/products/group', 'POST', { from: 'A2', to: '  ' }))).status).toBe(400);
    expect((await POST(jsonReq('/api/products/group', 'POST', { from: 'A2', to: 'A2' }))).status).toBe(400);
    const revs = ctx.db.rows('reviews') as Array<{ product_group: string | null }>;
    expect(revs.filter((r) => r.product_group === 'A2').length).toBe(2);
  });
});
