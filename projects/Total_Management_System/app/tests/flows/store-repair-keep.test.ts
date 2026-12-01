import { describe, it, expect } from 'vitest';
import { ctx, jsonReq, idParam, settle } from '../helpers/setup';

/**
 * 2026-12-01 매장에서 판매하며 가위를 맡아 두고 택배로 돌려보내는 건 (사장님 결정: 직접발송과 같은 흐름 · 접수 알림톡 없음)
 * 실제 사례: 매장 판매(복원수리 2자루)인데 접수 건이 안 생겨 꼬리표를 뽑을 수 없었다.
 */
describe('매장 맡김 — 판매에서 복원수리 접수 만들기', () => {
  const saleBody = (channel: string) => ({
    sale: { customer_name: '점검손님', customer_phone: '01000000000', sale_date: '2026-12-01', sale_channel: channel,
      total_amount: 60000, discount_amount: 0, paid_amount: 60000, payment_method: 'card', payment_status: 'paid' },
    items: [{ product_name: '복원수리 (마모루)', category: 'RS', quantity: 2, unit_price: 10000, total_price: 20000 },
      { product_name: '복원수리 (타사)', category: 'RS', quantity: 2, unit_price: 20000, total_price: 40000 }],
    field_repair: { qty_mamoru: 2, qty_other: 2 },
  });
  const post = async (body: unknown) => {
    const { POST } = await import('@/app/api/sales/route');
    const res = await POST(jsonReq('/api/sales', 'POST', body));
    const j = await res.json();
    expect(res.status, JSON.stringify(j)).toBe(200);
    await settle();
    return j as { repairAsId?: string; repairError?: string; sale: { id: string } };
  };

  it('매장 판매 + 「맡아 둠」 → 직접발송 흐름 접수 · 판매 연결 · 접수 알림톡 없음', async () => {
    const j = await post(saleBody('store'));
    expect(j.repairError).toBeUndefined();
    expect(j.repairAsId).toMatch(/^AS-/);
    const r = ctx.db.rows('repairs')[0];
    expect(r.proceed_type).toBe('직접발송');
    expect(r.status).toBe('repairing');
    expect(r.sale_id).toBe(j.sale.id);
    expect([r.qty_mamoru, r.qty_other]).toEqual([2, 2]);
    expect(r.total_amount).toBe(60000);
    expect(ctx.sent).toEqual([]); // 맡김 확인 알림톡 안 보냄
    expect(String(ctx.db.rows('repair_history')[0].note)).toMatch(/매장에서 맡김/);
  });

  it('출장 판매는 예전대로 — 출장수거 + 맡김 확인 알림톡', async () => {
    await post(saleBody('field'));
    expect(ctx.db.rows('repairs')[0].proceed_type).toBe('출장수거');
    expect(ctx.sent.map((s) => s.template)).toEqual(['as_field_received']);
  });

  it('이미 등록된 판매에 [맡은 가위 접수 만들기] — 자루 수는 판매 줄에서, 두 번은 안 됨, 연락처 없으면 안내', async () => {
    ctx.db.seed('offline_sales', [
      { id: 's1', sale_number: 'OS-20261201-009', customer_name: '점검손님', customer_phone: '01000000000', sale_channel: 'store', payment_status: 'paid', payment_method: 'card', cancelled_at: null, returned_at: null },
      { id: 's2', sale_number: 'OS-20261201-010', customer_name: '번호없음', customer_phone: null, sale_channel: 'store', payment_status: 'paid', cancelled_at: null, returned_at: null },
    ]);
    ctx.db.seed('offline_sale_items', [
      { id: 'i1', sale_id: 's1', product_name: 'Aspell68', category: null, quantity: 1, total_price: 100000 },
      { id: 'i2', sale_id: 's1', product_name: '복원수리 (마모루)', category: 'RS', quantity: 2, total_price: 20000 },
      { id: 'i3', sale_id: 's2', product_name: '복원수리 (마모루)', category: 'RS', quantity: 1, total_price: 10000 },
    ]);
    const { PATCH } = await import('@/app/api/sales/[id]/route');
    const a = await PATCH(jsonReq('/api/sales/s1', 'PATCH', { action: 'create_linked_repair' }), idParam('s1'));
    const aj = await a.json();
    expect(a.status, JSON.stringify(aj)).toBe(200);
    const r = ctx.db.rows('repairs')[0];
    expect([r.qty_mamoru, r.qty_other, r.total_amount, r.proceed_type, r.sale_id]).toEqual([2, 0, 20000, '직접발송', 's1']);
    expect(ctx.sent).toEqual([]);
    const again = await PATCH(jsonReq('/api/sales/s1', 'PATCH', { action: 'create_linked_repair' }), idParam('s1'));
    expect(again.status).toBe(409);
    const noPhone = await PATCH(jsonReq('/api/sales/s2', 'PATCH', { action: 'create_linked_repair' }), idParam('s2'));
    expect(noPhone.status).toBe(400);
    expect(ctx.db.rows('repairs')).toHaveLength(1);
  });

  it('매장 맡김 건은 판매 [고객 수령 완료] 때 같이 닫히지 않는다(가위는 택배로 따로 감)', async () => {
    ctx.db.seed('offline_sales', [{ id: 's3', sale_number: 'OS-20261201-011', customer_name: '점검손님', customer_phone: '01000000000', invoice_number: null, delivered_at: null, cancelled_at: null, review_promised_at: null }]);
    ctx.db.seed('repairs', [{ id: 'r3', as_id: 'AS-20261201-0003', sale_id: 's3', status: 'repairing', proceed_type: '직접발송', invoice_number: null, name: '점검손님', phone: '01000000000', qty_mamoru: 2, qty_other: 0 }]);
    const { PATCH } = await import('@/app/api/sales/[id]/route');
    const res = await PATCH(jsonReq('/api/sales/s3', 'PATCH', { action: 'mark_delivered', mode: 'pickup', repair_ids: ['r3'] }), idParam('s3'));
    await settle();
    expect(res.status).toBe(200);
    expect(ctx.db.one('offline_sales', 's3')!.delivered_at).toBeTruthy();
    expect(ctx.db.one('repairs', 'r3')!.status).toBe('repairing');
  });
});
