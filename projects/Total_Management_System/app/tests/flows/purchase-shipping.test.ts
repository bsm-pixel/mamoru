import { describe, it, expect } from 'vitest';
import { ctx, jsonReq, idParam } from '../helpers/setup';

/** 2026-12-01 발주 배송비(마이그 175) + 금액 계산 한 곳(po-totals) */
describe('발주 배송비', () => {
  async function create(body: Record<string, unknown>) {
    ctx.db.seed('products', [{ id: 'p1', name: '클리퍼', stock_quantity: 0, raw_stock: 0 }]);
    const { POST } = await import('@/app/api/purchasing/route');
    const res = await POST(jsonReq('/api/purchasing', 'POST', {
      supplier_name: '점검 거래처', order_date: '2026-12-01',
      items: [{ product_id: 'p1', product_name: '클리퍼', quantity: 2, unit_price: 50000 }],
      ...body,
    }));
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    const row = ctx.db.rows('purchase_orders')[0];
    // 실제 DB 기본값(가짜 저장소는 기본값을 안 채운다)
    if (row.status == null) row.status = 'draft';
    if (row.deposit_amount == null) row.deposit_amount = 0;
    return row as Record<string, number | string | null>;
  }
  const patch = async (id: string, body: Record<string, unknown>) => {
    const { PATCH } = await import('@/app/api/purchasing/[id]/route');
    return PATCH(jsonReq(`/api/purchasing/${id}`, 'PATCH', body), idParam(id));
  };

  it('만들 때: 총액·잔금 = 품목(부가세 포함) + 배송비, 공급가액·부가세는 품목만', async () => {
    const po = await create({ vat_type: 'included', shipping_fee: 4000 });
    expect(po.shipping_fee).toBe(4000);
    expect(po.total_amount).toBe(104000);
    expect(po.balance_amount).toBe(104000);
    expect(po.supply_amount).toBe(90909);
    expect(po.vat_amount).toBe(9091);
  });

  it('배송비 0원이면 칸을 아예 안 보낸다(칸 없는 DB에서도 발주가 만들어지게)', async () => {
    const po = await create({ vat_type: 'included' });
    expect('shipping_fee' in po).toBe(false);
    expect(po.total_amount).toBe(100000);
  });

  it('음수 배송비는 거절', async () => {
    ctx.db.seed('products', [{ id: 'p1', name: '클리퍼' }]);
    const { POST } = await import('@/app/api/purchasing/route');
    const res = await POST(jsonReq('/api/purchasing', 'POST', {
      supplier_name: '점검', items: [{ product_id: 'p1', product_name: '클리퍼', quantity: 1, unit_price: 1000 }], shipping_fee: -500,
    }));
    expect(res.status).toBe(400);
  });

  it('배송비만 고치면 총액·잔금이 차액만큼 움직인다(선납 반영)', async () => {
    const po = await create({ vat_type: 'included', shipping_fee: 4000 });
    await patch(po.id as string, { status: 'deposit_paid', deposit_amount: 30000 });
    const res = await patch(po.id as string, { shipping_fee: 6000 });
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    const now = ctx.db.one('purchase_orders', po.id as string)!;
    expect(now.shipping_fee).toBe(6000);
    expect(now.total_amount).toBe(106000);
    expect(now.balance_amount).toBe(76000);
  });

  it('부가세 「별도」 발주의 품목을 고쳐도 부가세 10%와 배송비가 남는다(전엔 부가세가 빠졌다)', async () => {
    const po = await create({ vat_type: 'separate', shipping_fee: 3000 });
    expect(po.total_amount).toBe(113000); // 100,000 + 부가세 10,000 + 배송비 3,000
    const res = await patch(po.id as string, { items: [{ product_id: 'p1', product_name: '클리퍼', quantity: 3, unit_price: 50000 }] });
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    const now = ctx.db.one('purchase_orders', po.id as string)!;
    expect(now.supply_amount).toBe(150000);
    expect(now.vat_amount).toBe(15000);
    expect(now.total_amount).toBe(168000);
  });

  it('부가세 유형을 바꿔도 배송비는 그대로 더해진다', async () => {
    const po = await create({ vat_type: 'included', shipping_fee: 4000 });
    await patch(po.id as string, { vat_type: 'separate' });
    expect(ctx.db.one('purchase_orders', po.id as string)!.total_amount).toBe(114000);
  });

  it('덜 받고 입고 완료해도(받은 수량 기준 총액) 배송비는 포함', async () => {
    const po = await create({ vat_type: 'included', shipping_fee: 4000 });
    await patch(po.id as string, { status: 'ordered' });
    const item = ctx.db.rows('purchase_order_items')[0] as { id: string };
    const res = await patch(po.id as string, { status: 'received', received_items: [{ id: item.id, received_quantity: 1 }] });
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    const now = ctx.db.one('purchase_orders', po.id as string)!;
    expect(now.total_amount).toBe(54000); // 50,000 × 1 + 배송비 4,000
  });

  it('잔금 지불 뒤에는 배송비를 바꿀 수 없다', async () => {
    const po = await create({ vat_type: 'included', shipping_fee: 4000 });
    ctx.db.rows('purchase_orders')[0].balance_paid_at = '2026-12-01T00:00:00Z';
    const res = await patch(po.id as string, { shipping_fee: 9000 });
    expect(res.status).toBe(400);
    expect(ctx.db.one('purchase_orders', po.id as string)!.total_amount).toBe(104000);
  });
});
