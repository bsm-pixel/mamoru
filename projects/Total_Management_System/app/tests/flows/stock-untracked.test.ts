import { describe, it, expect } from 'vitest';
import { ctx, jsonReq, idParam, settle } from '../helpers/setup';

/** 작업실 58번 (2026-12-01) — 재고 관리를 꺼 둔 제품(stock_quantity=-1)이 입고·판매·취소·조정 때 숫자로 바뀌던 문제 */
describe('재고 미사용 제품', () => {
  const seed = () => ctx.db.seed('products', [
    { id: 'off', name: '부자재', sku: 'SUP-1', stock_quantity: -1, raw_stock: 0, imweb_product_no: null },
    { id: 'on', name: '블런트 6.0', sku: 'BL-1', stock_quantity: 5, raw_stock: 5, imweb_product_no: null },
  ]);
  const stock = (id: string) => ctx.db.one('products', id)!.stock_quantity;

  it('발주 입고: 미사용은 -1 그대로, 재고 쓰는 제품은 +수량', async () => {
    seed();
    ctx.db.seed('purchase_orders', [{ id: 'po1', po_number: 'PO-1', supplier_name: '점검', status: 'ordered', total_amount: 30000, balance_amount: 30000, deposit_amount: 0, vat_type: 'included', exchange_rate: 1 }]);
    ctx.db.seed('purchase_order_items', [
      { id: 'i1', po_id: 'po1', product_id: 'off', product_name: '부자재', quantity: 3, unit_price: 5000, total_price: 15000, received_quantity: null },
      { id: 'i2', po_id: 'po1', product_id: 'on', product_name: '블런트 6.0', quantity: 2, unit_price: 7500, total_price: 15000, received_quantity: null },
    ]);
    const { PATCH } = await import('@/app/api/purchasing/[id]/route');
    const res = await PATCH(jsonReq('/api/purchasing/po1', 'PATCH', { status: 'received' }), idParam('po1'));
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    expect(stock('off')).toBe(-1);
    expect(ctx.db.one('products', 'off')!.raw_stock).toBe(0);
    expect(stock('on')).toBe(7);
    expect(ctx.db.one('purchase_order_items', 'i1')!.received_quantity).toBe(3); // 받은 수량 기록은 그대로
  });

  it('판매 → 취소: 미사용은 끝까지 -1, 재고 쓰는 제품은 줄었다가 돌아옴', async () => {
    seed();
    const { POST } = await import('@/app/api/sales/route');
    const res = await POST(jsonReq('/api/sales', 'POST', {
      sale: { customer_name: '점검', sale_date: '2026-12-01', total_amount: 20000, discount_amount: 0, paid_amount: 20000, payment_method: 'cash', payment_status: 'paid' },
      items: [
        { product_id: 'off', product_name: '부자재', quantity: 2, unit_price: 5000, total_price: 10000 },
        { product_id: 'on', product_name: '블런트 6.0', quantity: 1, unit_price: 10000, total_price: 10000 },
      ],
    }));
    expect(res.status, JSON.stringify(await res.clone().json())).toBe(200);
    await settle();
    expect(stock('off')).toBe(-1);
    expect(stock('on')).toBe(4);

    const sale = ctx.db.rows('offline_sales')[0];
    const { PATCH } = await import('@/app/api/sales/[id]/route');
    const c = await PATCH(jsonReq(`/api/sales/${sale.id}`, 'PATCH', { action: 'cancel', reason: '점검' }), idParam(sale.id as string));
    expect(c.status, JSON.stringify(await c.clone().json())).toBe(200);
    await settle();
    expect(stock('off')).toBe(-1);
    expect(stock('on')).toBe(5);
  });

  it('재고 조정: 미사용 제품은 안내와 함께 거절, 재고는 그대로', async () => {
    seed();
    const { POST } = await import('@/app/api/inventory/adjust/route');
    const res = await POST(jsonReq('/api/inventory/adjust', 'POST', { product_id: 'off', adjustment_type: 'correction', quantity: 3, reason: '점검' }));
    expect(res.status).toBe(400);
    expect((await res.json()).error).toMatch(/재고 관리를 꺼 둔/);
    expect(stock('off')).toBe(-1);
    expect(ctx.db.rows('stock_adjustments')).toHaveLength(0);
  });
});
