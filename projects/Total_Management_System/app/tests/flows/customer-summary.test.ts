import { describe, it, expect } from 'vitest';
import { ctx, jsonReq, idParam } from '../helpers/setup';

/** 4차 6번 — 고객 상세 「판매 N건 · 매출」은 취소·반품 건을 세지 않는다 */
describe('고객 상세 합계', () => {
  it('취소·반품한 판매는 건수와 매출에서 빠지고, 21건이 넘어도 전부 센다', async () => {
    ctx.db.seed('customers', [{ id: 'c1', name: '점검고객', phone: '01000000000' }]);
    const base = { customer_id: 'c1', payment_method: 'cash', payment_status: 'paid', total_amount: 10000, cancelled_at: null as string | null, returned_at: null as string | null };
    const rows = Array.from({ length: 23 }, (_, i) => ({
      ...base, id: `s${i}`, sale_number: `OS-${i}`, sale_date: `2026-10-${String(i + 1).padStart(2, '0')}`, paid_amount: 10000,
    }));
    rows.push({ ...base, id: 'sc', sale_number: 'OS-C', sale_date: '2026-11-10', paid_amount: 999, cancelled_at: '2026-11-11T00:00:00Z' });
    rows.push({ ...base, id: 'sr', sale_number: 'OS-R', sale_date: '2026-11-12', paid_amount: 777, returned_at: '2026-11-13T00:00:00Z' });
    ctx.db.seed('offline_sales', rows);

    const { GET } = await import('@/app/api/customers/[id]/route');
    const res = await GET(jsonReq('/api/customers/c1', 'GET'), idParam('c1'));
    const body = await res.json();
    expect(res.status, JSON.stringify(body).slice(0, 300)).toBe(200);
    expect(body.summary.totalSales).toBe(23);
    expect(body.summary.totalSalesAmount).toBe(230000);
    expect(body.summary.lastSaleDate).toBe('2026-10-23'); // 취소·반품 건의 날짜는 '마지막 거래'가 아니다
    expect(body.sales.length).toBeLessThanOrEqual(20);     // 이력 목록은 최근 20건 그대로
    expect(body.sales.find((s: { id: string }) => s.id === 'sc').cancelled_at).toBeTruthy(); // 화면이 '취소됨'으로 그릴 수 있게
  });
});

/** 2026-11-30 — 복원수리만 맡긴 고객이 「판매 0건 · 0원」, 목록 총구매 「—」로 보이던 문제 */
describe('고객 거래 합계(판매·복원수리·아임웹·납품)', () => {
  function seedMixed() {
    ctx.db.seed('customers', [
      { id: 'c1', name: '수리만고객', phone: '01000000001', customer_type: 'retail', merged_into_id: null, tags: [], created_at: '2026-10-01T00:00:00Z' },
      { id: 'c2', name: '거래없음', phone: '01000000002', customer_type: 'retail', merged_into_id: null, tags: [], created_at: '2026-10-02T00:00:00Z' },
    ]);
    ctx.db.seed('repairs', [
      { id: 'r1', customer_id: 'c1', as_id: 'AS-1', status: 'delivered', total_amount: 20000, paid_at: '2026-10-06T00:00:00Z', created_at: '2026-10-06T00:00:00Z' },
      { id: 'r2', customer_id: 'c1', as_id: 'AS-2', status: 'cancelled', total_amount: 50000, paid_at: null, created_at: '2026-10-07T00:00:00Z' },
      { id: 'r3', customer_id: 'c1', as_id: 'AS-3', status: 'repairing', total_amount: 30000, paid_at: null, created_at: '2026-10-08T00:00:00Z' }, // 미입금: 건수만
    ]);
    ctx.db.seed('orders', [
      { id: 'o1', customer_id: 'c1', imweb_order_no: 'W1', status: 'delivered', paid_amount: 15000, ordered_at: '2026-10-09T00:00:00Z' },
      { id: 'o2', customer_id: 'c1', imweb_order_no: 'W2', status: 'refunded', paid_amount: 99000, ordered_at: '2026-10-10T00:00:00Z' },
    ]);
    ctx.db.seed('deliveries', [
      { id: 'd1', customer_id: 'c1', status: 'shipped', paid_amount: 5000, cancelled_at: null },
      { id: 'd2', customer_id: 'c1', status: 'draft', paid_amount: 7000, cancelled_at: null },
    ]);
  }

  it('고객 상세: 취소·환불·작성중은 빼고, 복원수리 금액은 입금된 것만 — 등급용 판매 합계는 그대로', async () => {
    seedMixed();
    const { GET } = await import('@/app/api/customers/[id]/route');
    const body = await (await GET(jsonReq('/api/customers/c1', 'GET'), idParam('c1'))).json();
    expect(body.summary.totalSales).toBe(0);          // 등급 기준(판매)은 바뀌지 않는다
    expect(body.summary.trade.repairsCount).toBe(2);
    expect(body.summary.trade.repairsAmount).toBe(20000);
    expect(body.summary.trade.ordersCount).toBe(1);
    expect(body.summary.trade.deliveriesCount).toBe(1);
    expect(body.summary.trade.totalCount).toBe(4);
    expect(body.summary.trade.totalAmount).toBe(40000);
  });

  it('고객 목록: 총구매(trade_total)가 고객별로 붙는다', async () => {
    seedMixed();
    const { GET } = await import('@/app/api/customers/route');
    const body = await (await GET(jsonReq('/api/customers?limit=20', 'GET'))).json();
    expect(body.customers, JSON.stringify(body).slice(0, 300)).toBeTruthy();
    const byId = Object.fromEntries(body.customers.map((c: { id: string }) => [c.id, c]));
    expect(byId.c1.trade_total).toBe(40000);
    expect(byId.c1.trade_count).toBe(4);
    expect(byId.c2.trade_total).toBe(0);
  });
});
