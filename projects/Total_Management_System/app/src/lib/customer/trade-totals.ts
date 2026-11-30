/**
 * 고객 한 명의 거래 합계 — 고객 상세 · 고객 미리 보기 창 · 고객 목록 「총구매」 한 곳 기준 (2026-11-30)
 *
 * 전엔 판매(offline_sales)만 세서 복원수리만 맡긴 고객이 「판매 0건 · 매출 0원」, 목록은 「—」로 보였다
 * (목록의 customers.total_spent 칸은 처음 만든 뒤 아무도 채우지 않는 칸).
 *
 * 표시용 합계일 뿐 — 매출 리포트·대시보드 계산과는 별개. 등급(VIP·신규)은 여전히 판매 기준(사장님 11-30).
 * 금액 = 실제로 받은 돈 기준
 *   판매   : 취소·반품 제외, paid_amount
 *   복원수리: 취소 제외(건수), 금액은 입금 확인(paid_at)된 건의 total_amount
 *   아임웹 주문: 입금대기·취소·환불 제외, paid_amount
 *   납품   : 작성중·취소 제외, paid_amount
 */

export interface TradeRows {
  sales?: Array<{ paid_amount: number | null; cancelled_at?: string | null; returned_at?: string | null }>;
  repairs?: Array<{ status: string; total_amount: number | null; paid_at?: string | null }>;
  orders?: Array<{ status: string; paid_amount: number | null }>;
  deliveries?: Array<{ status: string; paid_amount: number | null; cancelled_at?: string | null }>;
}

export interface TradeTotals {
  salesCount: number;
  salesAmount: number;
  repairsCount: number;
  repairsAmount: number;
  ordersCount: number;
  ordersAmount: number;
  deliveriesCount: number;
  deliveriesAmount: number;
  /** 네 가지 거래 건수 합 */
  totalCount: number;
  /** 네 가지 받은 돈 합 */
  totalAmount: number;
}

/** 아임웹 주문 중 거래로 세지 않는 상태 */
export const ORDER_NOT_TRADE = new Set(['pay_wait', 'cancel_pending', 'cancelled', 'refund_request', 'refunded']);
/** 납품 중 거래로 세지 않는 상태 */
export const DELIVERY_NOT_TRADE = new Set(['draft', 'cancelled']);

const n = (v: number | null | undefined) => (typeof v === 'number' && Number.isFinite(v) ? v : 0);

export function tradeTotals(rows: TradeRows): TradeTotals {
  const sales = (rows.sales || []).filter((s) => !s.cancelled_at && !s.returned_at);
  const repairs = (rows.repairs || []).filter((r) => r.status !== 'cancelled');
  const orders = (rows.orders || []).filter((o) => !ORDER_NOT_TRADE.has(o.status));
  const deliveries = (rows.deliveries || []).filter((d) => !d.cancelled_at && !DELIVERY_NOT_TRADE.has(d.status));

  const t = {
    salesCount: sales.length,
    salesAmount: sales.reduce((s, r) => s + n(r.paid_amount), 0),
    repairsCount: repairs.length,
    repairsAmount: repairs.filter((r) => !!r.paid_at).reduce((s, r) => s + n(r.total_amount), 0),
    ordersCount: orders.length,
    ordersAmount: orders.reduce((s, r) => s + n(r.paid_amount), 0),
    deliveriesCount: deliveries.length,
    deliveriesAmount: deliveries.reduce((s, r) => s + n(r.paid_amount), 0),
  };
  return {
    ...t,
    totalCount: t.salesCount + t.repairsCount + t.ordersCount + t.deliveriesCount,
    totalAmount: t.salesAmount + t.repairsAmount + t.ordersAmount + t.deliveriesAmount,
  };
}

/** 요약 칸 밑줄 — 「판매 0 · 복원수리 1」 (0건인 주문·납품은 생략, 판매는 늘 표시) */
export function tradeBreakdown(t: TradeTotals): string {
  const parts = [`판매 ${t.salesCount}`];
  if (t.repairsCount) parts.push(`복원수리 ${t.repairsCount}`);
  if (t.ordersCount) parts.push(`아임웹 ${t.ordersCount}`);
  if (t.deliveriesCount) parts.push(`납품 ${t.deliveriesCount}`);
  return parts.join(' · ');
}

/** 여러 고객 행을 customer_id 별로 묶어 합계 — 목록용 */
export function tradeTotalsByCustomer(
  ids: string[],
  rows: {
    sales: Array<NonNullable<TradeRows['sales']>[number] & { customer_id: string }>;
    repairs: Array<NonNullable<TradeRows['repairs']>[number] & { customer_id: string }>;
    orders: Array<NonNullable<TradeRows['orders']>[number] & { customer_id: string }>;
    deliveries: Array<NonNullable<TradeRows['deliveries']>[number] & { customer_id: string }>;
  },
): Record<string, TradeTotals> {
  const out: Record<string, TradeTotals> = {};
  for (const id of ids) {
    out[id] = tradeTotals({
      sales: rows.sales.filter((r) => r.customer_id === id),
      repairs: rows.repairs.filter((r) => r.customer_id === id),
      orders: rows.orders.filter((r) => r.customer_id === id),
      deliveries: rows.deliveries.filter((r) => r.customer_id === id),
    });
  }
  return out;
}
