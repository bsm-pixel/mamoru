/**
 * 재고 미사용 제품 — stock_quantity = -1 (TMS 규약, 아임웹 재고 수량관리 OFF · 부자재 등)
 *
 * 2026-12-01 (작업실 58번): 판매 · 납품 · 발주 입고 · 반품 · 교환 · 재고 조정 · 아임웹 주문 동기화가
 * 이 값을 숫자로 보고 더하거나 빼서, 「미사용」이 0 · 1 … 로 바뀌어 재고를 쓰는 제품처럼 보였다.
 * 재고를 움직이는 곳은 모두 먼저 이걸로 확인하고, 미사용이면 재고(stock · raw)와 아임웹 재고를 건드리지 않는다.
 */
export const UNTRACKED_STOCK = -1;

export function isStockUntracked(p: { stock_quantity?: number | null } | null | undefined): boolean {
  return Number(p?.stock_quantity) === UNTRACKED_STOCK;
}
