/**
 * 발주 금액 계산 — 한 곳 (2026-12-01)
 *
 * 전엔 발주 생성 · 부가세 유형 변경 · 품목 수정 · 입고(받은 수량 기준) 4곳이 각자 계산했고,
 * 품목 수정은 부가세 「별도」를 빼먹어 10%가 사라졌다. 배송비(마이그 175)도 여기서 한 번에 더한다.
 *
 *   품목 합계(외화 × 환율 → 원)에 부가세 유형 적용 → itemsTotal
 *   총액 = itemsTotal + 배송비   (배송비는 적은 금액 그대로 — 부가세 포함 금액으로 본다)
 *   공급가액·부가세는 품목 기준 (배송비는 섞지 않는다)
 */
export type PoVatType = 'included' | 'separate' | 'none';

export interface PoTotals {
  supply: number;
  vat: number;
  /** 품목 합계 (부가세 적용 뒤, 배송비 전) */
  itemsTotal: number;
  shippingFee: number;
  /** 총액 = 품목 합계 + 배송비 (purchase_orders.total_amount) */
  total: number;
}

/** 배송비 입력값 정리 — 음수 · 숫자 아님은 0, 원 단위 반올림 */
export function cleanShippingFee(v: unknown): number {
  const n = Number(v);
  return Number.isFinite(n) && n > 0 ? Math.round(n) : 0;
}

/** 옛 발주는 vat_type 이 없고 is_vat_included 만 있다 */
export function poVatType(po: { vat_type?: string | null; is_vat_included?: boolean | null }): PoVatType {
  const t = po.vat_type;
  if (t === 'included' || t === 'separate' || t === 'none') return t;
  return po.is_vat_included === false ? 'none' : 'included';
}

export function poTotals(input: { foreignItemsTotal: number; rate?: number | null; vatType: PoVatType; shippingFee?: unknown }): PoTotals {
  const rate = input.rate && input.rate > 0 ? input.rate : 1;
  const krw = Math.round((input.foreignItemsTotal || 0) * rate);
  let supply: number; let vat: number; let itemsTotal: number;
  if (input.vatType === 'separate') {
    supply = krw; vat = Math.round(krw * 0.1); itemsTotal = krw + vat;
  } else if (input.vatType === 'none') {
    supply = krw; vat = 0; itemsTotal = krw;
  } else {
    supply = Math.round(krw / 1.1); vat = krw - supply; itemsTotal = krw;
  }
  const shippingFee = cleanShippingFee(input.shippingFee);
  return { supply, vat, itemsTotal, shippingFee, total: itemsTotal + shippingFee };
}
