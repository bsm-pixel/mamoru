-- 175_purchase_order_shipping_fee.sql — 발주 배송비(별도) (2026-12-01 사장님 승인)
--
-- 매입할 때 배송비가 따로 붙어도 넣을 칸이 없어 메모에 적고 미지급을 손으로 맞췄다.
-- 총액(total_amount) = 품목 합계(부가세 적용) + 배송비. 잔금에도 포함. 제품 매입가(원가)에는 나눠 넣지 않는다.
-- 기존 발주는 0원 — 금액이 바뀌지 않는다.
--
-- 되돌리기: ALTER TABLE purchase_orders DROP COLUMN shipping_fee;  (배송비 넣은 발주가 있으면 총액에서 그만큼 빼야 함)

ALTER TABLE purchase_orders ADD COLUMN IF NOT EXISTS shipping_fee bigint NOT NULL DEFAULT 0;

COMMENT ON COLUMN purchase_orders.shipping_fee IS '배송비(원, 별도) — total_amount 에 포함됨';
