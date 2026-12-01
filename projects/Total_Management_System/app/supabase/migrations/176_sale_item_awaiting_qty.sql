-- 176_sale_item_awaiting_qty.sql — 입고 대기 판매 (2026-12-01 사장님 승인)
--
-- 발주만 하고 입고 전인 제품을 주문받는 즉시 판매 등록하면, 재고가 0 아래로 못 내려가 「빚」이 사라지고
-- 입고하면 재고가 실제보다 많아졌다(아임웹에도 판매 가능으로 나감).
-- → 판매 품목에 「아직 재고에서 안 뺀 수량」을 적는다. 발주 입고 때 이 수량부터 채우고, 남는 것만 재고에 더한다.
-- 기존 판매 품목은 0 — 아무것도 바뀌지 않는다.
--
-- 되돌리기: ALTER TABLE offline_sale_items DROP COLUMN awaiting_qty;  (입고 대기 중인 판매가 있으면 먼저 [재고에서 빼기])

ALTER TABLE offline_sale_items ADD COLUMN IF NOT EXISTS awaiting_qty integer NOT NULL DEFAULT 0;

CREATE INDEX IF NOT EXISTS idx_offline_sale_items_awaiting ON offline_sale_items(product_id) WHERE awaiting_qty > 0;

COMMENT ON COLUMN offline_sale_items.awaiting_qty IS '입고 대기 — 판매는 했지만 아직 재고에서 빼지 않은 수량(발주 입고·출고·수령 완료 때 0으로)';
