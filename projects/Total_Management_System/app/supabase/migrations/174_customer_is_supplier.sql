-- 174_customer_is_supplier.sql — 거래처가 「납품처」이면서 「매입처」이기도 할 때 (2026-12-01 사장님 승인)
--
-- 거래처 유형(customer_type)은 하나뿐이라, 납품하던 딜러(예: 클리퍼를 사 오는 최영철 사장님)는
-- 매입처 선택 칸에 안 나왔다. 유형을 매입처로 바꾸면 고객 목록 · 판매 입력에서 빠져 납품을 못 한다.
-- → 유형은 그대로 두고 「매입처로도 씀」 표시만 더한다. 기존 자료는 바뀌지 않는다(기본값 false).
--
-- 되돌리기: ALTER TABLE customers DROP COLUMN is_supplier;  (끄기만 할 거면 화면에서 끄면 됨)

ALTER TABLE customers ADD COLUMN IF NOT EXISTS is_supplier boolean NOT NULL DEFAULT false;

COMMENT ON COLUMN customers.is_supplier IS '유형과 별개로 매입처로도 쓰는 거래처 (매입처 선택 칸에 함께 나옴)';
