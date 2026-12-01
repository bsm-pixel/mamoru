# 판매관리 프로세스 흐름도
> 최종 업데이트: 2026-11-12 — 판매 제품 점검·조정 후 재발송(adjust)
> 이전: 2026-10-14 — 판매 합포장(162): 다른 판매의 롯데 송장에 같이 보내기
> 이전: 2026-10-12 — 직접 입력(임시) 품목에 [제품]/[복원수리] 분류 선택 추가
> 이전: 2026-05-26 — Phase G + 자동 후기 요청 정책 정정 (약속 ✓ 만 자동) + autoSendPending amber 시각 신호 + 약속 토글 시안 3 (스위치) 적용

## 2026-12-01 — 매장 맡김(판매에서 복원수리 접수) + 판매 상세 꼬리표

- 전엔 판매에서 복원수리 접수가 생기는 건 **출장 판매 + 「수거했어요」**뿐. 매장 판매로 가위를 맡으면 금액 줄만 남고 접수(AS 번호)가 없어 꼬리표 · 출고 추적이 안 됐다.
- 판매 입력(매장 채널): 「가위를 맡아 두고 택배로 돌려보내요」 체크(기본 꺼짐 — 매장은 당일 수리가 많다) → `createFieldRepairFromSale(kind:'store')`
  = `proceed_type '직접발송'`(택배 반송 흐름, 사장님 결정) · status `repairing` · `sale_id` 연결(매출 이중 집계 없음, 165 규칙) · **접수 알림톡 없음**(사장님 결정). 출장은 그대로(출장수거 + 맡김 확인 알림톡).
- 판매 상세: 「함께 맡은 가위」 줄마다 **[꼬리표]**(가위마다 1장, `RepairTagPrintModal`). 복원수리 줄은 있는데 접수가 없는 판매엔 **[맡은 가위 접수 만들기]**(PATCH `create_linked_repair`, 자루 수는 판매 RS 줄 이름 「복원수리 (마모루/타사)」에서).
- `canHandoverWithSale`: **출장수거만** — 매장 맡김 건은 판매 [고객 수령 완료] 때 같이 닫히지 않는다(손님은 제품만 가져가고 가위는 택배로 따로 감).
- 시험: `tests/flows/store-repair-keep.test.ts` 4개 · check:screen 「판매 상세 [꼬리표]」.

---

## 2026-12-01 — 입고 대기 판매 (176 `offline_sale_items.awaiting_qty`, 사장님 승인)

**원칙: 판매 한 건 = 돈·고객 흐름 + 물건 흐름. 둘을 나눈다** (매입의 「결제와 입고는 독립」과 같은 원칙)
- 주문받는 즉시 판매 등록(매출·미수금·고객 이력). 재고가 모자라면(발주 후 입고 전) 판매 입력이 먼저 묻는다
  「재고가 모자랍니다 — 입고 대기로 등록할까요?」 → 모자란 수량만 `awaiting_qty`, 재고·아임웹은 안 건드림. 닫으면 저장 안 함.
- 전엔 `0 − 1 → 0`으로 잘려 빚이 사라지고, 입고하면 재고가 실제보다 많아졌다(아임웹에도 판매 가능으로 나감).

| 언제 | 입고 대기가 줄어드는 방식 | 재고 · 아임웹 |
|---|---|---|
| 발주 입고 | 받은 수량을 **오래된 입고 대기 판매부터** 채움 | 남는 것만 +. 아임웹은 예약된 물건을 판매 가능으로 한 번도 안 봄 |
| 출고(수동·ALPS 집하·합포장) · 고객 수령 완료 | 남은 입고 대기 전부 | 그때 − |
| 판매 상세 [재고에서 빼기] | 남은 입고 대기 전부(재고 조정 등 발주 아닌 길로 들어왔을 때) | 그때 − |
| 취소 · 반품 | 입고 대기는 지우고, **실제로 뺀 수량(quantity − awaiting)만** 되돌림 | 뺀 만큼만 + |
| 품목 수정(다시 만들기)·교환 | 입고 대기가 남아 있으면 **막음** | — |

- 대상: 재고를 쓰는 제품 · 시리얼을 안 고른 줄 · 판매 입력에서 동의한 줄. 재고 미사용(-1)·시리얼 줄은 해당 없음.
- 표시: 판매 목록 「입고 대기 N」 칩 · 판매 상세 품목 「입고 대기 N개」 · 발주 입고 뒤 「입고 대기 판매로 바로 넘어감: EX9 1개 → OS-…」 안내.
- 코드: `lib/sales/awaiting.ts`(computeBackorder · allocateAwaitingOnReceive · fulfillSaleAwaiting · clearSaleAwaiting).
- 176 SQL 전: 입고 대기로 등록하려 하면 「176번 SQL 먼저」 안내(판매 행을 만들기 전에 막음). 그 밖의 동작은 예전 그대로.
- 시험: `tests/flows/sale-awaiting.test.ts` 15개(아임웹 재고 변화량까지) · check:screen 2개.

---

## 2026-11-12 — 판매 제품 점검·조정 후 재발송 (returns.return_type='adjust', 마이그 없음)

판매 상세 [🛠 점검·조정 후 재발송] → AdjustReturnModal → POST /api/returns (return_type='adjust', 접수 알림톡 없음)
   · 이미 받았어요 = pickup_method '대면수령' + 즉시 PATCH status=inbound
   · 택배로 회수   = '택배수거' → 반품·교환 메뉴 [롯데 반품 수거접수](book-pickup 02) → [입고완료]
   입고(PATCH inbound): **시리얼 반품창고 이동 안 함**(고객 제품, 판매 상태 유지) · 입고 알림톡 없음
   → [재발송 송장 발행] POST /api/returns/[id]/ship — 같은 제품(product_name ×1 (점검·조정)), inbound/inspected 만
        송장은 교환과 같은 칸 exchange_out_invoice_number·exchange_shipped_at (발행 즉시 알림톡 없음)
   → 크론 [3-C] 집하 감지(return_type in exchange,adjust) → exchange_out_notified_at CAS = 발송 ✓ 기록만
- 재고·매출·판매 행 무변경. 판매 상세 「반품 · 교환 · 점검조정」 카드(useSaleReturns)에 이력.
- 🔕 알림톡 없음(2026-11-12 사장님 결정): 드문 불만 건이라 템플릿을 두지 않고, 재발송 후 사장님이 송장번호로 직접 연락. 화면에 「알림톡 없음 — 직접 연락」+[송장번호 복사].

## 2026-10-21 — 납품(B2B) 반품 · 부분반품 (164)
```
납품 상세(출고완료·배송완료) → [반품이 들어왔나요?] → [반품 처리 (전체·일부)]
   ① 품목별 수량 (복원수리·배송비=RS 제외, 회수 대기 중 수량은 빼고)  ② 회수 방법  ③ 사유
   → PATCH /api/deliveries/[id] action='return' → returns 행 생성 (source='delivery', return_type='refund', items jsonb)
      · 롯데 반품수거 접수(기본): 반품 건 생성과 **동시에 ALPS 반품수거(02)** 접수 → status=pickup_scheduled
                           (lib/returns/book-pickup.ts 공용 — 수거지=납품 배송지/거래처 주소, 원송장=납품 송장. 모달에 수거지 표시, 주소 없으면 버튼 비활성)
                           ALPS 실패 → 반품 건은 requested 로 남고 오류 안내 → 반품·교환 메뉴 [롯데 반품 수거접수]로 재시도
                           → 도착 시 [입고완료] → PATCH /api/returns/[id] → applyDeliveryReturn
      · 이미 받았어요(예외): status=inbound 로 생성 → 즉시 applyDeliveryReturn
applyDeliveryReturn (lib/deliveries/apply-return.ts, 입고 시 1회 · returns.applied_at CAS 멱등)
   delivery_items.quantity −n · returned_qty +n · total_price 재계산 → computeDeliveryTotals 로 합계 재계산
   products.return_stock +n (반품창고 — 판매가능·아임웹 불변 → 재고 화면 [재판매]/[불량])
   paid_amount > 새 합계 → paid=합계, 차액 = returns.refund_amount (「환불 필요」 표시, cash_transactions 미기록 — 납품 입금도 미기록이라 일관)
   deliveries.return_status = partial | full, returned_at · recalcOutstanding
```
- **매출은 원래 납품한 달에서 빠진다**(사장님 확정) — 품목·합계 자체를 줄이므로 대시보드 RPC 160·리포트·판매관리 카드·미수금·납품서가 수정 없이 맞는다.
- 수거 접수만 한 상태(반영 전)는 금액·재고 불변 → 그 상태에서 반품 취소는 되돌릴 것 없음. **입고 반영 후 반품 취소는 막음**(서버+화면).
- 거래처 건이라 반품 알림톡(접수·입고) 없음.
- 표시: 전량 반품 = 상태칩·판매관리 행 「반품」(보라), 부분 반품 = 상세 「부분반품」 배지 + 품목 「반품 n (원래 m개)」, 상세 「반품 내역」 카드 → 반품·교환 메뉴 링크. 납품서 출력은 전량 반품된 줄 제외.
- 마이그 164 미실행이면: 상세 반품 내역은 빈 배열(기존 화면 무영향), [반품 처리]는 DB 오류.

## 2026-10-14 — 판매 합포장 (162, `offline_sales.merged_into_sale_id`)
```
원 건(예: 원장)  [택배 발송 (송장 생성)] → 롯데 송장 A
얹는 건(직원들) [다른 송장에 같이 보내기] → 후보 목록(최근 30일·롯데 송장·배송 전·원본만, 같은 주소 > 같은 고객 순)
                → invoice_number=A 복사 + merged_into_sale_id=원 건 (shipped_at 은 NULL 유지)
크론 [3-A]·[3] 이 판매 건마다 송장 A 로 조회 → 건마다 출고완료 + 각자 전화번호로 출고 알림톡 → 배송완료·후기요청도 건마다
```
- 원 건 수동 [출고완료] → 얹힌 건도 함께 출고완료(+알림톡 체크 시 각자 발송) — `PATCH /api/sales/[id]` mark_shipped
- 원 건 송장 취소 → 얹힌 건(배송 전) 송장도 함께 지움 / 얹힌 건 송장 취소 = 「합포장 해제」(ALPS 취소 호출 안 함) — `DELETE /api/sales/[id]/ship`
- 원 건 판매 취소 → 출고 전 얹힌 건 송장·표시 해제 — `PATCH /api/sales/[id]` cancel
- 대상은 롯데(ALPS 추적) 송장만 — 타 택배사면 자동 출고·알림톡이 안 남. 택배 받는 분 = 원 건 고객
- API `/api/sales/[id]/merge-shipment` (GET 정보·후보 / POST 합포장). 납품 합포장(158)과 같은 규칙

## 2026-05-26 후속 — 자동 후기 요청 정책 + 시각 신호 ⭐

### 정책 정정 (사장님 의도)
- **OFF (default)**: 모든 후기 요청 수동만 (자동 발송 안 됨)
- **ON + 카드 약속 ✓**: ALPS 인수자등록(`41`/`45`) 자동 감지 시 알림톡 자동 발송
- **ON + 카드 약속 ✗**: 자동 발송 안 됨 (사장님 수동만)

### 코드 가드 (3채널 일관)
- `api/repair/[id]/route.ts:132` — `if (!data.review_promised_at) allowSend = false`
- `api/cron/track-delivery/route.ts:205` — `if (!sale.review_promised_at) return` (offline_sales)
- `orders` 는 `review_promised_at` 컬럼 미존재 → 약속 가드 적용 안 됨 (아임웹 무인 흐름이라 영향 X)

### 자동 발송 예정 시각 신호 (autoSendPending)

상세 패널 헤더 우측 미니 UI 의 후기 요청 버튼이 5중 조건 충족 시 자동 변형:

## 출고 = 집하 자동 감지 (109, 2026-07-12)

**롯데 기사님이 수거 스캔(ALPS `10` 집하)하면 크론(1시간마다)이 자동으로 출고 처리한다.**

```
송장 생성 → (기사님 방문 대기) → 수거 스캔 → shipped_at 자동 기록 + shipped_source='alps_pickup'
                                              └→ B2C 고객만 sales_shipped 알림톡 → shipped_notified_at
```
- **B2B(dealer/academy)는 알림톡 발송 X** (출고 표시만)
- 이미 배달완료된 건은 알림톡 skip (이미 받은 고객에게 "출고했습니다" 금지)
- 수동 [출고완료] 버튼은 유지 (스캔 누락 시 백업). 조건부 CAS 로 중복 발송 차단
- 토글: `notifications.sales_shipped` (설정 화면에서 켜고 끄기)
- 판정 규칙·함정은 [TMS_FLOW_AUTO_DELIVERY.md](TMS_FLOW_AUTO_DELIVERY.md) 참조 (🚨 `12` 운송장등록을 집하로 오판하면 안 됨)

---

| 조건 | 정상 동작 |
|---|---|
| 글로벌 토글 ON | 1번 필수 |
| 카드 약속 ✓ | `review_promised_at IS NOT NULL` |
| 미발송 | `review_request_sent_at IS NULL` |
| 송장 있음 | `invoice_number IS NOT NULL` (매장수령 제외) |
| 배송중 | `shipped_at IS NOT NULL && delivered_at IS NULL` |

→ 5중 충족 시:
- 버튼 색상: 검정 → amber (`bg-amber-50 + border-amber-200`)
- 라벨: "후기 요청" → "**자동 발송 예정**"
- 아이콘: Send → Clock
- 클릭 시 confirm 가드 (의식적 수동 발송 가능)

### 약속 토글 시안 3 (운영 적용)
iOS 스타일 ON/OFF 스위치 + "리뷰 약속" 라벨 + ON 시 약속 날짜 표시.
스위치 위치 자체로 ON/OFF 1초 인지 + 날짜로 약속 시점 추적.

### 매장 직접수령 처리
- `invoice_number IS NULL` → ALPS 추적 대상 X
- 자동 발송 자체 안 됨 → 사장님 수동 발송만
- 후기 요청 버튼 검정 일반 모드 유지

### .nojekyll 추가 (GitHub Pages 안정성)
- 루트에 `.nojekyll` 빈 파일 추가
- GitHub Pages Jekyll 빌드 완전 스킵 → 정적 파일 직접 서빙
- GitHub 인프라 일시 장애 영향 0

---

## 2026-05-26 — B2C+B2B IA 통합 완료 ⭐⭐⭐

## 2026-05-26 — B2C+B2B IA 통합 완료 ⭐⭐⭐

### 핵심 변경
**`/sales` 페이지가 B2C 판매 + B2B 거래처 매출 통합 진입점** 으로 재설계됨.

**기존**: `/sales` (B2C 만) + `/deliveries` (B2B 전용) 2개 화면 분리
**현재**: `/sales` 가 모든 매출 관리 + `/deliveries` 는 URL 직접 접근만 (B2B 깊은 시야 보존)

### 영역 칩 IA
- `[고객 (default) / 거래처 / 전체]` — 한 클릭으로 영역 전환
- 매출 카드 상단 (고객 B2C + 거래처 B2B 동등 50:50 어두운 카드)
- 통합 목록 (날짜 desc 정렬, 좌측 색 줄로 1초 상태 인지)

### 매출 카드 정의 — 제품/복원수리 분리표기 (2026-06-18)
- **헤드라인 = 제품 매출**(RS 제외) — 대시보드 `salesB2C`/`salesB2B`(RPC 088)와 동일 의미. 보조표기 `+ 복원수리 N원`(작고 흐린 줄).
- 분해 기준: 제품 = `리스트 이번달 합 − RS items 합`, 복원수리 = `offline_sale_items(category='RS') + delivery_items(category='RS')` (해당 화면 입력분 = B/C채널). **제품 + 복원수리 = 리스트 합** 보존.
- 접수시스템(A채널, repairs 테이블)은 판매관리 리스트에 없으므로 카드 보조표기에도 미포함 → 접수 복원수리 전체는 복원수리 메뉴/대시보드에서.
- 매출 쿼리에 `returned_at IS NULL` 추가(반품 제외, 대시보드와 동일). `use-deliveries` 이번주 시작일 KST 로컬 산출(UTC 하루밀림 fix).

### 입력 진입점 통합
- **B2C**: `/sales` 헤더 `[+ 판매 입력]` → `/sales/new`
- **B2B**: `/sales` 헤더 `[+ 거래처 매출]` OR `/deliveries` 헤더 → `/sales/new?mode=b2b` (CreateDeliveryModal 풀스크린)
- `?initial=repair` param 지원 (복원수리 탭 시작)

> **2026-06-01 fix**: B2B 납품서 **편집(DeliveryDetailPanel)** 제품 추가 시 **거래처별 납품명·가격 적용**(생성 모달과 동일: `useCustomerCatalog` → 고객유형 딜러/아카데미 → 기본가). 편집 품목 저장은 **draft 한정**(확정 후엔 재고/미수금 정합성 위해 품목 변경 막고 메모/날짜만). draft 품목 교체 시 총액·공급가·부가세 재계산 + 미수금 델타 조정. 재고는 '확정' 시 현재 품목 기준 차감이라 draft 교체 무영향.

### 시각 시스템 (안 A — 좌측 색 줄 + 우측 도트)

| 색 줄 | 상태 |
|---|---|
| 🟢 green | 판매완료 (B2C 배송완료/매장수령 + B2B 출고+결제완료) |
| 🔴 red | 미결제 (가장 시급) |
| 🟡 yellow | 부분결제 |
| ⚪ gray | 취소 + opacity-50 + line-through |
| ▫️ 투명 | 진행 중 (배송중/출고대기/결제대기) |

| 우측 도트 | 의미 |
|---|---|
| 🟢 green | 배송중 (ALPS 추적 중) |
| 🟠 amber | 출고 대기 / 결제 대기 |

### 라벨 통일 (사장님 결정)
- B2C 판매완료 + B2B 출고+결제완료 = **"판매완료"** 단일 라벨
- `status='settled'` enum 은 legacy (사장님 폐기, UI 에선 "출고완료" 로 표시)
- "마무리" / "정산완료" 표기 폐기

### 자동 배송완료 추적 (2026-05-25 운영)
- `api/cron/track-delivery` Vercel Cron 4시간마다 → ALPS 코드 `41`/`45` → `delivered_at` 자동 기록
- 좌측 색 줄: **투명(진행중) → 초록(판매완료) 자동 전환**
- 사장님 수동 처리 불필요

### 데이터 모델 (분리 유지)
- `offline_sales` (B2C) + `offline_sale_items` + `product_serials`
- `deliveries` (B2B) + `delivery_items` (시리얼 미부여)
- **합집합은 `/sales/page.tsx` useMemo (unifiedItems)** 에서 처리
- 회계 RPC 088 / 시리얼 무결성 / 매출 집계 모두 무영향

### 사장님 채택 디자인 (2026-05-26)
- 매출 카드: **안 3** (어두운 카드 `bg-neutral-900` + 화이트 텍스트 + amber 미수금)
- 목록 카드: **안 A** (좌측 색 줄 + 우측 도트)
- 리뷰 관리: 헤더 우측 compact 모드 (시각 부담 ↓)

상세 박제: [`memory/project_sales_b2c_b2b_unified.md`](../../../C:/Users/user/.claude/projects/c--Users-user-Desktop-mamoru/memory/project_sales_b2c_b2b_unified.md)

---

## 2026-05-18 — 사이드바 IA 정리 (회규 0)

## 2026-05-18 — 사이드바 IA 정리 (회귀 0)

### 변경 사항
1. **사이드바 "판매" 그룹** 5개 → 4개 항목 다이어트:
   - ~~판매 입력~~ → 제거 (CRUD Create 액션을 List 화면 안으로 이동)
   - 판매 조회 → **판매 관리**로 라벨 변경 (실제 화면 기능 = 목록·미수금·취소·준비표 다기능)
   - 빠른 송장 / B2B거래 / 계약서 유지
2. **판매 관리 페이지 우상단 Topbar에 "+ 판매 입력" Primary 버튼** 추가 → 클릭 시 `/sales/new` 이동
3. `/sales/new` 라우트 자체는 유지 → **기존 5개 진입점 회귀 위험 0**:
   - 상담 상세 → "판매 등록" (3곳)
   - 계약서 상세 → "판매 전환" (2곳)

### 사이드 효과
- 모바일 하단 탭바 "판매" 라벨도 자동으로 "판매 관리"로 변경 (NAV_ITEMS flatMap)
- 모바일 더보기 메뉴에서 "판매 입력" 항목 자동 사라짐

### IA 표준 패턴 부합
Gmail "작성" / Notion "+ 새로" / Linear "+ Issue" 처럼 Create 액션은 List 화면의 Primary CTA 위치.

### 핵심 파일
- `lib/utils/constants.ts:36-45` — NAV_GROUPS '판매' 그룹
- `components/layout/sidebar.tsx:78-82` — active 매칭 단순화 (/sales/new 도 부모 active)
- `app/(dashboard)/sales/page.tsx` — Topbar action prop으로 "+ 판매 입력"

### 커밋 `f782f15`

---

## 2026-06-09 — 제품 + 복원수리 혼합 장바구니 통합 (양자택일 모드 제거)

> 출장상담 등에서 **제품 판매 + 복원수리 수거를 한 번에** 입력. 별도 2회 등록 번거로움 제거. 집계는 `category='RS'` 태그 기반 그대로 유지 (사장님 결정: 매출·수량만 기록, A채널 repairs 미생성 → 이중집계 0).

- **B2C `/sales/new`**: 상단 "제품 판매/복원수리" **양자택일 토글 제거**. 좌측에 제품 목록 + **복원수리 입력 카드를 동시 노출**, 우측 한 장바구니에 제품 라인 + "복원수리 (마모루/타사)" 라인 함께 표시. 저장 시 `items = [...제품, ...복원수리(RS)]` 한 번에 전송. 시리얼은 제품 항목에만.
- **B2B 납품 모달(`create-delivery-modal.tsx`)**: "제품 납품/복원수리" 모드 토글 제거 → 한 납품서에 제품 품목 + "복원수리(선택)" 섹션 동시 입력. `default_repair_price` 자동 적용 유지.
- **합계**: 복원수리(RS)는 **VAT 제외** — 공통 헬퍼 `lib/deliveries/totals.ts` `computeDeliveryTotals()` 신설, 납품 POST/PATCH 양쪽 적용(제품만 VAT, RS 무세 가산). 제품 전용·RS 전용은 기존 수치와 동일(하위호환).
- **별도 배송지 (159, 2026-10-10)**: 송장 생성 전 「받는 곳 확인」 모달 — `components/shared/ship-address-modal.tsx` 를 **판매(B2C)·납품(B2B) 공용**으로 쓴다. 사장님 요청: 거래처·고객 등록 주소가 아닌 곳으로 보내는 일이 잦은데, 전엔 고객정보 주소를 고쳤다 되돌려야 했다(정보 오염 + 어디로 갔는지 기록 없음).
  - 선택지 2개: `등록된 주소로 보내기`(기본) / `이번만 다른 주소로 보내기`(다음 우편번호 검색 + 상세주소). **받는 사람 이름·연락처는 바꾸지 않는다**. 고객정보(customers) 주소도 불변
  - 저장: `offline_sales`·`deliveries` 의 `ship_postcode/ship_address_road/ship_address_detail`(마이그 159). 등록 주소로 보내면 NULL 로 정리 → 화면 오표시 방지. 송장 취소 후에도 남아 재발급 때 그대로 미리 채워진다
  - 경로: 판매=`api/sales/[id]/ship` body 의 `ship_*` / 납품=`api/lotte/book` body 의 `shipAddress`
  - 🚨 **ship_* 기록은 송장번호 UPDATE 와 분리**해서 쓴다 — 한 UPDATE 로 묶으면 마이그 159 전 배포 시 ALPS 송장은 발급됐는데 번호가 통째로 유실된다(실측: 마이그 전 PGRST204, 분리하면 송장 저장은 정상)
  - 아임웹 주문(orders)은 주문마다 받는 분 주소가 따로 들어와 대상 아님
- **납품 합포장 (158, 2026-10-07)**: 납품확정·송장 없음 상태의 납품을 **같은 거래처의 기존 송장에 얹어 보내기**(새 송장·롯데 접수 없음). 상세 패널 [송장 생성] 아래에 후보가 있을 때만 `DL-… 송장에 합포장` 버튼이 뜬다(후보 = 같은 customer_id · 송장 있음 · 배송완료 전 · 자기 자신이 얹힌 건이 아님). 얹힌 건은 `merged_into_delivery_id` 로 원 건을 가리키고 송장번호·택배사를 복사 → 상태는 그대로 confirmed(출고대기). 출고완료·배송완료는 크론이 건마다 송장번호로 조회하므로 같은 회차에 함께 넘어간다. 원 건 수동 [출고 완료](다른 택배사·직접전달 포함)도 얹힌 건이 따라가고, 원 건 송장 취소·납품 취소 시 얹힌 건 송장도 지움, 원 건 재발급 시 새 번호로 갱신, 얹힌 건 송장 취소 = 합포장 해제(원 건 무영향). API `merge_shipment`(`app/api/deliveries/[id]`, `lotte/book`), UI `delivery-detail-panel.tsx` `cancelShipmentAction`·`mergeNote`.
- **할인 적용 순서(2026-09-15 fix)**: 할인은 **제품 → 복원수리(RS) 순서로 소진**. 제품에서 다 못 깎으면 남은 금액을 RS 에서 뺀다.
  - 과거 버그: 할인을 제품에만 적용 → **복원수리 전용 납품(제품 0)에 할인을 넣으면 할인이 통째로 유실**되어 `total_amount` 가 할인 전 금액으로 저장됨. 상세·미수금은 할인 전 금액, 목록(`/sales` PC표)은 `total−discount` 로 우연히 맞아 **화면마다 금액이 달라 보였다** (DL-20260914-001 93,000 vs 73,000).
  - 같은 커밋에서 `/sales` PC 표의 납품 행 금액을 `deliveryNet()`(할인 재차감 금지)으로 교체. 판매 행은 `saleNet()`.
  - 🔒 규칙 재확인: **deliveries.total_amount = NET**(할인 반영 완료) · **offline_sales.total_amount = GROSS**(할인 별도 차감). 금액 계산은 항상 `lib/sales/amounts.ts` 헬퍼 경유.
- **편집 버그 fix**: `delivery-detail-panel.tsx` 편집 시 `category` 필드 누락 → RS가 제품으로 둔갑하던 문제 수정(편집 저장에도 category 보존). 판매 편집 모달(`FullEditSaleModal`)은 이미 category 보존 — 변경 없음.
- API(`/api/sales`, `/api/deliveries`)·DB·집계(대시보드/리포트/RPC)는 변경 없음 — 이미 혼합 items 지원.

---

## 이전 업데이트 (2026-05-13)

> 판매 입력 "복원수리" 모드 (3-A) + 거래처 복원수리 기본 단가 (2-E) + 배송비 토글 + RS 제품 숨김 (배포 완료)
> ⚠️ 2026-06-09 통합으로 "복원수리 모드 탭"은 폐지됨 — 아래는 이력 보존용.

## 2026-05-13 후속 (배포됨)
- `/sales/new` 제품 선택 목록에서 `category='RS'` 제품 숨김 + "RS 복원수리" 카테고리 필터 버튼 제거 — 복원수리는 상단 "복원수리" 모드로만 입력. (기존 RS 더미 제품 DB 레코드는 과거 판매 참조용으로 보존)
- `/sales/new` 복원수리 모드에 "배송비 3,000원 포함" 토글 — 켜면 `offline_sale_items` category='RS', product_name='배송비' 로 1행 추가 (복원수리 매출엔 포함, 자루 수엔 제외).
- `/deliveries` "+B2B수리" 의 추가항목·"+배송비 3,000원" 버튼에 `category='RS'` 부여 — 회계 리포트에서 복원수리 매출로 잡히게 (이전엔 category 없어 제품으로 오분류).

## 2026-05-12 — 판매 입력 "복원수리" 모드 (B채널) + 거래처 단가 (C채널 자동 채움)

- `/sales/new` 상단 모드 탭: **제품 판매 / 복원수리**.
  - 복원수리 모드: 좌측에 마모루 가위(기본 1만)/타사 가위(기본 2만) 각각 자루 수 + 단가 입력(조정 가능). 우측 장바구니 카드에 "복원수리 (마모루) ×N자루" / "복원수리 (타사) ×M자루" 라인 + 합계.
  - 저장: `offline_sale_items` category='RS', product_name 고정 "복원수리 (마모루)" / "복원수리 (타사)" → 매출 분류·대시보드 마모루/타사 집계와 호환(`includes('타사')`).
  - B2C 복원수리 입력 경로 완성. B2B 거래처 복원수리는 기존 `/deliveries` "+B2B수리" 모드 사용.
- `customers.default_repair_price` (마이그레이션 079): 거래처별 복원수리 자루당 단가. 고객 상세 화면(딜러/아카데미)에서 입력. `/deliveries` "+B2B수리" 모달에서 거래처 선택 시 단가 자동 채움(없으면 기본 8천원).

## 2026-04-30 (심야 +3) — /deliveries(B2B 거래/납품서)에도 catalog 자동 입력 적용

### 문제
사장님이 074 push 후 "B2B 거래 → 납품서 작성"에서 catalog 등록한 제품을 추가했는데 **모델명(A2-2522-PT)이 그대로** 표시됨. 074에서 /sales/new만 수정하고 /deliveries 누락.

### Fix
`/deliveries/page.tsx`에 동일 패턴 적용:
- `useCustomerCatalog(selectedCustomer?.id)` 호출
- `getPrice(p)` — 1순위 `catalog.unit_price`, 2순위 price_dealer/academy, 3순위 price
- 신규 `getDeliveryName(p)` — 1순위 `catalog.delivery_name`, 2순위 product.name
- `addProduct`에서 두 함수 모두 적용 → cart에 즉시 catalog 이름/가격 표시

### 회귀 안전
- catalog 미등록 제품 → 기존 fallback 그대로
- /sales/new 흐름 0 변경

---

## 2026-04-30 (심야 +2) — B2B 카테고리 동적화 + 거래처별 단가 (074)

### 핵심 변경
사장님 결정: B2B 카테고리(딜러/아카데미/학교/공기관 등)를 설정에서 자유롭게 추가/수정 + 각 거래처 catalog에 **납품가** 등록 → 판매 시 가격까지 자동.

### 마이그 074
- `system_settings`에 `b2b.categories` seed (dealer/academy 기본값, 사장님이 설정에서 추가)
- `customer_product_catalog`에 `unit_price` 컬럼 추가 (거래처별 맞춤 가격)

### B2B 카테고리 동적 관리
**설정 → 고객 관리 → "B2B 납품처 카테고리"**:
- 기본 (is_default=true): dealer, academy — 삭제 차단
- 사장님 추가 가능: school, public, hospital 등
- key (영문) + label (한글) + 아이콘 (8종) + 순서 + 활성 토글
- 추가 시 `/거래처` 페이지 탭 자동 노출

**/거래처 페이지 탭 동적**:
- B2B: 사장님 정의 (settings 기반)
- 매입처(supplier): system 고정 (catalog 흐름 다름)
- 색상: key 해시 기반 deterministic

### 가격 우선순위 (sales/new addToCart)
```
selectedCustomer 있을 때:
  1순위: customer_product_catalog.unit_price (074, 거래처별 맞춤가)
  2순위: product.price_groups[customerType].price (group 단가, 기존)
  3순위: product.price (소매가, 기본)
```

### 납품명 우선순위 (저장 시 product_name)
```
1순위: customer_product_catalog.delivery_name (073)
2순위: getProductDisplayName(product, customerType, priceGroups)
3순위: product.name
```

### catalog UI (3컬럼)
**납품명** / **납품가** / **특징** — 미입력 시 fallback 자동.

### 신규 카테고리 추가 시 사장님 흐름
1. 설정 → 고객 관리 → B2B 카테고리 → "추가" → key='school', label='학교', icon='School'
2. /거래처 → "학교" 탭 자동 노출
3. 거래처 등록 + 납품품목 catalog에 제품 + 납품가 + 납품명 등록
4. 판매 시 자동 적용 → 송장 출력에 박힘

### 회귀 안전
- customer_type DB 값 그대로 (사장님 추가 = 새 값 'school' 등)
- 29곳 hard-coded `customer_type === 'dealer'` 비교 그대로 (점진 helper 통합 별도 task)
- price_groups 그대로 (catalog.unit_price 미등록 시 fallback)
- supplier 흐름 0 변경 (system 고정)
- 070 link / 072 매칭 / 073 catalog (delivery_name) — 모두 영향 0

---

## 2026-04-30 (심야 +1) — B2B 납품처 카탈로그 + 납품명 자동 입력 (073)

### 변경 배경
사장님 결정: 매입처(supplier)에 있는 발주명 시스템을 B2B 납품처(dealer/academy)에 mirror로 복제. dealer A는 "MMR-150 BL", dealer B는 "마모루 150" 등 같은 제품을 납품처마다 다른 이름으로 부름 → 송장에 그 이름이 박혀서 출력.

### 구현
**마이그 073 — `customer_product_catalog` 테이블** (supplier_product_catalog와 별개):
- customer_id × product_id UNIQUE
- delivery_name (송장/명세서 출력용 납품명)
- features (규격/특이사항)

**API**: `/api/customers/[id]/catalog` GET/POST/PATCH/DELETE (supplier API mirror)
**Hook**: `useCustomerCatalog`, `useAddToCustomerCatalog`, `useUpdateCustomerCatalog`, `useRemoveFromCustomerCatalog`
**UI**: `/suppliers` 페이지 dealer/academy 탭에 "납품품목" 섹션 노출 (`CustomerCatalogSection` 컴포넌트)

### 자동 입력 흐름
```
/sales/new — 사장님이 customer 선택
  ↓ useCustomerCatalog(customer.id) fetch
  ↓ catalog에 등록된 product 매핑 (delivery_name)
저장 시 cart.map → offline_sale_items.product_name 결정:
  1순위: catalog.delivery_name (해당 customer의 등록된 납품명)
  2순위: price_groups display_name (customer_type별, 기존 fallback)
  3순위: product.name (기본)
  ↓
INSERT offline_sale_items
  ↓
모든 출력에 자동 반영:
  - 송장 (ALPS goodsName) — ship/route.ts가 product_name 그대로 사용
  - 거래명세서 (ReceiptModal)
  - 준비표 (PrepSheetModal)
```

→ 저장 시점 한 곳만 정확하면 모든 출력에 자동 반영. 송장 인쇄 코드 변경 X.

### 회귀 안전
- supplier 흐름 0 변경 (별도 테이블, 별도 API, 별도 UI)
- catalog 없는 dealer/academy → 기존 fallback (price_groups display_name → product.name)
- retail customer → catalog 미사용
- 이미 저장된 sale → product_name 보존 (catalog 변경되어도 거래 당시 이름 유지)

---

## 2026-04-30 (심야) — 고객 자동 매칭/생성과 판매 흐름 통합

상담/복원수리 접수 시 phone 기준 customer 자동 매칭/생성(`lib/customer/match-or-create.ts`)이 적용되어, **`/sales/new?from_consultation=<id>` 진입 시 SelectedCustomer가 자동 set**:
- 이전: from_consultation의 phone/이름 prefill (검색 단계 필요)
- 지금: consultation에 customer_id 채워져 있으니 SelectedCustomer 정식 연결 → customer_type 기반 가격 자동 적용

같은 고객 customer 상세 페이지에 상담/복원수리/판매 통합 표시.

상세: `docs/TMS_FLOW_CONSULTATION.md` "2026-04-30 심야" 섹션

---

## 2026-04-30 (밤) — 리뷰 진입점 단일화

상담관리 리뷰 연동이 전면 제거되어, **후기 약속/발송은 판매(sale) 또는 복원수리(repair) source에서만** 진행. 사장님이 sale 상세의 ReviewManagementCard에서 review_type을 자유롭게 선택(상담/복원수리/제품구매) → 솔라피 알림톡 정상 발송 → 후기 페이지가 sale_number를 fallback으로 매칭해 정상 동작.

### linkedConsultation 정보 칩 (070 link의 정보 가치 보존)
sale에 source_consultation_id가 있을 때 (출장/매장상담에서 시작된 거래), ReviewManagementCard 위에 작은 정보 칩 표시:
```
이 판매는 출장/매장상담 [CS-...]에서 시작됨
```
클릭 시 원본 상담 상세로 이동. mirror 박스(이전) 제거 — 정보 칩만.

### 양방향 가시화
- sale 상세 → 정보 칩으로 원본 상담 표시
- consultation 상세 → linkedSales 칩으로 후속 판매 표시 (변경 없음)

---

## 출장/매장상담 → 판매 link 인프라 (070, 2026-04-30 추가)

### 핵심 컬럼 — 마이그 070
`offline_sales.source_consultation_id UUID NULL REFERENCES consultations(id)` 추가.
- 있으면(NOT NULL): 이 판매는 출장/매장상담 후속 거래 → ReviewManagementCard가 **mirror 모드**로 전환
- 없으면(NULL): 일반 판매 (워크인, 수동 입력 등) → 기존 카드 동작 그대로
- 부분 인덱스 `idx_offline_sales_source_consultation` (NOT NULL일 때만)

### 1. 상담 → 판매 자동 link (신규 거래)
```
출장/매장상담 상세 (status: confirmed | in_progress | completed)
  → "판매로 처리" CTA (파란 카드, 톡상담 제외)
  → /sales/new?from_consultation={id}
  → 마운트 시 GET /api/consultation/{id} → 고객 정보 prefill
       (customerName, customerPhone, address, customerType)
  → 상단 안내 배너: "출장/매장상담에서 가져옴 · CS-..."
  → 사장님 결제·SKU만 입력 → 저장
  → POST /api/sales body.source_consultation_id 포함
  → INSERT offline_sales(source_consultation_id) → 자동 link
```

### 2. 수동 link (기존 데이터, 사장님 사후 연결)
```
sale 상세 → ReviewManagementCard 아래 작은 텍스트 "🔗 이 판매를 출장/매장상담과 연결"
  → LinkConsultationModal 열기
  → 같은 phone의 출장/매장상담 목록 (톡상담·취소 제외, 최대 10건)
  → 선택 → PATCH /api/sales/{id} { action: 'link_consultation', source_consultation_id }
  → 서버: phone_normalized 일치 검증 (오링크 방지)
  → 성공 → mirror 모드 자동 전환

해제: ReviewManagementCard 아래 "상담 연결 해제" → PATCH action='unlink_consultation'
```

### 3. ReviewManagementCard mirror 모드
| 조건 | 렌더링 |
|------|------|
| `submittedAt` 있음 | "작성 완료" 정적 라벨 (mirror 무시) |
| `linkedConsultation` 있음 (sale only) | **mirror 박스**: "원본 상담 [CS-...]에서 관리 중" + 상담 링크 |
| 그 외 | 기존 약속 토글 + 후기 요청 버튼 |

→ sale의 약속/발송 토글이 사라짐 → 원본 상담 한 곳에서만 관리 → 중복 알림톡 위험 0

### 4. 약속 대기 탭 (`/reviews`) 자동 정리
`/api/reviews/promised`의 offline_sales 쿼리에 `.is('source_consultation_id', null)` 추가.
- link 있는 sale은 약속 대기 탭에서 자동 제외 → 사장님이 같은 거래에 대해 두 행을 보지 않음
- consultation row 1개로 통합 노출

### 5. consultation 상세 — 역방향 linkedSales 노출
`useConsultation` 훅이 `offline_sales WHERE source_consultation_id = id`로 역방향 fetch (최대 5건, 취소 제외).
- 패널: "이 상담으로 판매 처리:" + 녹색 `[OS-...]` 칩 (클릭 → 판매 상세 이동)
- 풀 페이지: 녹색 강조 카드

### 회귀 안전
- link 없는 sale은 동작 변화 0 (모든 신규 prop optional + null 기본값)
- 기존 ReviewManagementCard 사용처 3곳(consultation/repair/sale) 회귀 X — sale만 linkedConsultation 전달
- DB 컬럼 추가만, 기존 데이터 그대로

상세 마이그: `supabase/migrations/070_offline_sales_source_consultation_link.sql`

---

## 리뷰 요청 분기 (2026-04-29 추가)

판매는 이미 수동 트리거(`ReviewRequestModal`) — 067에서 약속 토글 + 작성 자동 매칭 추가:

- `offline_sales.review_promised_at` (신규): 사장님 약속 ✓ 시점
- `offline_sales.review_requested_at` (기존, semantic alias of review_request_sent_at): 알림톡 발송 시점
- `offline_sales.review_submitted_at` (신규): reviews/submit가 sale_number 매칭으로 자동 기록

상세 패널의 기존 후기 요청 버튼은 공용 "리뷰 관리" 카드(`<ReviewManagementCard source="sale" />`)로 교체. `/reviews` "약속 대기" 탭에서 3 source 통합 노출.

---

## 빠른 송장 (2026-04-27 추가)

판매와 무관한 1회성 발송(샘플·간단 AS·거래처 출고·지인 발송 등)을 위해 **저장된 고객 정보로 ALPS 송장만 즉시 발급**하는 화면. 사이드바 '판매' 그룹: 판매 입력 → 판매 조회 → **빠른 송장** → B2B거래 → 계약서.

**핵심 원칙**: 신규 테이블 `manual_invoices`로 분리 → 매출 KPI / 월목표 / B2B 통계 RPC 모두 영향 없음.

```
TMS /manual-invoices 진입
  → CustomerAutocomplete로 기존 고객 검색·선택
  → 주소·연락처 미보유 고객 차단 + 고객 정보 페이지 링크
  → 품목명 직접 입력(50자, ALPS 송장 인쇄 글씨)
  → 배송메시지(선택)
  → "ALPS 송장 발급" → getNextInvoice() + bookShipment()
  → 송장번호 큰 글씨 + 복사 버튼 → ALPS 별도 PC에서 조회·출력
  → 페이지 하단 "오늘 발급한 별도 송장 N건" 미니 리스트 + 인라인 취소
```

**재사용 자산** (수정 없이 호출): `bookShipment()` / `getNextInvoice()` / `cancelShipment()` — `lib/lotte/alps-client.ts` · `<CustomerAutocomplete>` — `components/shared/customer-autocomplete.tsx`

**고객 상세 통합**: 거래 타임라인에 '빠른송장' 배지 항목 추가(취소된 건은 strikethrough + '취소됨'). 고객별 발급 이력은 customer 상세에서 조회.

**알림톡 발송**: v1 제외. 케이스 다양성(샘플/지인/AS/거래처) + 빈도 낮음 + 카카오 검수 오버헤드 감안. 향후 발급 폼에 체크박스 옵션으로 추가 가능 — DB에 `customer_id` `invoice_number` 다 쌓여 있어 데이터 손실 없음.

**파일**: API `/api/manual-invoices` (POST/GET) + `/api/manual-invoices/[id]` (DELETE) / Hook `use-manual-invoices.ts` / 폼 `quick-invoice-form.tsx` / 페이지 `(dashboard)/manual-invoices/page.tsx` / 마이그레이션 `supabase/migrations/066_manual_invoices.sql`

---

### 04-02 추가 기능
- 사이드바: '판매 입력' + '판매 조회' 분리
- 판매 조회: 주간/월간/미수금 통계 카드
- 판매 입력: 제품 목록/검색형 + 판매일 선택 + 수량 직접입력
- 판매 수정: 금액/할인/결제 편집 + 제품 추가/삭제 (내부 취소→재생성)
- 거래명세서: A4 모달 (인쇄 + 이미지 저장)
- 계약서→판매 연결 (contract_id)
- 시리얼 Race Condition 방지 (낙관적 잠금)
- raw_stock B2B 취소 시 복원
- outstanding_balance 할인 반영

---

## 1. 비즈니스 프로세스 흐름

### 오프라인 판매 등록
```
(매장 방문 고객)
  → TMS /sales/new 판매 입력
    → 판매 채널 선택 (오프라인/온라인/톡상담)
    → 고객 검색/선택 (또는 "고객 추가"로 신규 등록)
    → 카테고리별 제품 선택 (BL/TH/LO/SL)
    → 수량/할인/결제방법 입력
    → "판매 등록" → sale_number 자동 채번 (OS-YYYYMMDD-NNN)
  → TMS 재고 자동 차감 (상품별 병렬 처리)
  → 아임웹 재고 자동 차감 (재고 관리 상품만, 병렬)
  → 미결제 시 고객 미수금 자동 반영
```

### 판매 취소
```
(판매 목록 → 모달 또는 상세 페이지)
  → "판매 취소" 클릭 → 취소 사유 입력
  → PATCH /api/sales/[id] action=cancel
    1. 시리얼 복원 (sold → in_stock)
    2. 재고 복원 (products.stock_quantity += qty, 병렬)
    3. 아임웹 재고 동기화 (복원된 수량, 병렬)
    4. 미수금 차감 (미결제/부분결제였던 경우)
    5. cancelled_at / cancelled_reason / cancelled_by 기록
  → 목록에서 취소 건 dim 처리 (opacity-50 + 취소선)
```

### 결제상태 변경
```
(판매 목록 → 모달 또는 상세 페이지)
  → "결제완료로 변경" 클릭
  → PATCH /api/sales/[id] action=update_payment
    → 낙관적 업데이트 (즉시 UI 반영, 서버 실패 시 롤백)
    → 미수금 자동 조정
```

### 고객 유형별 가격 결정
```
고객 선택 시 customer_type 확인
  → dealer:  product.price_dealer > 0 → 딜러가 적용
  → academy: product.price_academy > 0 → 아카데미가 적용
  → 그 외:   product.price → 소매가 적용
장바구니 전체 재계산 (recalcCartPrices)
```

### 결제 유형 / 상태 / 채널
```
결제방식: card(카드) / cash(현금) / transfer(계좌이체) / mixed(복합)
결제상태: paid(결제완료) / unpaid(미결제) / partial(부분결제)
판매채널: offline(오프라인) / online(온라인-아임웹) / talk(톡상담)
```

---

## 2. 시스템 연동 흐름

```
[관리자]
  │
  ▼
[TMS /sales/new] ──POST──→ [/api/sales]
                               │
                               ├──→ [Supabase] offline_sales + offline_sale_items
                               ├──→ [TMS 재고] products.stock_quantity -N (병렬)
                               ├──→ [아임웹 재고] PATCH /v2/shop/products/{no} (병렬)
                               └──→ [미수금] customers.outstanding_balance 업데이트

[TMS /sales 목록] ──클릭──→ [SaleDetailModal 모달]
                               │
                               ├──→ "결제완료로 변경" → PATCH action=update_payment (낙관적)
                               └──→ "판매 취소" → PATCH action=cancel (서버 확인 필수)
                                     └──→ 시리얼 복원 + 재고 복원 + 아임웹 동기화 + 미수금 차감
```

---

## 3. 구현 완료 ✅

| 항목 | 구현 내용 |
|------|-----------|
| API | GET/POST /api/sales + PATCH /api/sales/[id] (목록+등록+취소+상태변경+메모) |
| 페이지 | /sales (목록+모달), /sales/new (입력), /sales/[id] (상세) |
| 판매 상세 모달 | 목록에서 클릭 시 모달로 즉시 조회 + 인라인 액션 (03-22) |
| 판매 취소 | 시리얼/재고/아임웹/미수금 역전 + 취소 사유 기록 (03-22) |
| 결제상태 변경 | 낙관적 업데이트 — 즉시 UI 반영, 서버 후처리 (03-22) |
| 판매 채널 | 오프라인/온라인/톡상담 칩 표시 + 입력폼 선택 (03-22) |
| 고객 | 자동완성 검색 + 신규등록 모달 (매입처 제외) |
| 가격 결정 | 고객 유형별 자동 적용: retail/online→소매가, dealer→딜러가, academy→아카데미가 |
| 재고 연동 | TMS 차감 + 아임웹 자동 동기화 (병렬 처리) |
| 회계 | COGS/마진 분석, 매출 엑셀 내보내기 |
| 미수금 | 미결제 판매 시 고객 outstanding_balance 자동 업데이트 |
| 매입처 드롭다운 | SupplierSelect 컴포넌트 |
| 성능 | SaleRow React.memo, 재고/아임웹 병렬 처리 (03-22) |
| 이카운트 이관 | CSV 분할 업로드 + 일자 정제 + 금액 보정 (03-24) |
| 후기 요청 알림톡 | 판매 상세→후기 요청 버튼→솔라피 알림톡→리뷰 페이지 (04-09) |
| 출고완료 알림톡 | 송장생성→출고완료 2단계 분리, 체크박스로 알림톡 선택 발송 (04-16) |
| 거래명세서 편집 | 미리보기에서 품목명 인라인 수정 + 납품명 자동 적용 (04-16) |
| 제품 일괄 수정 | 테이블 형태 편집 (가격/카테고리/발주명/제품군/순서) (04-16) |
| 제품 그룹핑 | 제품군(대분류)→카테고리(중분류) 2단 그룹 헤더 (04-16) |
| 제품 통합 정렬 | product_group→category→sort_order→name + 설정 연동 (04-16) |
| B2B 수금 처리 | 거래처 미수금 일괄 수금 모달 — 납품+판매 체크 선택 (04-17) |
| 납품서 품목명 편집 | B2B 납품서 미리보기 인라인 수정 + 납품명 자동 적용 (04-17) |
| 거래명세서+납품서 이미지 복사 | 클립보드 PNG 복사 버튼 (04-17) |
| 제품군 필터 칩 | 카테고리 아래 제품군(A1/A2/R1) 2차 필터 (04-17) |
| 정렬/그룹핑 정합성 | Map 기반 그룹핑 + 설정 연동 (제품군순=그룹핑, 기타=플랫) (04-17) |
| 매입처 자동 연결 | 매입품목 추가 시 products.supplier_id 자동 설정 (04-17) |
| 외화 발주 (USD/CNY) | 통화 선택 + 환율 입력 → KRW 자동 환산 (04-17) |
| 발주 부가세 변경 | 확정 후에도 포함/별도/미적용 변경 가능 (04-17) |
| 발주 수량 직접 입력 | 숫자 직접 타이핑 가능 (04-17) |
| 발주 제품 검색 | 제품명/SKU/제품군 실시간 필터 (04-17) |
| 발주 카탈로그 특징 표시 | 매입품목 features를 제품 카드에 표시 (04-17) |
| 리뷰 info API OS-* 대응 | uid가 판매번호(OS-*)일 때 offline_sales fallback 조회 (04-09) |
| 후기 webhook 변수 매핑 | consult_uid/as_uid 추가로 솔라피 템플릿 변수 정상 매핑 (04-09) |
| 판매 수정 시리얼 관리 | 수정 모달에서 시리얼 추가/삭제/변경 + 기존 시리얼 프리필 (04-11) |
| 임시제품 시리얼 | product_id 없는 임시제품에도 시리얼 입력 가능 (04-11) |
| sale_item_id 순서 보장 | insert().select()로 반환 ID 직접 사용 (created_at 순서 불보장 해결) (04-11) |
| 판매조회 취소 필터 | 전체/오늘/미수금 탭에서 취소 건 제외, 취소 탭만 표시 (04-10) |
| 고객 연락처 연동 | 판매 모달에서 customers.phone 최신 표시 (03-24) |
| 연락처 포맷 | 010-1234-5678 하이픈 자동 표시 (03-24) |
| 탭 필터 | 전체/오늘/미수금/취소 탭 바 + 탭별 건수 표시 (03-25) |
| 채널 필터 | 오프라인/온라인/톡상담 칩 필터 (03-25) |
| 기간 필터 | 전체/오늘/이번주/이번달 드롭다운 (03-25) |
| PC 테이블 뷰 | lg 이상 데이터 그리드, 모바일 카드 뷰 자동 분기 (03-25) |
| 임시 제품 입력 | 미등록 제품(빗/소모품) 이름+금액 직접 입력 (03-25) |
| 임시 품목 분류 | [제품] / [복원수리] 토글 — 복원수리 선택 시 `category='RS'` 저장. **선택 안 하면 제품 매출로 잡힌다**(10-12 이전 품목이 그래서 오분류됐음). `/sales/new` + 판매 수정 모달 둘 다 (10-12) |
| 계약서 연결 | offline_sales.contract_id + 신규 계약서 알림 배너 (03-25) |
| DB 030 | offline_sales.contract_id uuid 컬럼 + 인덱스 (03-25) |

### 계약서 시스템 (03-25 리뉴얼)

| 항목 | 구현 내용 |
|------|-----------|
| 목록 탭 재편 | 전체/신규계약/전환완료/취소 + 건수 뱃지 + PC 테이블뷰 (03-25) |
| 고객 필기 캔버스 | HandwritingField — 성함/연락처/주소 S펜/터치 필기 (03-25) |
| 상담자 불러오기 | 오늘 예약 고객 모달 → 정보 자동 기입 + consultation_id 연결 (03-25) |
| 이미지 자동 캡처 | html2canvas → Supabase Storage → image_url 저장 (03-25) |
| 상세 액션 | 판매전환 / 판매전환+알림톡 버튼 + 이미지 열람 링크 (03-25) |
| DB 031 | consultation_id, handwriting 3컬럼, image_url (03-25) |

### 고객 서명 링크 · 이니셜 각인 · 판매 연결 (2026-11-22, DB 172)

```
계약서 작성 → [서명 받는 방법: 이 자리에서 / 고객에게 링크로]
  링크 → 저장하면 POST /api/contracts/[id]/sign-link (sign_token, 한 번 만들면 같은 주소)
       → 상세 「고객 서명 링크」 [보낼 문구 복사] → 톡으로 보냄
       → 고객: page.mamoru.kr/projects/contract/page_sign.html?t=
            GET /api/contracts/public (이름 가림 · 전화/주소 안 보냄 · 문구는 lib/contracts/notice.ts)
            유의사항 동의 (+각인 동의) + 손가락 서명 → POST action=sign (한 번만)
       → status=signed, signed_via=link, terms_agreed_at → 사장님 푸시 (고객 알림톡 없음)
이니셜 각인 체크 → 안내 문구(ENGRAVING_NOTICE) → 문구 지금 적기 / 나중에 받기(engraving_status=pending)
  나중에 → 고객이 같은 링크로 POST action=engraving (pending 일 때 한 번) 또는 직원이 상세에서 적기(PATCH)
[판매 전환] → /sales/new?contract_id= → 고객·제품·할인·결제수단·메모(계약번호·각인) 자동 채움
  판매 저장 → contracts.offline_sale_id 연결 / 판매 취소 → 연결 해제(다시 판매 입력 가능)
제품 고르는 창 → 새 제품 재고(products.stock_quantity), 0개는 「재고 없음」
```
- 같이 고친 옛 문제: 계약서 저장이 customer_id 를 버리던 것, [판매 전환]이 고객·품목을 안 넘기던 것, 계약서→판매 연결이 안 남던 것.
- 점검: `tests/flows/contract-sign-link.test.ts`(14개), 화면 점검 「계약서 — 링크 모드 · 각인 · 재고」「계약서 상세 — 서명 링크 · 각인」.

## 4. 미완료 ❌

| 항목 | 우선순위 |
|------|----------|
| 판매 모달→계약서 작성 CTA | 중간 |
| 판매전환+알림톡 활성화 (템플릿 등록 필요) | 중간 |

### 판매 수정 시 시리얼 관리 (04-11 완료)
```
(판매 조회 → 판매 건 클릭 → 수정 버튼)
  → FullEditSaleModal 열림
    → 각 아이템에 SerialPicker 표시 (기존 시리얼 프리필)
    → 시리얼 추가: 재고 선택 / 직접입력 / 자동생성
    → 시리얼 삭제: 프리필된 시리얼 해제
    → 시리얼 변경: 삭제 + 추가 조합
  → 저장 (rebuild_sale API)
    → 기존 시리얼 in_stock 복원 (원래 창고)
    → 새 시리얼 sold 전환 + sale_item_id 매핑
    → 재고 차감/복원 자동 처리
  → 준비표/시리얼조회 자동 연동
```

### 후기 요청 흐름 (04-09 완료)
```
(판매 상세 페이지)
  → "후기 요청" 버튼 클릭
  → POST /api/reviews/request (sale_id, review_type, subtype)
    → offline_sales에서 고객 정보 조회
    → 리뷰 URL 생성: page_review.html?type=TYPE&uid=OS-XXX&name=NAME&subtype=...
    → Make webhook 발송 (uid, consult_uid, as_uid, review_url 포함)
  → 솔라피 알림톡 발송 (고객에게 리뷰 링크 포함)
  → 고객이 링크 클릭 → page_review.html
    → uid(OS-*)로 /api/reviews/info 조회 (offline_sales fallback)
    → 고객 정보 자동 표시 → 후기 작성 폼
```
