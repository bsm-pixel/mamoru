# 복원수리 프로세스 흐름도
> 최종 업데이트: 2026-11-10 — 우체국 방문접수 자동 예약 / (이전) 2026-10-28 — 접수번호 뒤 4자리 임의 + KST 날짜
>
> **마스터 문서**: [TMS_SYSTEM_ARCHITECTURE.md](TMS_SYSTEM_ARCHITECTURE.md) §3 참조

## 2026-11-22 — 판매와 함께 맡은 가위(`repairs.sale_id`)를 한 번에 건네기

출장에서 제품 판매 + 가위 수리를 함께 받은 건을 손으로 전달할 때, 버튼 한 번으로 두 건이 끝난다.

- **전에는**: 판매 `고객 수령 완료`가 판매만 끝내 수리 건이 「작업완료」에 남았고, 따로 누르면 후기 요청이 판매 1통 + 수리 1통으로 두 번 나갔다.
- **판매 쪽**: `고객 수령 완료` 창에 「함께 맡은 가위 AS-… 도 같이 전달 완료」(기본 켜짐). 누르면 `api/sales/[id]` `mark_delivered`(pickup)가 `repair_ids`를 받아 그 수리 건을 `delivered` + `delivery_method='pickup'`으로 닫고 이력을 남긴다. `as_handed_over`(수리내역 조회)도 같이 나간다.
- **복원수리 쪽**: `직접 수령 (매장 전달)` 창에 「함께 판매한 제품 OS-… 도 같이 수령 완료」(기본 켜짐, 판매가 아직 건네기 전일 때만). 켜면 위와 같은 서버 경로를 탄다.
- **후기 요청은 1통**: 판매 쪽이 보내면(또는 이미 보냈으면) 수리 건의 `review_request_sent_at`을 채워 3시간 뒤 크론이 다시 보내지 않는다. 판매 쪽 발송이 실패하면 표시를 풀어 크론이 대신 보낸다. 판매 쪽 후기 요청이 꺼져 있으면 수리 쪽이 3시간 뒤 보낸다.
- 같이 닫을 수 있는 조건은 한 곳(`lib/repair/transitions.ts` `canHandoverWithSale`): 작업중 · 작업완료 + 송장 없음 + 방문 건 아님. 아직 작업 전인 가위는 창에 「복원수리에 그대로 남습니다」로만 알린다.

## 2026-11-21 — 직접 전달(송장 없이 손으로 건넴): 전달 안내 알림톡 + 후기 요청 3시간 뒤

택배 건(직접발송 · 방문수거 · 출장수거)을 송장 없이 건네면 `다른 처리 방법` → `직접 수령 (매장 전달)` → `delivered` + `delivery_method='pickup'`.

- **전에는**: 출고 알림톡(`as_shipped`)이 안 나가 수리내역서 링크가 고객에게 갈 길이 없었고, 후기 요청은 버튼을 누른 즉시 나갔다.
- **지금**: 버튼을 누르면 `as_handed_over`(직접 전달 완료 · [수리내역 조회] 버튼) 발송 → 후기 요청은 3시간 뒤 크론(`api/cron/repair-visit-remind` [3])이 보낸다. 방문 건 「고객 전달 완료」와 같은 규칙.
- 판정은 서버(`api/repair/[id]` PATCH `isDirectHandover`): `delivered` + `pickup` + 송장 없음 + 수리중/작업완료에서 온 경우만. 송장이 있는 건의 배송완료는 전과 같다.
- 크론 [3] 대상이 `직접방문 + completed` → `pickup + (delivered|completed)` 로 넓어졌다.
- 템플릿 문안 · Make 분기 · 가동 순서: [AS_HANDOVER_ALIMTALK.md](AS_HANDOVER_ALIMTALK.md). 분기를 만들기 전엔 Make 가 신호를 받아도 아무것도 보내지 않는다.

## 2026-11-10 — 출고완료 탭: 최근 30일·최신순·전체기간 검색
- 전: shipped_at 내림차순 + 50건 상한 → 탭 숫자 늘 50(실제 70), 출고일 없는 방문 건이 맨 위, 검색이 50건 안에서만
- 후: 끝난 날(delivered_at ?? shipped_at ?? updated_at) 기준 최근 30일만 최신순, 탭 숫자=실제 건수 (`hooks/use-repair-tabs.ts`)
- 미입금(받을 금액>0·입금 기록 없음) 건은 기간 무관 항상 포함 — 미입금 카드(use-dashboard-stats)와 같은 기준
- 출고완료 탭에서 2글자 이상 검색 → 서버 전체기간 검색(이름·접수번호·전화) `useRepairShippedSearch`

## 2026-11-10 — 우체국 방문접수 자동 예약 (마이그170)
```
방문수거 · 신규접수 → [우체국 수거접수] (상세 검은 버튼 / 목록 '수거접수필요' 탭 빠른 버튼)
  → 확인창(고객·주소·수거일·보관장소 요약) → POST /api/repair/epost-pickup {repair_id}
     · 서울 리전(icn1) 서버 크롬(@sparticuz/chromium) — lib/epost/pickup.ts
     · 잠금: epost_requested_at 조건부 업데이트(3분) — 두 번 클릭·다른 기기 거절
     · 인터넷우체국: 로그인 → 보내는 분=고객(주소찾기·상세주소 그대로 / 'X동 Y호'면 아파트) → 수거일=pickup_date
       → 보관장소=직접입력 delivery_method 문구 그대로 → 모바일영수증 미신청 → 받는 분=기존이력(매장)
       → 물품=불러오기(미용가위) → 목록 정확히 1건 → 주소검증 '모두 정상' → 결제카드검증(1회) → 신청
  → 성공: epost_reservation_no 저장 + intake→pickup_scheduled(입고대기) + 이력 "우체국 방문접수 자동 예약 …"
  → 신청 전 실패: 아무것도 안 바뀜(잠금만 해제), 사유 토스트 → 접힘 [우체국에서 직접 접수했어요] 수동 가능
  → 신청 후 결과 불명: epost_reservation_no='확인필요' (재접수 차단) → 우체국 예약조회 확인 후 [수거접수 완료]
```
- 비밀값: Vercel 환경변수 `EPOST_ID/PW`, `EPOST_CARD_*` (Production, Secret). 원본 `C:\마모루드라이브\ClaudeSecrets\epost-*.env`
- 시험: `GET /api/repair/epost-pickup?as=AS-…` = 신청 직전까지만(DB 변경 없음). 실제 신청은 POST만
- 알림톡 없음(기존 수거접수 완료와 동일). 서버 로그인 시 다른 곳의 우체국 로그인은 풀림(우체국 정책)
- 진행 중 표시는 서버 기록(epost_requested_at 3분) 기준 — 화면 이동·다른 기기에서도 '접수 중', 5초 자동 갱신
- 우체국 예약 취소는 자동 아님 — 복원수리 취소 확인창에 예약번호와 함께 안내
- 순서 SSOT: `.claude/skills/epost-pickup/SKILL.md` / PC 시험판 `tools/epost-pickup/run.mjs`

## 2026-10-28 — 접수번호 형식 `AS-YYYYMMDD-NNNN`
- 뒤 4자리 = 임의(1000~9999), 순번 아님. 이유: ① 그날 몇 번째 고객인지 드러남 ② 수리내역서 링크(`uid=접수번호`)에서 끝자리만 바꿔 남의 내역서를 열 수 있었음(순번 001·002 → 9천 개 중 하나)
- 날짜 = KST (전엔 UTC 로 잘라 오전 9시 전 접수가 전날로 찍힘)
- SSOT `lib/repair/intake.ts generateAsId` (모든 접수 경로가 이 함수만 씀). 겹치면 다시 뽑음(as_id UNIQUE)
- 옛 번호(AS-…-001)는 그대로 유효 · 꼬리표 짧은 표기 AS-1028-4827 (칸 넘치면 글자 자동 축소)

## 2026-10-27 — 출장 현장 맡김 (마이그 165 · 알림톡 문안 [FIELD_REPAIR_ALIMTALK.md](FIELD_REPAIR_ALIMTALK.md))
```
출장 상담 → 계약서 + 현장 결제(카드/입금)
  → /sales/new  제품 + 복원수리(마모루 N · 타사 M) + ☑ 가위를 맡아 가요(기본 켬)
       [저장] 1번
        ├ 판매 offline_sales + RS 줄(category='RS')   ← 돈은 여기만 (매출 B)
        └ repairs 자동 생성: proceed_type='출장수거', sale_id=판매, confirmed_at=지금,
                              판매가 결제완료면 paid_at·payment_method 채움
              → as_field_received 맡김 확인 알림톡 (webhook_field_repair · 미설정이면 미발송)
  → 복원수리 목록 「진행중」(status='repairing' 으로 바로 생성 — 2026-11-12, 입고 확인 단계 없음 · 알림톡 없음)
  → 수리 · 내역서 · [작업완료] · [송장 생성 / 다른 송장에 합포장]
  → 롯데 집하 (크론 [2-A])
       같은 송장에 B2C 판매(미출고) + webhook_field_repair 설정됨
         → 판매도 같은 자리에서 출고 처리(shipped_at CAS, 동기) + combined_shipped 1통
           (발송 실패 시 as_shipped + sales_shipped 2통으로 되돌림)
       그 외 → 기존 as_shipped (판매는 [3-A] 에서 sales_shipped)
```
- **이중 집계 방지**: 연결 건(sale_id 있음)은 A(접수) 매출·자루 합산에서 뺀다 — `get_hub_stats`(165) · `use-dashboard-stats` A 쿼리 2곳 · `reports/summary` A · `bank/deposit` 후보. 건수·작업중 같은 운영 카운트는 그대로.
- 비용안내·입금확인 서버 가드: `api/repair/[id]/notify` 가 sale_id 건의 `as_cost_notice`·`as_payment_confirmed` 를 400 으로 거부.
- 체크 해제 = 지금과 같음(RS 매출 줄만, 복원수리 건 없음) — 현장에서 바로 수리해 건넨 경우.
- 2026-11-09: 판매 채널이 「출장」일 때만 체크박스 표시·접수 생성(화면+서버 api/sales 둘 다). 다른 채널은 「매출만 기록됩니다…」 안내. 화면 문구 '맡김' → '출장 수거'(고객 알림톡 문구는 그대로)
- 2026-11-12: 접수 즉시 '작업중'(진행중 탭)으로 생성. 가위는 이미 사장님 손에 있어 입고대기가 앞뒤가 안 맞음(사장님 지적, 장인욱 건). 옛 입고대기 건용 [입고 확인 · 작업 시작] 버튼·분류(transitions.ts '출장수거'→입고대기)는 안전장치로 남김.
- 2026-11-12: 판매 상세에 「🔗 함께 맡은 가위 AS-…」 카드(useSaleRepairs, /repairs/[id] 링크). 가위가 출고 전인데 판매 [택배 발송] 을 누르면 받는 곳 모달 맨 위에 「같은 상자면 알림톡 1통 — 가위 작업 끝난 뒤 송장 + 복원수리 [다른 송장에 합포장]」 안내(막지 않음). 원인: 장인욱 건에서 판매 화면에 가위가 안 보여 제품만 먼저 출고 → 함께 출고 대신 각각 1통.
- 판매 저장 후 복원수리 생성이 실패하면 판매는 유지하고 화면에 오류 토스트(복원수리 목록에서 직접 확인).
- 아직 안 한 것: 아임웹 주문(orders)과 합포장한 가위는 지금처럼 2통 / 롯데 외 택배사·수동 출고는 개별 알림톡.

## 2026-10-22 — 운영 순서에 맞춤: 비용안내 먼저, 내역서는 출고 전까지 (아래 10-15 의 버튼 순서·경고를 대체)
```
사장님 운영 순서: 입고 → 수량·수리 전 상태 확인 → [입고 & 비용안내] (빠른 입금 — 발송은 입금 후) → 수리 → 수리내역 작성 → 포장·발송
택배 건 · 비용안내 가능 단계 → ② 검은 버튼 = [입고 & 비용안내] (내역서 유무 무관). 내역서는 ①-b 한 줄 「작성/수정」
작업중·작업완료(출고 단계) · 내역서 0건 → ①-b 줄 주황 「미작성 · 출고 알림톡의 수리내역 링크가 비어 보입니다」 (막지는 않음)
[입고 & 비용안내] 확인창의 내역서 경고 삭제 — 비용안내 알림톡엔 버튼이 없다(노션 카탈로그). [수리내역 조회] 링크는 as_shipped 에만
```

## 2026-10-15 — 수리내역서 = 액션 카드로 통합 (v3 그림체 상처맵 P1)
```
택배 건 · 비용안내 가능 단계(intake·pickup_scheduled·picked_up·inspecting) · 내역서 0건
 → ② 검은 버튼 = [수리내역서 작성]  /  [입고 & 비용안내]는 흰 버튼으로 한 칸 아래
   (방문수거 접수처럼 상태전이가 우선이면 검은 버튼=전이, 내역서는 ①-b 줄에서)
내역서 있음 / 그 외 단계 → ①-b 한 줄 「수리내역서 N자루 · 수정 · 고객화면」 (접수 수량과 다르면 n/총 주황)
[입고 & 비용안내] 확인창: 내역서 0건이면 "고객 수리내역 화면이 비어 보입니다" 경고 (막지는 않음)
```
- 모달 SSOT = `sidebar-action-card.tsx` 한 곳 (상세패널 헤더 버튼·`/repairs/[id]` 모바일/PC 2벌 제거)
- 작성 폼: 접수 수량(마모루+타사)만큼 가위 탭 미리 생성 / sessionStorage 초안은 기준 DB(행 id)와 다르면 폐기(오래된 초안이 최신 저장본 덮던 문제)
- 저장 API: 새 행 삽입 성공 후 기존 행 삭제 (전엔 삭제→삽입이라 삽입 실패 시 내역서 증발)
- 요약(`inspection-text.ts`): 플래그(장력·밸런스·날각)는 "N곳" 집계 제외, 가위별 요약엔 짧은 라벨로
- 다음(P2~P4): 가위 종류별 그림체 + 부위 카탈로그 체크 → 고객 페이지 사진1장+그림체+번호 안내, 가위간 스와이프

## 2026-10-19 — 작업완료 · 송장 분리 (출고대기 → 작업완료)

```
진행중(repairing)
 ├ [작업완료]  → ready_to_ship (표시명 「작업완료」, DB 값 그대로)
 └ [송장 생성] 또는 [다른 송장에 합포장]  → invoice_number 만 채움, 상태 유지   ← 순서 자유
          ↓
롯데 기사님 집하 스캔 (크론 track-delivery [2-A], 1시간)
   대상 = 송장 있고 status ∈ {cost_notified, repairing, ready_to_ship}
   → shipped + as_shipped 알림톡 (CAS = 조회 때 상태)
          ↓
배송완료(41/45) → delivered → 후기요청
```
- 송장 생성(`api/repair/[id]/ship` POST)은 **상태를 바꾸지 않는다** (송장 미리 출력 흐름). 취소(DELETE)도 상태 유지, shipped 에서 취소 시만 ready_to_ship
- 수동 [출고완료]: 롯데 외 택배사 송장만 주 버튼. 롯데 송장은 접힘 「기사님 수거 감지가 안 돼요 — 수동 출고완료」 (repairing→shipped 전이 허용)
- 합포장(`merged-ship`): 진행중에서도 가능. 롯데 송장 = 송장만 묶고 수거 감지 때 출고완료+알림톡 / 그 외 = 즉시 shipped+알림톡
- 판매 송장 취소 시 그 송장에 묶인 미출고 복원수리도 송장 해제 (`api/sales/[id]/ship` DELETE)
- 목록 「작업완료」 탭: 롯데 송장 건은 인라인 버튼 없음(자동). 진행중 카드에 미리 뽑은 송장 번호 칩
- 직접방문(송장 없음) 흐름은 변경 없음

## 2026-10-15 — 수리내역서 v3 (그림체 상처 맵 + 확대 사진) — 163

```
검수 폼 (액션카드 [수리내역서 작성])
 ├ 가위 사진 1장: CameraCapture(square·hiRes) → compressImage 1:1 1080 WebP(불가 시 JPEG)
 ├ 확대 사진 0~3장: 갤러리 다중 선택(현미경 앱 촬영분) → 긴 변 1080
 ├ 상처 칩 체크 → diagram_marks (체크 id 배열) · 그림 미리보기 = 고객 화면과 동일 규칙
 └ 추가 안내(선택) → comment
 → POST /api/repair/[id]/inspect (normalizeChecks, zoom_photos ≤3)
 → GET /api/repair/report: v3·diagram·layers·views·wounds 를 서버에서 계산 (문구 SSOT=wound-catalog)
 → page_as_report.html: v3 가위 있으면 스와이프 + 그림(체크 칸만) + 색 네모 목록 + 확대 사진 전체화면
```
- 항목·문구·색 SSOT: `lib/repair/wound-catalog.ts`. 그림: `projects/as/img/diagram/{blunt,thinning,long,slicing}.svg` (+`-blade/-handle.webp`). 기타=블런트 그림
- 그림 로더: `lib/repair/diagram-loader.ts` ↔ page_as_report.html 순수 JS 사본 (수정 시 동기화). 이미지는 data URL 로 박아 html2canvas 저장에도 나옴
- `diagram_marks` NULL = 구 사진핀 내역서 → 고객 화면·수정 모두 기존 그대로. 체크해야 v3 로 전환
- 그림 없는 종류 = 그림 칸 없이 목록만. 준비표 3곳 = `inspectionNote()` 공용
- 미사용 핀 코드 제거: inspection-mark-board · mark-overlay · ment-linkage

## 2026-10-13 — 은행 입금 알림 → 입금확인 자동 (161)
```
우리WON뱅킹 푸시 「[입금] 민세영 220,000원 …계좌 10/13 14:52:18」 (사장님 안드로이드)
 → MacroDroid → POST /api/bank/deposit (x-mamoru-key = env BANK_WEBHOOK_SECRET)
 → lib/bank/woori-deposit.ts 해석 → bank_deposits 기록 (dedupe_key 로 재전송 무시)
 → 입금대기 repairs (paid_at NULL · 취소 아님 · total_amount = 입금액)
     ※ 자동 확정은 cost_notified(입고 & 비용안내) 이후 상태만. 접수·수거 단계 입금 → 확인 필요 푸시
     ├ 이름(공백무시)+총액 정확히 1건 → paid_at·payment_method=transfer (paid_at IS NULL 조건부)
     │    → repair_history 「자동 입금확인」 + as_payment_confirmed 알림톡 + 사장님 푸시(정보성)
     ├ 총액만 맞음 / 이름+총액 2건↑ → 알림톡 X, 푸시 「💰 입금 확인 필요」(수동 입금확인)
     └ 맞는 건 없음(제품·개인 송금) → 기록만 (푸시 X)
```
- 입금확인 알림톡 발송 SSOT = `lib/repair/payment-notify.ts` (수동 PATCH 와 공용)
- 폰이 꺼져 있으면 전달 안 됨 → 기존 수동 [입금확인] 그대로 유지

## 2026-10-08 — 방문 건 전용 흐름 (택배 화면을 빌려 쓰던 것 정리)

- 판별: `직접방문` + 송장 없음 = 손으로 건네고 끝나는 건. 방문 고객이 택배로 보내 달라고 해서 송장을 만들면 자동으로 택배 흐름으로 돌아간다
- 흐름: [방문 확정 · 현장결제] → 수리중 → **[고객 전달 완료]** → 완료 (두 번). 택배 건은 종전 그대로
- [고객 전달 완료]: 수리중·출고대기 → **completed 한 번에**. 서버(`api/repair/[id]` isVisitHandover)가 `delivered_at`·`delivery_method=pickup` 을 채운다. 미입금이면 경고만 하고 허용
- 방문 건에서 숨기는 것: [출고대기] 주 버튼, [송장 미리 생성], 재수거, 비용 카드의 수거비(0원일 때). 접힘 안에 [택배로 보내야 해요 — 송장 생성]만 남김
- 후기 요청: 전달 즉시가 아니라 **3시간 뒤**(`api/cron/repair-visit-remind` [3], 10분 주기, KST 09~21시만, 전달 3시간~3일 사이, CAS 선점·실패 시 해제). 택배 건은 종전대로 배송완료 시점
- 표시: 스텝바 접수·방문·수리·전달(4단계) / 안내문 수리중·전달 대기·전달완료 / 목록 진행중·출고대기 탭 행에 검은 [전달완료] 버튼, 출고완료 탭에 "M/d 전달"·전달완료 배지
- 옛 방식(직접 수령 → 배송완료 → 완료)으로 처리된 방문 건은 "전달완료"로 보이고 [완료]를 누르면 마무리된다
- 미적용: 방문예정 탭 행 버튼(방문 확정은 결제수단 선택이 필요해 상세에서만), 탭·배지 이름 통일(진행중/작업중)

## 2026-10-06 — TMS 「방문 예약 등록」 (전화로 정한 매장 방문을 사장님이 직접 등록)

- 위치: 복원수리 화면 상단 **[방문 예약 등록]** → `components/repairs/visit-booking-modal.tsx`
- 입력: 성함·연락처(기존 고객 검색 가능) / 가위 수(마모루·타사, 소요시간 계산용 기본 1) / 날짜 / 시간(그날 시간표 칩 + 직접 입력) / 메모
- 생성 = **고객 접수와 같은 공용 함수** `lib/repair/intake.ts createRepairIntake(actor)` — 고객 페이지(`api/repair/public/submit`)도 이걸 쓰도록 분리(동작 동일)
  - 🆕 2026-10-08: actor 'admin'(사장님 등록)은 저장 시 **접수확인까지 된 상태**(`confirmed_at`)로 기록 → 등록 즉시 **방문예정 탭**에 뜬다. 고객 접수(actor 'customer')는 종전대로 신규접수 → [접수확인] → 방문예정.
  - 예약번호 AS-… · 고객 자동 연결(신규는 출처 manual) · `as_visit_booked` 알림톡(일정 확인·변경 링크) · 구글 캘린더 · 방문 리마인드 대상
  - actor 'admin' 차이: 이력 "관리자 전화 예약 등록" / **사장님 앱 푸시 없음**(본인 행동, `sendNotification({skipAdminPush})`) / 관리자 메일 없음. 고객 알림톡은 항상 발송
- 시간표·충돌 = 공용 `lib/repair/visit-schedule.ts` (고객 슬롯 `api/repair/public/slots` 와 같은 규칙: 상담 매장/출장(버퍼)/제안 시간/복원수리 방문/시간 차단·매주 반복)
  - 관리자 API `api/repair/visit-booking` GET=시간표(겹치는 일정 이름까지) · POST=등록
  - **충돌 = 경고 후 허용**(사장님 결정): 겹침·휴무·영업시간 밖·지난 시각·같은 날 같은 고객 예약 → 409 `needConfirm` → 확인창 → `force` 재전송. 확인 내용은 수리 메모에 남김
  - 🔒 고객 슬롯 API 는 여전히 `{time, available}` 만 — 다른 고객 이름이 든 겹침 라벨은 관리자 API 에서만
- 같이 고친 것: 고객 슬롯의 "오늘 지난 시간" 판정이 서버(UTC) 시각 기준이라 KST 오전에 지난 시간이 열려 보일 수 있었음 → KST 기준

## 2026-06-09 — B/C채널 복원수리, 제품과 한 화면에서 함께 입력 (양자택일 모드 제거)

출장상담 등에서 제품 판매 + 복원수리를 **한 번에** 입력. 집계(A+B+C, category='RS')는 그대로 — 매출·수량만 기록(물리 파이프라인 A채널 repairs 미생성, 이중집계 0).

- **B채널 (`/sales/new`)**: "제품 판매/복원수리" 토글 폐지. 제품 목록과 **복원수리 입력 카드를 동시 노출**, 한 장바구니에 제품+RS 함께 저장. (마모루/타사 분류·배송비 정책 동일)
- **C채널 (`/deliveries` 납품 모달)**: "제품 납품/복원수리" 토글 폐지. 한 납품서에 제품 + 복원수리(선택) 동시. RS는 **VAT 제외**(`lib/deliveries/totals.ts` `computeDeliveryTotals`).
- 편집 fix: `delivery-detail-panel` 편집 시 category 보존(RS 둔갑 방지). 상세: [TMS_FLOW_SALES](TMS_FLOW_SALES.md) 2026-06-09 항목.

## 2026-05-29 — 수리내역서 v2 (디지털 핀 마킹) ⭐ 박제

검수(수리내역서 작성)를 7항목 체크리스트 → **가위 사진 위 디지털 핀 마킹**으로 전환. 디자인모니터(`/design-lab`) 좌/우 실시간 데모로 확정 후 라이브 승격.

- **입력(`components/repairs/inspection-form.tsx`)**: 가위별 탭. 사진 촬영 → 위치형 핀(무뎌짐=드래그 선 / 찍힘·부품 문제·스토퍼 문제=탭 점 ✓꼭지점 / 빗살 손상=틴닝만) + 플래그(장력조절 필요·밸런스 불균형·날각 문제 = 우측 상단 표기). 가위별 **진단 및 내역(comment)** + **핀/플래그 선택 시 멘트 자동삽입**(`components/repairs/ment-linkage.ts`, 공통/종류별 문구 = `lib/repair/comment-presets.ts`).
- **저장**: `repair_inspections.photo_marks`(jsonb)에 점/선(x2,y2)/플래그(flag:true) 한 배열로. 가위별 멘트 = `repair_inspections.comment`(마이그레이션 **097**). 7항목 컬럼(blade_*/comb/tension/parts/stopper)은 비파괴 보존(미사용).
- **고객(`projects/as/page_as_report.html`)**: 가위 사진 위 점(✓)·선·플래그 오버레이 + 가위별 "진단 및 내역"(항목별 `–`). 구 데이터 `repairs.admin_note`는 "추가 안내"로 하위호환.
- **버그 fix(동반)**: 모바일 카메라 촬영 후 dialog 임의 close로 목록 튕기던 문제 → `components/ui/modal.tsx` `preventAutoClose` 가드. 검수 화면 모바일 가로 차단 오버레이("세로로 돌려주세요").
- 공용 컴포넌트: `inspection-mark-board.tsx`(편집·controlled), `mark-overlay.tsx`(읽기전용), `inspection-marks.ts`(유형/색/타입).
- 관련 메모리: [[reference_repair_inspection_v2]]

## 2026-05-19 — 복원수리 매출 집계 기준 (회계 vs 대시보드) ⭐ 박제

복원수리 매출은 **A 접수(repairs) + B 판매RS(offline_sale_items) + C 납품RS(delivery_items)** 3채널 합산.
B·C는 두 화면 완전 동일. **A채널만 화면 목적에 따라 기준이 다름** (의도된 설계, 사장님 결정 2026-05-19):

| 구분 | 복원수리 대시보드 `/repairs` | 회계 `/reports` |
|---|---|---|
| **목적** | 이번달 들어온 일감 (운영 현황) | 실제 받은 돈 (재무) |
| **A채널 시점** | 접수 발생 (`created_at`) — 미입금 포함 | 입금 완료 (`paid_at`) |
| **A채널 금액** | `total_amount` 안분 (실제청구액) | `total_amount` (실제청구액) |

→ **금액 계산식은 통일**(실제청구액 = 수리비+배송비+가공비), **시점만 다름**. 두 화면 숫자가 약간 다른 건 정상 (미입금/시점차 = 대시보드엔 포함, 회계엔 미포함).

### A채널 마모루/타사 안분 (2026-05-19, `088` RPC + use-dashboard-stats)
- `repairs.total_amount`(건당 합산값)를 단가 비중으로 마모루/타사 분리:
  - 마모루분 = `ROUND(total_amount × (qty_mamoru×10000) / (qty_mamoru×10000 + qty_other×20000))`
  - 타사분 = `total_amount − 마모루분` (반올림 잔액 흡수 → 분리합 = total_amount 정확)
- **이전(080)은 고정단가**(자루×만원)였음 → 배송비·날변형 가공비 누락. 안분으로 실제청구액 반영.
- qty 수정 시 `calcTotalCost`(repair-detail-card)가 `total_amount` 자동 재계산 → 대시보드·회계 즉시 반영.
- 자루 수(count)는 그대로 `qty_mamoru + qty_other` (배송비 무관).
- 수정 파일: `use-dashboard-stats.ts`(/repairs), `088_hub_stats_repair_amount_prorate.sql`(/dashboard 허브 RPC). 회계 `summary/route.ts`는 원래 total_amount라 변경 없음.

## 2026-05-13 후속 — 배송비 처리
- 복원수리 입력 시 "배송비 3,000원" 항목(`/sales/new` 복원수리 모드 토글 / `/deliveries` "+B2B수리" 버튼)은 `category='RS'`, product_name='배송비' 로 저장.
- 배송비는 **복원수리 매출 금액엔 포함** (접수시스템 `repairs.shipping_fee` 와 정책 통일), **"자루 수" 카운트에선 제외** — 대시보드/회계/RPC 080 의 자루 합산 서브쿼리에 `product_name <> '배송비'`.

## 2026-05-12 — 복원수리 매출 3채널 통합 + 입력 경로 정리

복원수리 매출이 3개 채널에서 발생 → 대시보드·회계 모두 통합 집계:
- **A채널 (접수시스템 `repairs`)**: 고객이 접수페이지로 가위 보냄 → 입고·검수·수리·출고. 단가는 마모루 1만 / 타사 2만 고정(대시보드) 또는 service_cost+shipping_fee 실제 금액(회계, paid_at 기준).
- **B채널 (판매시스템 `offline_sale_items` category='RS')**: 매장에서 즉석 복원수리 판매. 입력: `/sales/new` "복원수리" 모드 (마모루 N자루 / 타사 M자루 + 단가, 기본 1만/2만). product_name 고정 "복원수리 (마모루)" / "복원수리 (타사)" → `includes('타사')` 로 마모루/타사 분류. parent 판매의 customer_type 이 dealer/academy 면 B2B 버킷으로.
- **C채널 (납품 `delivery_items` category='RS')**: B2B 거래처 복원수리. 입력: `/deliveries` "+B2B수리" 모드. 마모루/타사 구분 없음(자루당 거래처 단가). 거래처 마스터의 `default_repair_price` 가 있으면 거래처 선택 시 단가 자동 채움(없으면 기본 8천).
- 대시보드 `monthRepairAmount` = A + B + C 전체, `monthRepairCount` = 세 채널 자루(quantity) 합. `monthRepairMamoru/Other` = A + B채널 B2C분, `monthRepairB2B` = B채널 B2B분 + C채널 전체.
- 회계 리포트(2-D): `repair_sales.total` = A(repairs, paid_at, 실제금액) + B(offline RS) + C(delivery RS), 채널별 분해 표시.
- 거래처 단가: `customers.default_repair_price` (마이그레이션 079). 고객 상세 화면(딜러/아카데미)에서 입력.

## 2026-04-30 (심야) — 고객 자동 매칭/생성

복원수리 접수 시 phone 기준 자동 매칭/생성:
- `/api/repair/public/submit` (고객 폼) → `lib/customer/match-or-create.ts` 호출 → repairs.customer_id 자동 연결
- `/api/repair` POST (관리자 수기) → body.customer_id 없을 때만 자동 매칭 (사장님 customer-autocomplete 선택은 그대로)

같은 phone으로 상담/복원수리/판매 재접수 시 동일 customer_id 매칭 → 거래 이력 통합 + 단골 자동 인지.

상세: `docs/TMS_FLOW_CONSULTATION.md` "2026-04-30 심야" 섹션

---

## 리뷰 요청 분기 (2026-04-29 추가 / 2026-07-12 버그 수정)

배송완료(`delivered`) 진입 시 후기 알림톡 발송 정책. **약속(`review_promised_at`) 받은 고객만** 자동 발송 (판매와 동일 정책). 2026-09-14 설정 토글(`auto_request_on_completion`) 삭제 — 항상 자동.

🔴 **2026-07-12 (109) 버그 수정 — 자동 배송완료 건은 리뷰 알림톡이 아예 안 나가고 있었다.**
크론(`track-delivery`)이 `repairs` 를 **DB 직접 update** 해서, 발송 코드가 있는 `PATCH /api/repair/[id]` 를 우회했기 때문.
→ 사장님이 **수동으로** 상태를 바꿀 때만 발송됐고, **ALPS 자동 감지로 배송완료된 건은 발송 0건**.
→ 크론 repairs 블록에 판매와 동일한 4중 가드(토글 → 약속 → 미발송 → 전화번호)를 복제해 해결. (2026-09-14 토글 삭제 → 약속 → 미발송 → 전화번호 3중)

발송 경로 2개 (둘 다 같은 가드):
| 경로 | 트리거 |
|---|---|
| `PATCH /api/repair/[id]` | 사장님이 화면에서 상태를 delivered 로 변경 |
| `cron/track-delivery` [2] | ALPS 41/45 자동 감지 ← **109 에서 추가** |

3 timestamp: `review_promised_at` / `review_request_sent_at` / `review_submitted_at`. reviews/submit가 `repairs.as_id` 매칭으로 review_submitted_at 자동 기록. 상세 패널의 "리뷰 관리" 카드와 `/reviews` "약속 대기" 탭에서 추적.

## 출고 = 집하 자동 감지 (109, 2026-07-12)

송장 발급 시 `status='ready_to_ship'`. **롯데 기사님이 수거 스캔(ALPS `10`)하면 크론이 자동으로 `shipped` 전환 + `as_shipped` 알림톡 발송.**
`shipped_source='alps_pickup'` 으로 자동/수동 구분. 상세는 [TMS_FLOW_AUTO_DELIVERY.md](TMS_FLOW_AUTO_DELIVERY.md) 참조.

---

---

## 1. 비즈니스 프로세스 흐름

### 전체 파이프라인 (6단계)
```
신규접수 → 입고대기 → 작업중 → 출고대기 → 출고완료 → 배송완료
```

### 방문수거 흐름
```
고객 접수 (page_form.html)
  → Vercel API: /api/repair/public/submit → Supabase 저장 + as_id 채번(AS-YYYYMMDD-NNNN, 뒤 4자리 임의 — 2026-10-28)
  → Make 알림톡 (as_received) + TMS 동기화
  → [status: intake] (신규접수)
  → (관리자) 접수확인 → confirmed_at 기록
  → (관리자) 수거접수 완료 → [status: pickup_scheduled] (입고대기)
  → 입고 & 검수 + 비용안내 → [status: cost_notified] (작업중)
    → 알림톡 (as_cost_notice) — UI 버튼 → sendNotify API
  → (고객) 입금 → (관리자) 입금확인 → paid_at 기록
    → 알림톡 (as_payment_confirmed) — PATCH API 내부 자동
  → 수리 진행 → [status: repairing] (작업중)
  → 포장 완료 → packed_at 기록
  → 송장 생성 (ALPS) → [status: ready_to_ship] (출고대기)
  → 출고 완료 → [status: shipped] (출고완료)
    → 알림톡 (as_shipped) — PATCH API → getAutoNotifyTemplate 자동
  → 배송 완료 → [status: delivered] → [status: completed]
  → 만족도 알림톡 (as_satisfaction) — 미구현
  ※ 모든 단계에서 취소 가능 → [status: cancelled]
    → 알림톡 (as_cancelled) — PATCH API → getAutoNotifyTemplate 자동
```

### 직접발송 흐름
```
고객 접수 → [intake]
  → (관리자) 접수확인 → confirmed_at
  → 입고 & 검수 + 비용안내 → [cost_notified] (pickup_scheduled 생략)
  → 이하 방문수거와 동일
```

### 🆕 직접방문(당일수리) 흐름 — 2026-05-25 추가
> 사장님 비전: 매장 워크인. 가위 들고 와서 30분~1시간 내 당일 수리받아 감.
> 컨설팅 매장방문/출장 일정과 양방향 충돌 차단. Google Calendar 자동 박힘.
> 상세: [[project_repair_direct_visit]] 메모리

```
고객 접수 (page_form.html "직접방문" segment)
  → 방문 날짜 선택 → /api/repair/public/slots?date=&qty= → 30분 슬롯 그리드
    │  • 1~5자루 → 30분 차단 (1슬롯 점유)
    │  • 6자루+ → 60분 차단 (2슬롯 점유)
    │  • 충돌 검사: consultations 매장방문/출장 ↔ repairs 직접방문 양방향
  → 방문 시간 선택 → submit (proceed_type='직접방문', visit_date/time)
  → /api/repair/public/submit
    • visit_duration_min 서버 계산 (qty + thresholdQty)
    • address 컬럼 NULL (매장 워크인, 주소 불필요)
    • shipping_fee = 0
    • Google Calendar 이벤트 자동 생성 (lib/google/repair-calendar-sync.ts, colorId '6' Tangerine)
  → 알림톡 (as_visit_booked) — Phase 4 검수 통과 후 발송
  → [status: intake]
  → (관리자) 접수확인 → confirmed_at
  → 방문 D-1 21:00 + 당일 09:00 리마인드 (as_visit_remind) — cron 신규, Phase 4
  → 매장 방문 → 즉석 검수 + 수리
  → 사이드 패널 "고객 수령 완료" 버튼
  → [status: delivered] (배송 없으니 delivered=수령완료 의미 전환)
    → 알림톡 (as_visit_completed) — Phase 4 검수 통과 후 발송 (후기 링크 포함)
  → [status: completed]
  ※ 시간 변경: TMS PATCH visit_date/time → as_visit_rescheduled + Google 이벤트 자동 update
  ※ 취소: status='cancelled' → as_visit_cancelled + Google 이벤트 자동 삭제
```

**직접방문 핵심 설계 원칙**:
- 입출고 단계 스킵 (현장 즉시 검수, 송장 없음)
- 결제는 매장 사후 결제 (검수 후 금액 확정)
- DB 분기 컬럼 3개만 추가 (`visit_date`/`visit_time`/`visit_duration_min`) — 092 마이그레이션
- 슬롯 정책 4컬럼 추가 (`repair_slot_step_min`/`threshold_qty`/`block_under_min`/`block_over_min`) — 092
- Google Calendar 동기화 컬럼 2개 추가 (`google_event_id`/`updated_at`) — 093
- 기존 방문수거/직접발송 흐름 무영향 (proceed_type 분기로 격리)

### 🆕 판매건 합포장 출고 분기 (2026-05-24 추가)

**케이스**: 같은 고객이 같은 시기 제품 주문도 하여, **판매건 송장에 복원수리를 합쳐 발송**한 경우. 복원수리 단독 송장 없음.

```
출고대기 [ready_to_ship, invoice_number=NULL]
  → (관리자) 사이드 패널 "판매건 합포장 출고" 버튼 클릭
  → MergedShipModal 자동 열림
    → GET /api/repair/[id]/related-shipments
      → 같은 phone(정규화)으로 offline_sales + orders 검색
      → 송장 보유 + 미취소/배송중·완료 건만 노출
  → (관리자) 검색 결과 1클릭 선택 (또는 fallback 직접 송장번호 입력)
  → 알림톡 발송 체크박스 (default ON — 수리내역서 노출로 신뢰감)
  → POST /api/repair/[id]/merged-ship
    → 선택한 송장의 invoice_number/courier_name → repairs 에 복사
    → status='shipped' + shipped_at=now
    → repair_history 이력 박제 (출처: sale/order/manual + id)
    → 알림톡 (as_shipped) 발송 — invoice_number 채워짐 → 기존 흐름 그대로
      → [수리내역 조회] 버튼 정상 (#{as_uid})
      → [배송조회] 버튼 정상 (#{tracking_number} = 판매건 송장)
  → [status: shipped] (출고완료) — 일반 출고와 동일 카드로 표시
```

**핵심 설계 원칙**:
- 새 솔라피 템플릿 0개 (기존 `as_shipped` 그대로 활용)
- 새 DB 컬럼 0개 (invoice_number 단순 복사로 모든 흐름 자동 작동)
- 매출 집계 영향 0 (RPC 088 status != 'cancelled' 조건 — 이미 잡혀있음)
- 자동 매칭 효율: 같은 phone 정규화 → 사장님 검색 수고 0

### 상태 전이 규칙
```
intake → [pickup_scheduled, cost_notified, cancelled]
pickup_scheduled → [cost_notified, cancelled]
cost_notified → [repairing, cancelled]
repairing → [ready_to_ship, cancelled]
ready_to_ship → [shipped]  // (1) 송장 생성 → 출고완료 (정상)
                          // (2) 판매건 합포장 출고 → POST /merged-ship (송장 복사)
shipped → [delivered]      // 🆕 (2026-05-24) ALPS 인수자등록('91') 자동 감지 → cron 자동 전환
                          //   (4시간마다 폴링, /api/cron/track-delivery)
                          //   fallback: 사이드 패널 "수동 배송완료 처리" 텍스트 링크
shipped → [delivered]
delivered → [completed]
completed → (terminal)
cancelled → (terminal)

* paid_at: 파이프라인과 독립된 플래그 (어느 상태에서든 입금확인 가능)
* proceed_type 필터:
  - 방문수거: pickup_scheduled 필수
  - 직접발송: pickup_scheduled 생략
  - 🆕 직접방문(당일수리): pickup_scheduled / cost_notified / paid_at 모두 스킵 가능
    intake → (즉석 검수+수리+수령) → delivered → completed (단축 흐름)
    visit_date/visit_time 필수, address NULL, shipping_fee 0
```

---

## 2. 시스템 연동 흐름

```
[고객] ──폼──→ [Vercel API: /api/repair/public/submit]
                  │
         ┌───────┼───────────┐
         ▼       ▼           ▼
   [Google 시트] [Make]   [TMS /api/repair/sync]
                  │           │
                  ▼           ▼
             [Solapi]    [Supabase DB]
             (알림톡)         │
                              ▼
                        [TMS React UI]
                              │
            ┌─────────────────┼────────────────┐
            ▼                 ▼                ▼
   [검수/비용안내]     [송장생성(ALPS)]    [알림톡 발송]
   PATCH /repair/[id]  POST /repair/[id]/ship  POST /repair/[id]/notify
                              │                     또는 PATCH 자동
                              ▼
                        [롯데택배 ALPS API]
                        (운송장 12자리 생성)
```

### 알림톡 발송 구조 (4가지 트리거)

| 템플릿 | 트리거 | 경로 |
|--------|--------|------|
| `as_received` (접수완료) | Vercel submit route | Vercel → Make webhook |
| `as_cost_notice` (비용안내) | UI "비용안내" 버튼 | UI → POST `/api/repair/[id]/notify` |
| `as_payment_confirmed` (입금확인) | paid_at 플래그 설정 시 | PATCH `/api/repair/[id]` → after() 자동 / 161: `/api/bank/deposit` 자동매칭 |

> 2026-09-13: ① **무상(0원)** 은 [비용안내] 버튼의 자동 입금처리에 `skip_notify: true` → `as_payment_confirmed` 생략(비용안내 1통만). **2026-09-14 변경**: `skip_notify` 삭제 → 서버가 `total_amount <= 0` 이면 입금확인 생략 / 직접방문 현장결제는 사실 플래그 `paid_on_site: true`(DB 컬럼 아님)로 생략. 입금확인 모달의 발송 체크박스·합포장 출고 체크박스도 삭제(항상 발송). ② 복원수리 알림 전 경로(`[id]` 자동·입금확인·`notify`·집하 크론·합포장)에 `as_id` 키 추가 — 기존 `id`/`as_uid` 와 같은 값, `#{as_id}` 템플릿 호환(관리자 취소 `as_visit_cancelled` 포함).
| `as_shipped` (출고완료) | shipped 상태 전환 시 | PATCH `/api/repair/[id]` → after() 자동 |
| `as_cancelled` (취소안내) | cancelled 상태 전환 시 | PATCH `/api/repair/[id]` → after() 자동 |
| `as_satisfaction` (만족도) | 미구현 | — |

### Make 웹훅 URL 분기 (2026-03-05)
| 웹훅 | 환경변수 | 대상 템플릿 |
|------|----------|-------------|
| 상담 알림톡 | `MAKE_WEBHOOK_URL` | confirmed, cancelled, suggest 등 상담 17종 |
| 복원수리 접수/취소 | Vercel API | as_received (Vercel → Make webhook) |
| 복원수리 상태변경 | `MAKE_REPAIR_WEBHOOK_URL` | as_cost_notice, as_payment_confirmed, as_shipped, as_cancelled, as_satisfaction |

### 웹훅 payload 주요 필드
| 필드 | 값 | 용도 |
|------|-----|------|
| `id` | repair.as_id (AS-YYYYMMDD-NNNN) | Make `#{as_uid}` → 수리내역서 링크 |
| `tracking` | 송장번호 | 배송조회 |
| `courier` | 롯데택배 (고정) | 배송조회 버튼 활성화 |
| `as_amount` / `shipping_amount` / `total_amount` | 금액 | 비용 안내 |
| `pickup_date` | `YYYY년 MM월 DD일 (X요일)` 포맷 | 방문수거 접수 알림톡 수거예정일 (as_received) · 직접발송은 빈 문자열 |
| `delivery_method` | 문앞보관 / 매장카운터 / 직접전달 | 방문수거 수령 방식 (as_received) |

### 비용 계산 규칙
```
서비스비 = (마모루 수량 × 10,000) + (타사 수량 × 20,000)
배송비   = 방문수거일 때: 1개=6,000 / 2개=3,000 / 3개+=무료
           직접발송일 때: 1개=3,000 / 2개+=무료
합계     = 서비스비 + 배송비
※ 실제 우체국 수거+발송 비용 8,000원 대비 할인 적용
```

---

## 3. 구현 완료 ✅

### API Routes (7개)
| 엔드포인트 | 메서드 | 기능 |
|------------|--------|------|
| `/api/repair` | GET | 목록 조회 (상태그룹 필터/검색/페이징) |
| `/api/repair` | POST | 신규 접수 생성 |
| `/api/repair/[id]` | GET | 단건 + 검수 + 이력 조회 |
| `/api/repair/[id]` | PATCH | 상태/필드 변경 + 이력 + 자동 알림톡 |
| `/api/repair/[id]/inspect` | POST/PUT | 검수 데이터 저장/수정 |
| `/api/repair/[id]/notify` | POST | 수동 알림톡 발송 |
| `/api/repair/[id]/ship` | POST/DELETE | 송장 생성(ALPS) / 취소 |
| `/api/repair/[id]/related-shipments` | GET | 🆕 같은 phone 의 offline_sales + orders 송장 보유건 검색 (합포장 매칭용, 2026-05-24) |
| `/api/repair/[id]/merged-ship` | POST | 🆕 판매건 합포장 출고 처리 — invoice 복사 + status='shipped' + as_shipped 자동 발송 (2026-05-24) |
| `/api/repair/sync` | POST | 외부 동기화 (레거시, 사용 빈도 낮음) |
| `/api/repair/report` | GET | 수리내역 공개 API (CORS, 인증 불필요) |

### 탭별 필터 조건 (use-repair-tabs.ts) — 2026-05-19 정정

| 탭 | 필터 조건 |
|---|---|
| **신규접수** | `status='intake' AND confirmed_at IS NULL` (접수확인 전 — 방문수거·직접발송 모두) |
| **수거접수필요** | `status='intake' AND proceed_type='방문수거' AND confirmed_at IS NOT NULL` ⭐ (접수확인 완료한 방문수거 = 수거 예약 필요) |
| **입고대기** | (직접발송) `status='intake' AND proceed_type!='방문수거' AND confirmed_at IS NOT NULL` + (수거완료) `status='pickup_scheduled'` |
| **진행중** | `status IN ('cost_notified', 'repairing')` |
| **출고대기** | `status='ready_to_ship'` |
| **출고완료** | `status IN ('shipped','delivered','completed')` **AND (`recall_booked_at IS NULL` OR `reworked_at IS NOT NULL`)** ⭐ 재수거 후 재작업 전 건은 제외(재수리 탭으로), 재출고 완료건은 복귀 |
| **재수리** ⭐ | `recall_booked_at IS NOT NULL AND reworked_at IS NULL` **AND 재수거 이후 재출고/재배달 안 됨**(`shipped_at`·`delivered_at` ≤ `recall_booked_at`, JS 필터) — 재수거 접수했으나 재작업 전. 상세 진입 → **[재수거품 입고·재작업 시작]** |

> 🔁 **재수리 탭 (143, 2026-08-31 / 필터 보강 2026-09-05)**: 재수거(정밀 재점검)한 출고건이 예전엔 '출고완료' 탭에 묻혀 나중에 재작업하러 찾기 어려웠음 → 전용 탭 신설. 마커 `reworked_at`(재작업 시작 시각, `/api/repair/[id]/rework`가 세팅)로 '재작업 대기'와 '재출고 완료'를 구분. **⚠️ 보강(2026-09-05)**: [재작업 시작] 버튼을 **안 거치고** 재송장→출고완료로 바로 처리하면 `reworked_at`이 안 찍혀 완료건이 재수리 탭에 잔존(송채림 AS-20260824-001 사례). → `use-repair-tabs.ts`에서 **재수거 이후 재출고/재배달된 건(shipped_at·delivered_at > recall_booked_at)은 JS로 제외**. reworked_at 없이 완료된 과거건도 자동 정리. 재수거 접수(recall-pickup)는 status 미변경.

> ⏱ **'3일 경과' 카운트 보강 (2026-09-05)**: 경과 미처리 = `status IN ('intake','cost_notified') AND updated_at 3일 경과` — 단 **수거요청일(pickup_date)·방문일(visit_date)이 미래면 제외**(예정일 대기 = 지연 아님). `use-repair-tabs.ts`·`use-dashboard-stats.ts` 2곳 동일. 예: 접수 9/2·수거요청일 9/7 건은 더 이상 경과로 안 뜸.

> 🐛 **2026-05-19 fix**: "수거접수필요" 탭이 `confirmed_at IS NULL`(접수확인 전)로 잘못 설정되어 있었음. 방문수거 건에 "접수확인" 누르면 → confirmed_at 채워짐 → 신규접수·수거접수필요·입고대기 3개 탭 조건 모두 탈락 → **orphan(리스트에서 사라짐)**. 대시보드 카운트는 status 기반이라 별개로 정상 표시되어 불일치 발견. `confirmed_at IS NOT NULL`로 정정 → 접수확인 후 수거접수필요 탭에 정상 표시.

### 정상 흐름 (정정 후)
```
신규접수(미확인 전체)
   │ 접수확인 (confirmed_at 기록)
   ├─[방문수거] → 수거접수필요 → 수거접수완료(pickup_scheduled) → 입고대기
   └─[직접발송] → 입고대기(intake+confirmed)
```

### 컴포넌트 (15+개)
- 고정 탭 바 6개: 신규접수 / 수거접수필요 / 입고대기 / 진행중 / 출고대기 / 출고완료
- **인라인 퀵 액션** (03-26 리모델): 탭별 특화 — 접수확인/수거접수/입금확인/송장생성/출고완료
- **상단 요약 카드 4개** (03-26→03-30): 신규접수(blue) / 진행중(amber) / 미입금(red) / 3일경과(orange) — **클릭 시 탭 이동 + 교차 필터 활성** (토글)
- **useRepairTabData 기반 리스트** (03-26): 7탭→6탭 전환, 비즈니스 로직 쿼리 활용
- **isLg conditional rendering** (03-26): CSS hidden→조건부 렌더링 (SlidePanel 이슈 해결)
- PC 마스터-디테일 레이아웃 (lg+) — 좌측 480px 고정 + 우측 flex-1 상세 모니터
- 검수 폼 (가위별 7항목: 날끝/중간/안쪽/빗살/텐션/부품/스토퍼)
- 검수 요약 (읽기 전용 테이블)
- 사이드바 액션 카드 (비용+상태버튼+입금/송장)
- 타임라인 (상태 변경 이력)
- 상태 배지 (색상 코딩 + 진행방식 배지)
- **탭별 특화 정보 칩** (03-26): 수거필요→주소, 진행중→입금상태, 출고대기→송장/포장, 출고완료→배송상태
- **완료/취소 시각 구분** (03-26): green border-left / opacity+취소선 / 미입금=orange border / 미입금+3일경과=red border
- ~~**입금확인 알림톡 선택** (03-30): 체크박스로 발송/미발송 분리 (skip_notify 플래그)~~ → 2026-09-14 삭제(항상 발송)
- **확인 모달 전체 적용** (03-29): 비용안내/입금확인/출고완료/송장취소/수리취소 — ConfirmModal 공통 컴포넌트

### 검수 자동 문구 생성
- `lib/repair/inspection-text.ts` — 검수 데이터 분석 → 한국어 작업 설명 자동 생성
- 무뎌짐, 찍힘, 빗살 손상, 텐션 느슨, 부품 교체, 스토퍼 교체 자동 감지

### DB 테이블
- `repairs` — 메인 (as_id, 비용, 상태, 송장, confirmed_at, packed_at, paid_at)
- `repair_inspections` — 가위별 검수 (blade_tip/mid/inner, comb, tension, parts, stopper)
- `repair_history` — 상태 변경 이력

### ~~GAS 스크립트~~ (제거 완료 — 2026-04-01)
- ~~`projects/as/Code.gs`~~ — Vercel API로 완전 대체, 보관처리 예정

### 고객 대면 페이지 (GitHub Pages)
- `page_form.html` — 통합 접수 폼 (마모루+타사)
- `page_guide.html` — 복원수리 안내 (아임웹 iframe용, 6탭: 마모루복원수리/과정안내/소요시간/비용안내/포장방법/QnA, 라이트모드+다크 intro, CTA 통합접수)
- `page_as_guide.html` — 복원수리 안내 (알림톡 링크용, 모바일 전용 4탭)
- `page_as_report.html` — 수리내역 조회 (TMS API 연동)

---

### 복원수리 꼬리표 (2026-10-25)
- 입고 시 가위 수 확인 → 상세 헤더 [🏷 꼬리표] → 가위마다 "이름 님 / 01·03 / 접수번호" 유포 꼬리표 출력(ZT231, Browser Print). 번호 = 검수 `scissor_number` = 고객 수리내역서 "01 / 03"과 같은 축.
- 코드: `lib/label/repair-tag.ts`(2개/칸, 오른쪽 180°) · `lib/label/media.ts`(라벨지 설정 묶음) · `components/labels/repair-tag-print-modal.tsx` · 검수 중간 삭제 시 확인창(`inspection-form.tsx`).
- 목록 체크박스로 고르기 → 선택 막대 [꼬리표]: 고른 건 꼬리표를 빈칸 없이 이어서 출력(2026-10-25).
- **목록 다중선택 IA 통일(2026-10-25):** 복원수리·주문·판매 목록 공통 — PC는 체크박스 칸 항상 + 1건 이상 체크 시 선택 막대(`components/ui/selection-bar.tsx`, 상세와 같은 이름 [준비표]·[꼬리표]·판매는 [포장완료]). 모바일은 [선택] 모드. 「통합 준비표」→「전체 출고 준비표」(테두리 버튼, 검은 버튼은 주 작업 하나만).
- 남은 단계(선택): 출고 포장 때 꼬리표 스캔 대조.

## 4. 완료된 외부 연동 ✅ (2026-03-03)

| 항목 | 완료일 |
|------|--------|
| 솔라피 복원수리 5종 템플릿 등록 + 검수 승인 | 2026-03-03 |
| GAS Script Properties 설정 (TMS_REPAIR_SYNC_URL, CRON_SECRET) | 2026-02-28 |
| 복원수리 접수 → GAS → TMS 동기화 테스트 통과 | 2026-02-28 |

## 5. 미완료 ❌

| 항목 | 의존성 | 우선순위 |
|------|--------|----------|
| ~~Make Router에 복원수리 6종 분기 추가~~ | ~~완료~~ | ~~✅ 03-12~~ |
| ~~솔라피 as_cancelled 취소안내 템플릿~~ | ~~완료~~ | ~~✅ 03-03~~ |
| ~~BC 메타데이터 제거 후 솔라피 재검수~~ | ~~완료~~ | ~~✅ 03-19~~ |
| ~~사진 업로드 Supabase Storage 연동~~ | ~~완료~~ | ~~✅ 03-24~~ |
| 복원수리 E2E 전체 플로우 검증 | Make 분기 + 솔라피 재검수 완료 후 | 높음 |
| 만족도 알림톡 (as_satisfaction) 자동 발송 로직 | 솔라피 검수 | 중간 |
| 주소 수정 시 다음 주소검색 API 연동 | 없음 | 중간 |
| 사진 마킹 (photo-marker) html2canvas | 없음 | 낮음 |
| 수리내역서 자동 생성 (Before/After 웹카드) | 사진 업로드 ✅ | 낮음 |

---

## 6. 핵심 파일 맵

### TMS API
| 파일 | 설명 |
|------|------|
| `app/src/app/api/repair/route.ts` | GET/POST 목록/생성 |
| `app/src/app/api/repair/[id]/route.ts` | GET/PATCH 단건 + 상태머신 |
| `app/src/app/api/repair/[id]/inspect/route.ts` | POST/PUT 검수 데이터 |
| `app/src/app/api/repair/[id]/notify/route.ts` | POST 알림톡 발송 |
| `app/src/app/api/repair/[id]/ship/route.ts` | POST/DELETE 송장 |
| `app/src/app/api/repair/sync/route.ts` | POST GAS 동기화 |
| `app/src/app/api/repair/report/route.ts` | GET 공개 수리내역 API |

### TMS UI
| 파일 | 설명 |
|------|------|
| `app/src/app/(dashboard)/repairs/page.tsx` | 복원수리 메인 (탭 바+목록) |
| `app/src/app/(dashboard)/repairs/dashboard/page.tsx` | 복원수리 대시보드 |
| `app/src/app/(dashboard)/repairs/[id]/page.tsx` | 복원수리 상세 (모바일) |
| `app/src/components/repairs/repair-tab-bar.tsx` | 고정 탭 바 6개 |
| `app/src/components/repairs/repair-list.tsx` | 마스터 목록 |
| `app/src/components/repairs/repair-detail-panel.tsx` | PC 상세 패널 |
| `app/src/components/repairs/repair-detail-card.tsx` | 고객/접수 정보 카드 |
| `app/src/components/repairs/repair-action-chips.tsx` | 인라인 액션 칩 |
| `app/src/components/repairs/inspection-form.tsx` | 검수 입력 폼 |
| `app/src/components/repairs/inspection-summary.tsx` | 검수 요약 |
| `app/src/components/repairs/repair-timeline.tsx` | 이력 타임라인 |
| `app/src/components/repairs/sidebar-action-card.tsx` | 사이드바 액션 |
| `app/src/components/repairs/repair-status-badge.tsx` | 상태 배지 |
| `app/src/components/repairs/tabs/*.tsx` | 탭별 구현 (6개) |

### TMS Lib
| 파일 | 설명 |
|------|------|
| `app/src/lib/repair/transitions.ts` | 상태 전이 규칙 (v3) |
| `app/src/lib/repair/cost-calculator.ts` | 비용 계산 |
| `app/src/lib/repair/inspection-text.ts` | 검수→작업문구 자동생성 |
| `app/src/lib/repair/sync.ts` | GAS→DB 동기화 로직 |
| `app/src/lib/notification/make-webhook.ts` | Make webhook (상담과 공유) |
| `app/src/hooks/use-repairs.ts` | React Query 훅 8개 |
| `app/src/hooks/use-repair-tabs.ts` | 탭별 쿼리+카운트 훅 |

### GAS (Google Apps Script)
| 파일 | 설명 |
|------|------|
| `projects/as/Code.gs` | 접수/관리/ALPS/TMS동기화 |

### 롯데택배 ALPS
| 파일 | 설명 |
|------|------|
| `app/src/lib/lotte/client.ts` | ALPS API (book/cancel/track) |
| `app/src/lib/lotte/types.ts` | 타입 정의 |

### DB 마이그레이션
| 파일 | 설명 |
|------|------|
| `app/supabase/migrations/005_repair_paid_at.sql` | paid_at 플래그 |
| `app/supabase/migrations/006_repair_confirmed_packed.sql` | confirmed_at, packed_at |

### 고객 대면 페이지
| 파일 | 설명 |
|------|------|
| `projects/as/page_form.html` | 통합 접수 폼 |
| `projects/as/page_as_report.html` | 수리내역 조회 |

- **전체 출고 준비표 — 복원수리는 작업중도 같이(2026-12-05):** 복원수리 탭 = 상태 `repairing`(작업중) + `ready_to_ship`(작업완료). 위 묶음 「수리할 것」(작업중, 접수 며칠째 표시) / 아래 묶음 「출고 준비」(작업완료), 묶음 안은 접수 오래된 순. 직접방문 건은 송장 대신 「방문」 표시. 입금 전(`cost_notified`)은 넣지 않는다. 읽기 전용(자료 변화 없음) — `components/shared/unified-prep-modal.tsx`.
