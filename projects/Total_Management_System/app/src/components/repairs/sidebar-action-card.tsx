'use client';

import { useEffect, useState } from 'react';
import { useQueryClient } from '@tanstack/react-query';
import { Card, CardHeader, CardTitle } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { DeliveryTracker } from '@/components/orders/delivery-tracker';
import { ActionNote, MoreActions, DangerZone, DangerLink, SubtleButton } from '@/components/ui/action-section';
import { isAlpsTrackable, courierLabel } from '@/lib/shipping/couriers';
import {
  useUpdateRepairStatus,
  useLinkedSalePending,
  useUpdateRepairFields,
  useShipRepair,
  useCancelShipment,
  useRecallRepairPickup,
  useReworkRepair,
  useSendRepairNotification,
  useDeleteRepair,
  useEpostPickup,
} from '@/hooks/use-repairs';
import { useMarkSaleDelivered } from '@/hooks/use-sales';
import { invalidateFinancialQueries } from '@/lib/query/invalidate-keys';
import { getFilteredRepairTransitions, REPAIR_ACTION_LABEL, getRepairDisplayLabel } from '@/lib/repair/transitions';
import { formatKRW, formatDateTime, formatDateFull, formatPhone } from '@/lib/utils/format';
import type { Repair, RepairStatus, RepairInspection } from '@/lib/supabase/types';
import { Package, Truck, Send, CheckCircle, CreditCard, ClipboardList } from 'lucide-react';
import { ConfirmModal } from '@/components/ui/confirm-modal';
import { Modal } from '@/components/ui/modal';
import { MergedShipModal } from './merged-ship-modal';
import { InspectionForm } from './inspection-form';
import { useNow } from '@/hooks/use-now';

interface SidebarActionCardProps {
  repair: Repair;
  /** 2026-10-15: 수리내역서를 액션 카드로 통합 — 작성/수정 모달도 여기 한 곳에만 둔다 */
  inspections?: RepairInspection[];
}

/** 고객이 보는 수리내역서 (GitHub Pages) */
const reportUrl = (asId: string) => `https://page.mamoru.kr/projects/as/page_as_report.html?uid=${encodeURIComponent(asId)}`;

type ConfirmAction =
  | 'cost_notice' | 'mark_paid' | 'mark_shipped' | 'cancel_shipment'
  | 'cancel_repair' | 'delete_repair' | 'visit_checkout' | 'visit_handover'
  | 'direct_pickup' | 'recall_pickup' | 'rework' | 'mark_delivered'
  | 'epost_pickup'
  | null;
type PayMethod = 'transfer' | 'card' | 'cash';
const PAY_METHODS: { id: PayMethod; label: string }[] = [
  { id: 'transfer', label: '이체' },
  { id: 'card', label: '카드' },
  { id: 'cash', label: '현금' },
];

/**
 * 복원수리 사이드바 — 표준 5슬롯 액션 (components/ui/action-section.tsx)
 *
 * 2026-09-15 재설계(사장님 지적: 배치가 난잡하다):
 *   전엔 비용 카드 안에 입금확인·비용안내·상태전이·취소·삭제가 섞여 있었고,
 *   출고 카드에는 출고완료·송장취소·수동배송완료·재수거·재작업·직접수령이 평면 나열돼
 *   "지금 눌러야 할 것"이 무엇인지 화면만 봐선 알 수 없었다.
 *   재수거(파랑)·재작업(주황) 채움 버튼은 브랜드 모노크롬도 깨고 있었다.
 *
 *   이제 카드 역할을 나눈다: 비용=정보 / 출고=정보 / 액션=아래 5슬롯 고정 순서
 *     ① 지금 상태 한 줄 ② 주 액션(검은 버튼 1개) ③ 결제 ④ 접힘 ⑤ 파괴적 액션
 *   ⚠️ 슬롯 순서를 바꾸지 말 것 — 납품·판매·주문 상세와 같은 순서로 통일돼 있다.
 */
export function SidebarActionCard({ repair: r, inspections = [] }: SidebarActionCardProps) {
  const queryClient = useQueryClient();
  const updateStatus = useUpdateRepairStatus();
  const updateFields = useUpdateRepairFields();
  const shipRepair = useShipRepair();
  const cancelShipment = useCancelShipment();
  const recallPickup = useRecallRepairPickup();
  const reworkRepair = useReworkRepair();
  const sendNotify = useSendRepairNotification();
  const deleteRepair = useDeleteRepair();
  const epostPickup = useEpostPickup();
  const [confirmAction, setConfirmAction] = useState<ConfirmAction>(null);
  const [mergedShipOpen, setMergedShipOpen] = useState(false);
  const [payMethod, setPayMethod] = useState<PayMethod>('transfer'); // 120: 결제수단
  const [visitPaid, setVisitPaid] = useState(true); // 직접방문 현장결제 시 입금완료 처리 여부
  const [showInspection, setShowInspection] = useState(false);
  const isDirectVisit = r.proceed_type === '직접방문';
  // 165 출장 현장 맡김 — 판매와 연결된 건. 결제는 판매에서 끝났으므로 비용안내·입금확인 단계가 없다.
  //   입고 단계 주 버튼 = [입고 확인 · 작업 시작](알림톡 없음). 그 뒤는 택배 건과 같은 흐름(작업완료·송장/합포장)
  const isFieldTake = !!r.sale_id;
  // 2026-11-22 함께 판매한 제품이 아직 건네기 전이면 [직접 수령] 창에서 같이 끝낸다(기본 켜짐)
  const { data: linkedSale = null } = useLinkedSalePending(r.sale_id, ['repairing', 'ready_to_ship'].includes(r.status) && !r.invoice_number);
  const [saleToo, setSaleToo] = useState(true);
  const reviewOn = !!(r as { review_promised_at?: string | null }).review_promised_at; // 후기 자동발송 켜짐 여부
  const markSaleDelivered = useMarkSaleDelivered();

  const currentStatus = r.status as RepairStatus;
  const proceedType = r.proceed_type;
  const filtered = getFilteredRepairTransitions(currentStatus, proceedType);
  const busy = updateStatus.isPending;
  const isTerminal = currentStatus === 'completed' || currentStatus === 'cancelled';

  // 2026-10-08 방문 건 전용 흐름 (사장님 지적: 방문 고객인데 택배 화면을 그대로 써서 흐름이 복잡하다)
  //   직접방문 + 송장 없음 = 손으로 건네고 끝나는 건. 택배용 버튼(작업완료·송장 생성·재수거)을 숨기고
  //   [방문 확정 · 현장결제] → [고객 전달 완료] 두 번으로 끝낸다.
  //   방문 고객이 "택배로 보내 달라"고 해서 송장을 만들면 이 플래그가 꺼지고 자동으로 택배 흐름으로 돌아간다.
  const isVisitFlow = isDirectVisit && !r.invoice_number;
  const canVisitHandover = isVisitFlow && ['repairing', 'ready_to_ship'].includes(currentStatus);

  // 비용안내 발송 가능 상태
  const canSendCostNotice = !isFieldTake && ['intake', 'pickup_scheduled', 'picked_up', 'inspecting', 'cost_notified'].includes(currentStatus);
  const canFieldInbound = isFieldTake && ['intake', 'pickup_scheduled', 'cost_notified'].includes(currentStatus);
  const isCostResend = currentStatus === 'cost_notified';

  // 2026-10-22 사장님 운영 순서: 입고 → (수량·수리 전 상태 확인) → [입고 & 비용안내] 먼저(빠른 입금) → 수리 → 수리내역 작성 → 포장·발송
  //   그래서 입고 단계의 검은 버튼 = [입고 & 비용안내]. 수리내역서는 ①-b 한 줄에서 언제든 작성.
  //   (10-15 판은 내역서를 비용안내 앞의 주 버튼으로 뒀으나, 비용안내 알림톡엔 수리내역 링크가 없다 — 링크는 출고 알림톡에만)
  //   내역서 미작성 경고는 고객이 실제로 링크를 받는 **출고 단계**(작업중·작업완료)에서만 띄운다.
  const inspCount = inspections.length;
  const totalQty = (r.qty_mamoru || 0) + (r.qty_other || 0);
  // 입금확인 독립 버튼 표시 조건 — 미입금이면 배송완료/완료 이후에도 가능
  //   (ALPS 자동추적으로 shipped→delivered→completed 전이 후 입금확인 길이 막히던 버그 fix 2026-06-11)
  const canMarkPaid = !isFieldTake && !r.paid_at && ['cost_notified', 'repairing', 'ready_to_ship', 'shipped', 'delivered', 'completed'].includes(currentStatus);

  // 2026-10-19 택배 건 작업 단계 재설계 (사장님: 송장을 미리 뽑기도 하고, 작업완료가 먼저일 수도 있다)
  //   [작업완료] 와 [송장 생성 / 합포장] 은 서로 독립 — 순서 없이 나란히. 송장은 상태를 바꾸지 않는다.
  //   롯데 송장은 기사님 수거 스캔 → 크론이 자동 출고완료 + 알림톡 (상태 무관). 수동 [출고완료] 는 롯데 외 택배사만.
  const hasInvoice = !!r.invoice_number;
  const alpsInvoice = hasInvoice && isAlpsTrackable(r.courier_name);
  const isCourierWork = !isVisitFlow && ['repairing', 'ready_to_ship'].includes(currentStatus);
  const workDone = currentStatus === 'ready_to_ship';

  // 수동 출고완료 — 자동 추적이 안 되는 송장(롯데 외)만 주 버튼. 롯데는 수거 감지가 안 될 때만 접힘에서
  const canMarkShipped = isCourierWork && hasInvoice && !alpsInvoice;
  const canManualShipFallback = isCourierWork && alpsInvoice;

  // 합포장 — 송장 없을 때, 송장 생성 옆 선택지 (같은 고객 판매·주문 송장에 묶기)
  const canMergedShip = isCourierWork && !hasInvoice;

  // 119: 택배 없이 매장에서 직접 전달(직접수령) → 바로 완료 처리. 작업중/작업완료 + 송장 없을 때만
  const canDirectPickup = !isVisitFlow && ['repairing', 'ready_to_ship'].includes(currentStatus) && !r.invoice_number;

  // 정밀 재점검 재수거 (출고된 건 회수 — 롯데 반품 API 02). 알림톡 없음, 취소는 ALPS 수동
  // 방문 건(주소 없음)은 롯데 재수거를 걸 수 없다 → 재점검이 필요하면 다시 방문 예약을 잡는다
  const canRecall = !isVisitFlow && ['shipped', 'delivered', 'completed'].includes(currentStatus);

  // 170 우체국 방문접수 자동 예약 — 방문수거 신규접수 건의 검은 버튼. 예약번호가 생기면 사라진다(중복 방지)
  //   예약번호 '확인필요' = 신청은 눌렀으나 결과를 못 읽음 → 자동 버튼 숨기고 기존 [수거접수 완료]로 사람이 마무리
  const epostNo = r.epost_reservation_no;
  const epostNeedsCheck = epostNo === '확인필요';
  const canEpostPickup = proceedType === '방문수거' && currentStatus === 'intake' && !isFieldTake && !epostNo;
  // 진행 중 여부는 화면 상태가 아니라 서버 기록(epost_requested_at, 3분 잠금)으로 판단 — 다른 화면 갔다 와도·다른 기기에서도 보인다
  const now = useNow(5000);
  const epostStartedMs = r.epost_requested_at ? new Date(r.epost_requested_at).getTime() : 0;
  const epostInFlight = canEpostPickup && (epostPickup.isPending || (now > 0 && epostStartedMs > 0 && now - epostStartedMs < 3 * 60 * 1000));
  const epostStartedLabel = r.epost_requested_at ? new Date(r.epost_requested_at).toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' }) : '';
  // 진행 중이면 5초마다 다시 읽어 끝나는 즉시 입고대기·예약번호로 바뀌게
  useEffect(() => {
    if (!epostInFlight) return;
    const id = setInterval(() => {
      queryClient.invalidateQueries({ queryKey: ['repair'] });
      queryClient.invalidateQueries({ queryKey: ['repair-tabs'] });
    }, 5000);
    return () => clearInterval(id);
  }, [epostInFlight, queryClient]);

  // 🔒 기존 동작 보존: 출고 섹션이 cost_notified 이상에서 송장 생성을 열어줬다(입금확인 후 바로 발급).
  //    ready_to_ship 은 주 액션이라 여기서 제외 — 나머지 단계에서는 보조 버튼으로 제공한다.
  // 방문 건은 송장이 필요 없다 → [송장 미리 생성] 숨김. 택배로 보내야 하면 접힘 안의 [택배로 보내야 해요]를 쓴다
  //   2026-10-19: 진행중·작업완료는 위 isCourierWork 의 나란한 버튼이 맡는다 → 여기는 비용안내 직후(cost_notified)만
  const canBookEarly = !isDirectVisit && !r.invoice_number && currentStatus === 'cost_notified';

  // 상태 전이 버튼 — 별도 전용 버튼이 있는 전이는 제외. 실제로는 항상 0~1개다
  const visibleTransitions = filtered.filter(
    (s) => !['cancelled', 'cost_notified', 'shipped', 'repairing', 'delivered'].includes(s),
  );
  // 방문 건의 수리중·전달대기 단계는 주 버튼이 [고객 전달 완료] 하나다 (택배용 [작업완료]·[송장 생성] 대신)
  // 택배 건 작업 단계는 [작업완료]·[송장 생성] 나란한 버튼이 주 액션 (상태전이 단일 버튼 대신)
  const primaryTransition = canVisitHandover || isCourierWork ? undefined : visibleTransitions[0];
  // 출고 단계인데 내역서가 없다 → 출고 알림톡의 [수리내역 조회]가 빈 화면 (방문 건은 링크 알림톡이 없어 제외)
  const inspectionMissingAtShip = isCourierWork && inspCount === 0;

  // 접힘(④)에 들어갈 게 하나라도 있는가
  const hasMore =
    canEpostPickup || // 170: 자동 접수 대신 우체국에서 직접 접수한 경우의 수동 완료
    visibleTransitions.length > 1 ||
    canManualShipFallback || canDirectPickup || canRecall || canVisitHandover ||
    (hasInvoice && ['cost_notified', 'repairing', 'ready_to_ship', 'shipped'].includes(currentStatus)) ||
    currentStatus === 'shipped' ||
    (!!primaryTransition && canSendCostNotice && !isDirectVisit && visibleTransitions.length > 1);

  const handleSendCostNotice = async () => {
    const isFree = r.total_amount === 0; // 무상 처리 여부

    // 비용안내 → 자동으로 repairing 전환 (작업시작 별도 클릭 불필요)
    await updateStatus.mutateAsync({
      id: r.id,
      status: 'cost_notified',
      service_cost: r.service_cost,
      shipping_fee: r.shipping_fee,
      total_amount: r.total_amount,
      note: isFree ? '무상 처리 비용 안내' : `비용 안내: ${formatKRW(r.total_amount)}`,
    });

    // 0원이면 자동 입금완료 처리
    if (isFree && !r.paid_at) {
      await updateFields.mutateAsync({
        id: r.id,
        paid_at: new Date().toISOString(), // 무상(0원) — 서버가 총액 0 을 보고 입금확인 알림톡 생략(비용안내와 중복 방지)
      });
    }

    // 비용안내 발송 후 자동으로 수리중 전환
    await updateStatus.mutateAsync({
      id: r.id,
      status: 'repairing',
      note: '비용안내 후 자동 작업시작',
    });
    sendNotify.mutate({
      repairId: r.id,
      template: 'as_cost_notice',
      extraData: {
        as_amount: String(r.service_cost),
        shipping_amount: String(r.shipping_fee),
        total_amount: String(r.total_amount),
      },
    });
  };

  // 165 출장 맡김 입고: 비용확정→작업시작 (알림톡 없음 — 결제는 판매에서 끝남, 맡김 확인은 접수 때 이미 발송)
  const handleFieldInbound = async () => {
    if (currentStatus !== 'cost_notified') {
      await updateStatus.mutateAsync({ id: r.id, status: 'cost_notified', note: '출장 수거 입고 확인 (판매에서 결제)' });
    }
    await updateStatus.mutateAsync({ id: r.id, status: 'repairing', note: '출장 수거 작업시작' });
  };

  // 입금확인 처리 (paid_at 설정 — 상태 변경 없음) + 결제수단 기록
  const handleMarkPaid = () => {
    updateFields.mutate({
      id: r.id,
      paid_at: new Date().toISOString(),
      payment_method: payMethod, // 120
    });
  };

  // 직접방문 현장결제: 비용확정→작업시작(알림톡 없음) + 결제수단 + 입금(옵션) 한 번에
  const handleVisitCheckout = async () => {
    if (currentStatus === 'intake') {
      await updateStatus.mutateAsync({
        id: r.id,
        status: 'cost_notified',
        service_cost: r.service_cost,
        shipping_fee: r.shipping_fee,
        total_amount: r.total_amount,
        note: `방문 현장 비용확정: ${formatKRW(r.total_amount)}`,
      });
    }
    await updateStatus.mutateAsync({ id: r.id, status: 'repairing', note: '방문 현장 작업시작' });
    await updateFields.mutateAsync({
      id: r.id,
      payment_method: payMethod,
      // 현장결제 — 고객이 매장에서 직접 결제해 입금확인 알림톡은 서버가 생략(paid_on_site)
      ...(visitPaid && !r.paid_at ? { paid_at: new Date().toISOString(), paid_on_site: true } : {}),
    });
    setConfirmAction(null);
  };

  // 출고완료 처리 (ready_to_ship → shipped + shipped_at 설정)
  const handleMarkShipped = () => {
    updateStatus.mutate({
      id: r.id,
      status: 'shipped',
      shipped_at: new Date().toISOString(),
      note: '출고완료',
    });
  };

  // 합포장 출고 성공 시 캐시 갱신 (모달 자체 API 호출 → 부모에서 invalidate)
  const handleMergedShipSuccess = () => {
    queryClient.invalidateQueries({ queryKey: ['repair', r.id] });
    queryClient.invalidateQueries({ queryKey: ['repair-tabs'] });
    invalidateFinancialQueries(queryClient);
  };

  // ① 상태 한 줄 — 지금 어디에 있고 다음에 뭐가 자동으로 되는지
  function renderNote() {
    const title = getRepairDisplayLabel(currentStatus, proceedType);
    if (currentStatus === 'shipped') {
      return (
        <ActionNote tone="done" title="출고완료" meta={r.shipped_at ? formatDateTime(r.shipped_at) : undefined}>
          {r.invoice_number && isAlpsTrackable(r.courier_name)
            ? '인수자등록이 감지되면 배송완료로 바뀝니다 (1시간마다 확인)'
            : '자동 배송추적은 되지 않습니다. 받으셨으면 접힘에서 배송완료를 눌러주세요.'}
        </ActionNote>
      );
    }
    if (currentStatus === 'delivered') {
      return isVisitFlow
        ? <ActionNote tone="done" title="전달완료">고객께 건넨 건입니다. [완료]를 누르면 마무리됩니다.</ActionNote>
        : <ActionNote tone="done" title="배송완료">고객 수령이 확인되면 완료로 넘겨주세요.</ActionNote>;
    }
    if (currentStatus === 'completed') {
      return isVisitFlow
        ? <ActionNote tone="done" title="완료" meta={r.delivered_at ? `전달 ${formatDateTime(r.delivered_at)}` : undefined}>고객께 전달을 마친 건입니다.</ActionNote>
        : <ActionNote tone="done" title="완료">끝난 건입니다. 재점검이 필요하면 아래에서 재수거를 접수하세요.</ActionNote>;
    }
    if (canVisitHandover) {
      return (
        <ActionNote tone="wait" title={currentStatus === 'ready_to_ship' ? '전달 대기' : '수리중'}>
          수리가 끝나 가위를 건네면 [고객 전달 완료]를 눌러주세요.
        </ActionNote>
      );
    }
    // 택배 건 작업 단계 — 작업 상태와 송장 상태를 한 줄에 같이
    if (isCourierWork) {
      return (
        <ActionNote
          tone="wait"
          title={workDone ? '작업완료' : '작업중'}
          meta={hasInvoice ? `${courierLabel(r.courier_name)} ${r.invoice_number}` : '송장 없음'}
        >
          {hasInvoice
            ? (alpsInvoice
                ? (workDone
                    ? '기사님이 수거하면 자동으로 출고완료 + 고객 출고 알림톡이 나갑니다 (1시간마다 확인)'
                    : '송장 준비됨. 작업이 끝나면 [작업완료] — 기사님이 수거하면 자동으로 출고완료됩니다.')
                : '자동 감지가 안 되는 택배사입니다. 보내셨으면 [출고완료]를 눌러주세요.')
            : (workDone
                ? '송장을 만들거나 다른 송장에 합포장하세요. 매장 전달은 접힘에서.'
                : '[작업완료]와 [송장 생성]은 순서 상관없이 눌러도 됩니다.')}
        </ActionNote>
      );
    }
    if (canFieldInbound) {
      return (
        <ActionNote tone="wait" title="입고대기 · 출장 수거">
          출장 현장에서 수거해 온 가위입니다. 사무실에서 수량을 확인하고 [입고 확인 · 작업 시작]을 눌러주세요. 고객 알림톡은 나가지 않습니다.
        </ActionNote>
      );
    }
    if (currentStatus === 'cost_notified') {
      // 방문 건은 [방문 확정]이 비용안내→수리중을 한 번에 넘긴다. 여기 머물러 있으면 중간에 끊긴 것
      return isDirectVisit
        ? <ActionNote tone="wait" title="방문 확정 미완료">처리가 중간에 끊겼습니다. [방문 확정 · 현장결제]를 다시 눌러주세요.</ActionNote>
        : <ActionNote tone="wait" title="작업중" meta="비용안내 발송됨">입금이 확인되면 아래 [입금확인]을 눌러주세요.</ActionNote>;
    }
    if (currentStatus === 'cancelled') {
      return <ActionNote tone="muted" title="취소됨" />;
    }
    return (
      <ActionNote tone="wait" title={title}>
        {isDirectVisit
          ? '고객이 매장에 오시면 현장에서 비용을 확정하고 결제까지 한 번에 처리합니다.'
          : proceedType === '방문수거' && currentStatus === 'intake'
            ? (epostNeedsCheck
                ? '⚠️ 우체국 자동접수에서 신청은 눌렀지만 결과를 확인하지 못했습니다. 우체국 예약조회에서 확인 후 [수거접수 완료]를 눌러주세요. (다시 자동접수하면 중복될 수 있습니다)'
                : epostInFlight
                  ? `우체국 접수 진행 중입니다${epostStartedLabel ? ` (${epostStartedLabel} 시작)` : ''}. 다른 화면으로 가셔도 됩니다 — 끝나면 자동으로 입고대기로 바뀝니다.`
                  : '[우체국 수거접수]를 누르면 고객이 고른 수거일·보관장소로 우체국에 자동 접수됩니다 (약 45초).')
            : proceedType === '방문수거' && currentStatus === 'pickup_scheduled' && epostNo
            ? `우체국 방문접수 예약됨 (${epostNo}). 가위가 도착하면 수량을 확인하고 [입고 & 비용안내]를 보내주세요.`
            : '가위가 도착하면 수량을 확인하고 [입고 & 비용안내]를 보내주세요. 수리내역서는 출고 전까지 작성하면 됩니다.'}
      </ActionNote>
    );
  }

  return (
    <>
      {/* ── 비용 (정보만) ── */}
      <Card>
        <CardHeader>
          <CardTitle>비용</CardTitle>
        </CardHeader>
        <div className="text-sm space-y-1">
          <div className="flex justify-between">
            <span className="text-neutral-500">수리비</span>
            <span>{formatKRW(r.service_cost)}</span>
          </div>
          {!(isDirectVisit && !r.shipping_fee) && (
            <div className="flex justify-between">
              <span className="text-neutral-500">수거비</span>
              <span>{formatKRW(r.shipping_fee)}</span>
            </div>
          )}
          <div className="flex justify-between font-bold border-t border-neutral-100 pt-1 mt-1">
            <span>합계</span>
            <span className="text-terracotta-deep">{formatKRW(r.total_amount)}</span>
          </div>
        </div>

        {/* 165 출장 맡김 — 결제는 판매 건에서 (이 금액은 표시용, 매출은 판매에 잡힌다) */}
        {isFieldTake && (
          <p className="mt-3 pt-3 border-t border-neutral-100 text-xs text-neutral-500">
            출장 현장 판매와 함께 결제한 건입니다{r.paid_at ? '' : ' · 결제는 판매 목록에서 확인하세요'}. 매출은 판매에 잡힙니다.
          </p>
        )}
        {/* 입금 상태 — 처리 버튼은 액션 카드(③)로 옮겼다 */}
        {r.paid_at && (
          <div className="mt-3 pt-3 border-t border-neutral-100">
            <div className="flex items-center gap-1.5 text-sm text-success font-medium">
              <CheckCircle size={14} />
              입금완료
              <span className="text-xs text-neutral-400 font-normal ml-auto">
                {formatDateTime(r.paid_at)}
              </span>
            </div>
          </div>
        )}
      </Card>

      {/* ── 출고 (정보만) — 송장이 있을 때만 ── */}
      {r.invoice_number && (
        <Card>
          <CardHeader>
            <CardTitle>
              <Truck size={16} className="inline mr-1.5" />
              출고
            </CardTitle>
          </CardHeader>
          <div className="space-y-2">
            <div className="flex items-center gap-2 text-sm">
              <Package size={14} className="text-success" />
              <span className="font-mono font-medium">{r.invoice_number}</span>
            </div>
            <p className="text-xs text-neutral-500">
              {courierLabel(r.courier_name)}
              {!isAlpsTrackable(r.courier_name) && ' · 자동 추적 미지원'}
            </p>
            {r.shipped_at && (
              <p className="text-xs text-neutral-400">발송: {formatDateTime(r.shipped_at)}</p>
            )}
            {/* 라이브 배송추적 — 롯데 송장만 조회된다 */}
            {isAlpsTrackable(r.courier_name) && <DeliveryTracker invNo={r.invoice_number} />}
            {r.recall_invoice_number && (
              <div className="text-xs text-neutral-600 bg-stone-50 rounded-lg px-2.5 py-2">
                ↩ 재수거 송장 <b className="font-mono">{r.recall_invoice_number}</b>
                {r.recall_booked_at && <span className="text-neutral-400 ml-1">({formatDateTime(r.recall_booked_at)})</span>}
                <p className="text-[11px] text-neutral-400 mt-0.5">접수 후 취소는 ALPS에서 수동입니다.</p>
              </div>
            )}
          </div>
        </Card>
      )}

      {/* ── 액션 — 표준 5슬롯 ── */}
      {currentStatus !== 'cancelled' && (
        <Card>
          <h4 className="text-xs font-semibold text-neutral-500 mb-2">액션</h4>
          <div className="space-y-2">

            {/* ① 지금 상태 */}
            {renderNote()}

            {/* ①-b 수리내역서 — 2026-12-05 글자 링크(12px)를 버튼으로. 휴대폰에서 가장 자주 누르는데 누를 자리가 글자 두 개 크기였다.
                검은 주 버튼(②)과 겨루지 않게 흰 바탕 테두리 버튼. 출고 단계인데 미작성이면 노란 테두리 + 경고(출고 알림톡 [수리내역 조회]가 빈 화면) */}
            <div data-inspection-row>
              <div className="flex gap-1.5">
                <button type="button" data-inspection-open onClick={() => setShowInspection(true)}
                  className={`flex-1 min-w-0 h-11 lg:h-9 rounded-lg border text-sm lg:text-xs font-semibold text-neutral-900 flex items-center justify-center gap-1.5 ${inspectionMissingAtShip ? 'border-amber-400 bg-amber-50 hover:bg-amber-100' : 'border-neutral-300 bg-white hover:bg-neutral-50 active:bg-neutral-100'}`}>
                  <ClipboardList size={15} className="shrink-0" />
                  <span className="truncate">{inspCount > 0 ? '수리내역서 수정' : '수리내역서 작성'}</span>
                  {inspCount > 0 && (
                    // 접수 수량과 다르면 n/총 형태로 주의 표시
                    <span className={`shrink-0 font-bold ${totalQty > 0 && inspCount !== totalQty ? 'text-amber-700' : 'text-neutral-500'}`}>
                      · {totalQty > 0 && inspCount !== totalQty ? `${inspCount}/${totalQty}` : inspCount}자루
                    </span>
                  )}
                </button>
                {inspCount > 0 && (
                  <a href={reportUrl(r.as_id)} target="_blank" rel="noopener noreferrer" data-inspection-customer
                    className="shrink-0 h-11 lg:h-9 px-3 rounded-lg border border-neutral-200 bg-white text-xs font-semibold text-neutral-600 flex items-center justify-center hover:bg-neutral-50 hover:text-neutral-900">
                    고객화면
                  </a>
                )}
              </div>
              {inspectionMissingAtShip && (
                <p className="mt-1 text-[11px] text-amber-700 font-medium">미작성 · 출고 알림톡의 수리내역 링크가 비어 보입니다</p>
              )}
            </div>

            {/* ② 주 액션 — 딱 하나 */}
            {canFieldInbound ? (
              <Button className="w-full" onClick={handleFieldInbound} loading={updateStatus.isPending}>
                <CheckCircle size={14} />
                입고 확인 · 작업 시작
              </Button>
            ) : canSendCostNotice && isDirectVisit ? (
              <Button
                className="w-full"
                onClick={() => setConfirmAction('visit_checkout')}
                loading={updateStatus.isPending || updateFields.isPending}
              >
                🏪 방문 확정 · 현장결제
              </Button>
            ) : canVisitHandover ? (
              <Button className="w-full" onClick={() => setConfirmAction('visit_handover')} loading={updateStatus.isPending}>
                <CheckCircle size={14} />
                고객 전달 완료
              </Button>
            ) : isCourierWork ? (
              // 2026-10-19 [작업완료] · [송장 생성] 나란히 — 순서 자유. 끝난 쪽은 ✓ 표시로 바뀐다
              <div className="space-y-1.5">
                <div className="grid grid-cols-2 gap-2">
                  {workDone ? (
                    <div className="h-9 rounded-lg border border-green-200 bg-green-50 text-green-700 text-xs font-semibold flex items-center justify-center gap-1">
                      <CheckCircle size={13} />작업완료
                    </div>
                  ) : (
                    <Button
                      className="w-full"
                      disabled={busy}
                      loading={updateStatus.variables?.status === 'ready_to_ship' && busy}
                      onClick={() => updateStatus.mutate({ id: r.id, status: 'ready_to_ship', note: '작업완료' })}
                    >
                      <CheckCircle size={14} />
                      작업완료
                    </Button>
                  )}
                  {hasInvoice ? (
                    <div className="h-9 rounded-lg border border-green-200 bg-green-50 text-green-700 text-xs font-semibold flex items-center justify-center gap-1 min-w-0" title={r.invoice_number || ''}>
                      <Package size={13} className="shrink-0" /><span className="truncate">송장 {r.invoice_number}</span>
                    </div>
                  ) : (
                    <Button
                      variant={workDone ? 'primary' : 'secondary'}
                      className="w-full"
                      onClick={() => shipRepair.mutate({ id: r.id })}
                      loading={shipRepair.isPending}
                    >
                      <Truck size={14} />
                      송장 생성
                    </Button>
                  )}
                </div>
                {canMergedShip && (
                  <button type="button" onClick={() => setMergedShipOpen(true)}
                    className="block ml-auto text-[11px] font-medium text-neutral-500 hover:text-neutral-900 hover:underline">
                    다른 송장에 합포장 →
                  </button>
                )}
                {canMarkShipped && (
                  <Button className="w-full" onClick={() => setConfirmAction('mark_shipped')} loading={updateStatus.isPending}>
                    <Truck size={14} />
                    출고완료
                  </Button>
                )}
              </div>
            ) : canEpostPickup ? (
              // 170 우체국 방문접수 자동 예약 — 서버가 접수 후 입고대기로 넘긴다
              <Button className="w-full" onClick={() => setConfirmAction('epost_pickup')} loading={epostInFlight} disabled={epostInFlight}>
                <Truck size={14} />
                {epostInFlight ? '우체국 접수 중… (약 45초)' : '우체국 수거접수'}
              </Button>
            ) : primaryTransition ? (
              <Button
                className="w-full"
                disabled={busy}
                loading={updateStatus.variables?.status === primaryTransition && busy}
                onClick={() => updateStatus.mutate({ id: r.id, status: primaryTransition })}
              >
                {REPAIR_ACTION_LABEL[primaryTransition]}
              </Button>
            ) : canSendCostNotice ? (
              <Button
                className="w-full"
                onClick={() => setConfirmAction('cost_notice')}
                loading={updateStatus.isPending || sendNotify.isPending}
              >
                <Send size={14} />
                {isCostResend ? '비용 안내 재발송' : '입고 & 비용안내'}
              </Button>
            ) : null}

            {/* 비용안내 직후에도 송장을 뽑을 수 있다 (진행중·작업완료는 위 나란한 버튼) */}
            {canBookEarly && (
              <Button variant="secondary" className="w-full" onClick={() => shipRepair.mutate({ id: r.id })} loading={shipRepair.isPending}>
                <Truck size={14} />
                송장 생성
              </Button>
            )}

            {/* 방문수거 접수 단계처럼 "지금 해도 되는" 다음 행동이 하나 더 있는 경우만 흰 버튼으로 */}
            {primaryTransition && canSendCostNotice && !isDirectVisit && (
              <Button
                variant="secondary"
                className="w-full"
                onClick={() => setConfirmAction('cost_notice')}
                loading={updateStatus.isPending || sendNotify.isPending}
              >
                <Send size={14} />
                {isCostResend ? '비용 안내 재발송' : '입고 & 비용안내'}
              </Button>
            )}

            {/* ③ 결제 */}
            {canMarkPaid && (
              <Button
                variant="secondary"
                className="w-full"
                onClick={() => setConfirmAction('mark_paid')}
                loading={updateFields.isPending}
              >
                <CreditCard size={14} />
                입금확인
              </Button>
            )}

            {/* ④ 드물게 쓰는 것 — 접어둔다 */}
            {hasMore && (
              <MoreActions label={currentStatus === 'completed' ? '재점검이 필요한가요?' : '다른 처리 방법'}>
                {canEpostPickup && (
                  <SubtleButton
                    onClick={() => updateStatus.mutate({ id: r.id, status: 'pickup_scheduled', note: '우체국 직접 접수 (수동)' })}
                    disabled={busy || epostInFlight}
                  >
                    우체국에서 직접 접수했어요 — 수거접수 완료
                  </SubtleButton>
                )}
                {visibleTransitions.slice(1).map((nextStatus) => (
                  <SubtleButton
                    key={nextStatus}
                    onClick={() => updateStatus.mutate({ id: r.id, status: nextStatus })}
                    disabled={busy}
                  >
                    {REPAIR_ACTION_LABEL[nextStatus]}
                  </SubtleButton>
                ))}
                {canVisitHandover && (
                  <SubtleButton onClick={() => shipRepair.mutate({ id: r.id })} disabled={shipRepair.isPending}>
                    🚚 택배로 보내야 해요 — 송장 생성
                  </SubtleButton>
                )}
                {canManualShipFallback && (
                  <SubtleButton onClick={() => setConfirmAction('mark_shipped')} disabled={updateStatus.isPending}>
                    기사님 수거 감지가 안 돼요 — 수동 출고완료
                  </SubtleButton>
                )}
                {canDirectPickup && (
                  <SubtleButton onClick={() => setConfirmAction('direct_pickup')} disabled={updateStatus.isPending}>
                    🏪 직접 수령 (매장 전달) — 택배 없이 완료
                  </SubtleButton>
                )}
                {currentStatus === 'shipped' && (
                  <SubtleButton onClick={() => setConfirmAction('mark_delivered')} disabled={updateStatus.isPending}>
                    수동 배송완료 처리
                  </SubtleButton>
                )}
                {canRecall && (
                  r.recall_invoice_number ? (
                    <SubtleButton onClick={() => setConfirmAction('rework')} disabled={reworkRepair.isPending}>
                      {reworkRepair.isPending ? '처리 중…' : '↩ 재수거품 입고 · 재작업 시작'}
                    </SubtleButton>
                  ) : (
                    <SubtleButton onClick={() => setConfirmAction('recall_pickup')} disabled={recallPickup.isPending}>
                      {recallPickup.isPending ? '접수 중…' : '🚚 정밀 재점검 재수거 접수'}
                    </SubtleButton>
                  )
                )}
                {hasInvoice && ['cost_notified', 'repairing', 'ready_to_ship', 'shipped'].includes(currentStatus) && (
                  <DangerLink onClick={() => setConfirmAction('cancel_shipment')} disabled={cancelShipment.isPending}>
                    {cancelShipment.isPending ? '취소 중...' : '송장 취소 (기록 지우기)'}
                  </DangerLink>
                )}
              </MoreActions>
            )}

            {/* ⑤ 파괴적 액션 */}
            {!isTerminal && (
              <DangerZone>
                {filtered.includes('cancelled' as RepairStatus) && (
                  <DangerLink onClick={() => setConfirmAction('cancel_repair')} disabled={busy}>
                    복원수리 취소
                  </DangerLink>
                )}
                <DangerLink onClick={() => setConfirmAction('delete_repair')} disabled={busy}>
                  삭제
                </DangerLink>
              </DangerZone>
            )}
          </div>
        </Card>
      )}

      {/* 확인 모달들 */}
      <ConfirmModal
        open={confirmAction === 'cost_notice'}
        onClose={() => setConfirmAction(null)}
        onConfirm={handleSendCostNotice}
        title="비용 안내 발송"
        message={
          <>
            고객에게 <strong>비용 안내 알림톡</strong>이 발송됩니다.<br />금액: {formatKRW(r.total_amount)}{r.total_amount === 0 ? ' (무상 처리)' : ''}
            {/* 2026-10-22: 내역서 없음 경고 삭제 — 비용안내 알림톡엔 수리내역 링크가 없다(링크는 출고 알림톡). 경고는 출고 단계 ①-b 로 이동 */}
          </>
        }
        confirmLabel="발송"
      />
      {/* 직접방문 현장결제 — 비용확정 + 결제수단 + 입금완료 한 번에 (알림톡 없음) */}
      <ConfirmModal
        open={confirmAction === 'visit_checkout'}
        onClose={() => { setConfirmAction(null); setVisitPaid(true); }}
        onConfirm={handleVisitCheckout}
        title="방문 확정 · 현장결제"
        message={
          <div className="space-y-3">
            <div className="text-sm text-neutral-600 bg-neutral-50 rounded-lg p-2.5 leading-relaxed">
              <div>수량: 마모루 {r.qty_mamoru}자루{r.qty_other > 0 ? ` · 타사 ${r.qty_other}자루` : ''}</div>
              <div className="font-semibold text-neutral-900 mt-0.5">금액: {formatKRW(r.total_amount)}{r.total_amount === 0 ? ' (무상)' : ''}</div>
              <div className="text-xs text-neutral-400 mt-1">※ 수량이 실제와 다르면 접수정보에서 먼저 조정하세요</div>
            </div>
            <div>
              <p className="text-xs text-neutral-500 mb-1.5">결제수단</p>
              <div className="flex gap-2">
                {PAY_METHODS.map((m) => (
                  <button
                    key={m.id}
                    type="button"
                    onClick={() => setPayMethod(m.id)}
                    className={`flex-1 py-1.5 rounded-lg text-sm font-semibold border transition ${payMethod === m.id ? 'bg-neutral-900 text-white border-neutral-900' : 'bg-white text-neutral-600 border-neutral-200 hover:bg-neutral-50'}`}
                  >
                    {m.label}
                  </button>
                ))}
              </div>
            </div>
            <label className="flex items-center gap-2 cursor-pointer">
              <input
                type="checkbox"
                checked={visitPaid}
                onChange={(e) => setVisitPaid(e.target.checked)}
                className="w-4 h-4 rounded border-neutral-300 text-terracotta focus:ring-terracotta"
              />
              <span className="text-sm text-neutral-600">입금 완료로 처리 (현장 결제)</span>
            </label>
            <p className="text-xs text-neutral-400">알림톡은 발송하지 않습니다 (고객 현장 방문).</p>
          </div>
        }
        confirmLabel="현장 처리 완료"
      />
      <ConfirmModal
        open={confirmAction === 'mark_paid'}
        onClose={() => setConfirmAction(null)}
        onConfirm={handleMarkPaid}
        title="입금 확인"
        message={
          <div className="space-y-3">
            <p>{r.name}님의 입금을 확인 처리합니다.<br />금액: {formatKRW(r.total_amount)}</p>
            <div>
              <p className="text-xs text-neutral-500 mb-1.5">결제수단</p>
              <div className="flex gap-2">
                {PAY_METHODS.map((m) => (
                  <button
                    key={m.id}
                    type="button"
                    onClick={() => setPayMethod(m.id)}
                    className={`flex-1 py-1.5 rounded-lg text-sm font-semibold border transition ${payMethod === m.id ? 'bg-neutral-900 text-white border-neutral-900' : 'bg-white text-neutral-600 border-neutral-200 hover:bg-neutral-50'}`}
                  >
                    {m.label}
                  </button>
                ))}
              </div>
            </div>
          </div>
        }
        confirmLabel="입금 확인 + 알림톡"
      />
      <ConfirmModal
        open={confirmAction === 'mark_shipped'}
        onClose={() => setConfirmAction(null)}
        onConfirm={handleMarkShipped}
        title="출고 완료"
        message={<>송장 {r.invoice_number}으로 출고 완료 처리합니다.<br />고객에게 <strong>출고 알림톡</strong>이 자동 발송됩니다.</>}
        confirmLabel="출고 완료"
      />
      {/* 2026-10-08 방문 건 — 건네는 순간 완료. 미입금이면 경고만 하고 허용(입금확인은 완료 후에도 가능) */}
      <ConfirmModal
        open={confirmAction === 'visit_handover'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => {
          updateStatus.mutate({ id: r.id, status: 'completed', note: '고객 전달 완료 (매장 방문)' });
          setConfirmAction(null);
        }}
        title="고객 전달 완료"
        message={
          <>
            {r.name}님께 가위를 건넨 것으로 처리하고 이 건을 <strong>완료</strong>합니다.
            {!r.paid_at && (
              <><br /><span className="text-error font-medium">아직 입금확인 전입니다.</span> 그래도 완료할 수 있고, 입금확인은 완료 후에도 됩니다.</>
            )}
            {(r as { review_promised_at?: string | null }).review_promised_at && (
              <><br /><span className="text-neutral-500">후기 요청 알림톡은 3시간 뒤에 자동으로 나갑니다.</span></>
            )}
          </>
        }
        confirmLabel="전달 완료"
      />
      {/* 119: 택배 없이 매장에서 직접 전달 → 바로 완료 */}
      <ConfirmModal
        open={confirmAction === 'direct_pickup'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => {
          if (linkedSale && saleToo) {
            // 2026-11-22 함께 판매한 제품도 같이 건넸다 — 판매 [고객 수령 완료] 한 번으로 두 건을 끝낸다(같은 서버 경로)
            markSaleDelivered.mutate({ id: linkedSale.id, mode: 'pickup', repairIds: [r.id] }, {
              onSuccess: () => { queryClient.invalidateQueries({ queryKey: ['sale', 'linked-pending', linkedSale.id] }); },
            });
          } else {
            updateStatus.mutate({
              id: r.id,
              status: 'delivered',
              delivered_at: new Date().toISOString(),
              delivery_method: 'pickup',
              note: '직접 수령 (매장 전달)',
            });
          }
          setConfirmAction(null);
        }}
        title="직접 수령 (매장 전달)"
        message={
          <div className="space-y-2">
            <p>{r.name}님께 <strong>직접 전달</strong>(택배 없이)한 것으로 처리합니다. 배송완료 상태가 됩니다.</p>
            {linkedSale ? (
              <>
                <label data-handover-sale className="flex items-start gap-2 rounded-lg border border-neutral-200 bg-stone-50 px-3 py-2.5 cursor-pointer">
                  <input type="checkbox" className="mt-0.5" checked={saleToo} onChange={(e) => setSaleToo(e.target.checked)} />
                  <span className="text-xs leading-relaxed text-neutral-700">
                    <b className="text-stone-900">함께 판매한 제품 {linkedSale.sale_number} 도 같이 수령 완료</b>
                    <br />판매 건도 지금 끝납니다. 후기 요청은 두 건 합쳐 1통만, 바로 나갑니다.
                  </span>
                </label>
                {!saleToo && <p className="text-xs text-neutral-500">가위만 끝냅니다. {reviewOn ? '후기 요청 알림톡은 3시간 뒤에 나갑니다.' : '후기 자동발송이 꺼져 있어 후기 요청은 나가지 않습니다.'}</p>}
              </>
            ) : (
              <p className="text-xs text-neutral-500">
                {/* 2026-11-22 꺼 둔 건에도 「3시간 뒤에 나갑니다」라고 떠서 헷갈렸다 — 실제 동작대로 적는다 */}
                {!reviewOn ? '후기 자동발송이 꺼져 있어 후기 요청은 나가지 않습니다.' : r.sale_id ? '함께 판매한 제품 쪽에서 후기 요청이 이미 나갔으면 다시 보내지 않습니다. 아니면 3시간 뒤에 나갑니다.' : '후기 요청 알림톡은 3시간 뒤에 나갑니다.'}
              </p>
            )}
          </div>
        }
        confirmLabel="직접 수령 완료"
      />
      <ConfirmModal
        open={confirmAction === 'mark_delivered'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => {
          updateStatus.mutate({
            id: r.id,
            status: 'delivered',
            delivered_at: new Date().toISOString(),
            note: '수동 배송완료 처리 (ALPS 추적 fallback)',
          });
          setConfirmAction(null);
        }}
        title="수동 배송완료 처리"
        message="고객이 받으신 것으로 배송완료 처리합니다. (ALPS 자동 감지가 안 될 때 사용)"
        confirmLabel="배송완료"
      />
      <ConfirmModal
        open={confirmAction === 'recall_pickup'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => { recallPickup.mutate(r.id); setConfirmAction(null); }}
        title="정밀 재점검 재수거 접수"
        message={<>고객집 방문수거로 <strong>재수거</strong>를 접수합니다.<br />접수 후 취소는 ALPS에서 수동입니다.</>}
        confirmLabel="재수거 접수"
      />
      {/* 170 우체국 방문접수 자동 예약 — 고객이 고른 값 그대로 들어가는지 한 번 보고 누른다 */}
      <ConfirmModal
        open={confirmAction === 'epost_pickup'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => { epostPickup.mutate(r.id); setConfirmAction(null); }}
        title="우체국 수거접수"
        message={
          <div className="space-y-2 text-left">
            <p>아래 내용으로 <strong>인터넷우체국 방문접수</strong>를 예약합니다. (약 45초)</p>
            <dl className="grid grid-cols-[72px_1fr] gap-x-2 gap-y-1 text-xs bg-neutral-50 rounded-lg p-3">
              <dt className="text-neutral-500">보내는 분</dt><dd>{r.name} · {formatPhone(r.phone)}</dd>
              <dt className="text-neutral-500">주소</dt><dd>({r.postcode}) {r.address} <strong>{r.address_detail}</strong></dd>
              <dt className="text-neutral-500">수거일</dt><dd><strong>{formatDateFull(r.pickup_date)}</strong></dd>
              <dt className="text-neutral-500">보관장소</dt><dd><strong>{r.delivery_method}</strong></dd>
              <dt className="text-neutral-500">받는 분</dt><dd>마모루 매장 (우체국 이력)</dd>
              <dt className="text-neutral-500">물품</dt><dd>미용가위 · 사전결제(비대면)</dd>
            </dl>
            <p className="text-xs text-neutral-500">우체국에서 수거일을 고를 수 없거나 주소가 맞지 않으면 접수하지 않고 멈춥니다. 성공하면 입고대기로 넘어갑니다.</p>
          </div>
        }
        confirmLabel="우체국에 접수"
      />
      <ConfirmModal
        open={confirmAction === 'rework'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => { reworkRepair.mutate(r.id); setConfirmAction(null); }}
        title="재수거품 입고 · 재작업 시작"
        message={<>재수거품이 입고되었습니다. <strong>수리중으로 되돌립니다.</strong><br />재출고 시 새 송장과 출고 알림톡이 발송됩니다.</>}
        confirmLabel="재작업 시작"
      />
      {/* 수리내역서 작성/수정 — 상세패널·상세페이지 공용 (전엔 두 화면에 각각 + 버튼 3벌) */}
      <Modal
        open={showInspection}
        onClose={() => setShowInspection(false)}
        title="수리내역서"
        className="max-w-2xl max-h-[90vh] overflow-y-auto"
        preventAutoClose
      >
        <InspectionForm
          repairId={r.id}
          existingInspections={inspections}
          totalScissors={totalQty}
          onSaved={() => setShowInspection(false)}
        />
      </Modal>
      <MergedShipModal
        open={mergedShipOpen}
        onClose={() => setMergedShipOpen(false)}
        repairId={r.id}
        onSuccess={handleMergedShipSuccess}
      />
      <ConfirmModal
        open={confirmAction === 'cancel_shipment'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => cancelShipment.mutateAsync({ id: r.id })}
        title="송장 취소"
        message={
          <div className="space-y-2">
            <p>송장 <strong className="font-mono">{r.invoice_number}</strong> 기록을 지웁니다.</p>
            <p className="text-xs text-red-500">먼저 롯데 ALPS 에서 집하취소를 완료해주세요.</p>
          </div>
        }
        confirmLabel="송장 취소"
        variant="danger"
      />
      <ConfirmModal
        open={confirmAction === 'cancel_repair'}
        onClose={() => setConfirmAction(null)}
        onConfirm={() => updateStatus.mutateAsync({ id: r.id, status: 'cancelled', note: '관리자 취소' })}
        title="복원수리 취소"
        message={epostNo && !['shipped', 'delivered', 'completed'].includes(currentStatus)
          ? <>정말 이 복원수리 접수를 취소하시겠습니까?<br /><strong>⚠️ 우체국 수거 예약({epostNo})은 자동으로 취소되지 않습니다.</strong> 인터넷우체국 예약조회에서 직접 취소해 주세요.</>
          : '정말 이 복원수리 접수를 취소하시겠습니까?'}
        confirmLabel="취소 확정"
        variant="danger"
      />
      <ConfirmModal
        open={confirmAction === 'delete_repair'}
        onClose={() => setConfirmAction(null)}
        onConfirm={async () => { await deleteRepair.mutateAsync(r.id); }}
        title="복원수리 삭제"
        message={<>이 건을 <strong>완전히 삭제</strong>합니다.<br />알림톡은 발송되지 않습니다. 복구할 수 없습니다.</>}
        confirmLabel="삭제"
        variant="danger"
      />
    </>
  );
}
