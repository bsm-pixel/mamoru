/**
 * 복원수리 상태 전이 규칙
 * 서버(API)와 클라이언트(UI) 모두에서 공유
 */

import type { RepairStatus } from '@/lib/supabase/types';
import { toneClasses } from '@/lib/ui/status-tone';

type TransitionMap = Record<string, RepairStatus[]>;

/** 복원수리 상태 전이 맵 (v3 — payment_confirmed 파이프라인 분리) */
const REPAIR_TRANSITIONS: TransitionMap = {
  intake:             ['pickup_scheduled', 'cost_notified', 'cancelled'],
  pickup_scheduled:   ['cost_notified', 'cancelled'],
  cost_notified:      ['repairing', 'cancelled'],   // payment_confirmed 제거
  // 119: 'delivered' 추가 = 택배 없이 매장에서 직접 수령(직접수령) 단축 완료
  // 2026-10-19 'shipped' 추가 = 송장이 진행중에 먼저 나간 건의 수동 출고완료(롯데 수거 감지 실패 시 비상용)
  repairing:          ['ready_to_ship', 'shipped', 'delivered', 'cancelled'],  // R1: ready_to_ship 활성 승격
  shipped:            ['delivered'],
  delivered:          ['completed'],
  completed:          [],
  cancelled:          [],
  ready_to_ship:      ['shipped', 'delivered'],  // R1: 활성 상태로 승격 (+직접수령)
  // 레거시 호환 (기존 데이터)
  picked_up:          ['cost_notified', 'cancelled'],
  inspecting:         ['cost_notified', 'cancelled'],
  payment_confirmed:  ['repairing', 'cancelled'],    // 레거시 데이터 전이용
};

/** 주어진 상태에서 전이 가능한 상태 목록 */
export function getAllowedRepairTransitions(currentStatus: RepairStatus): RepairStatus[] {
  return REPAIR_TRANSITIONS[currentStatus] || [];
}

/** 전이 가능 여부 검증 */
export function isValidRepairTransition(from: RepairStatus, to: RepairStatus): boolean {
  return getAllowedRepairTransitions(from).includes(to);
}

/**
 * 판매와 함께 손으로 건넬 수 있는 수리 건인가 (2026-11-22)
 *   출장에서 제품 판매와 가위 수리를 함께 받은 건(repairs.sale_id)을 한 번에 건넬 때 —
 *   판매 [고객 수령 완료] 와 복원수리 [직접 수령] 이 같은 조건을 쓴다(서버 · 화면 공용).
 *   작업이 끝났거나 진행 중이고, 송장이 없고, 매장 방문 건이 아니어야 한다(방문 건은 「고객 전달 완료」로 따로 끝난다).
 */
export function canHandoverWithSale(r: { status: string; invoice_number?: string | null; proceed_type?: string | null }): boolean {
  // 2026-12-01 출장 맡김(출장수거)만 — 매장에서 맡아 택배로 돌려보내는 건(직접발송 흐름)은 제품을 건넬 때 같이 닫으면 안 된다
  return ['repairing', 'ready_to_ship'].includes(r.status) && !r.invoice_number && r.proceed_type === '출장수거';
}

/** 상태 순서 (진행도 계산용) — payment_confirmed 제거 */
export const REPAIR_STATUS_ORDER: RepairStatus[] = [
  'intake',
  'pickup_scheduled',
  'cost_notified',
  'repairing',
  'ready_to_ship',  // R1: 활성 추가 (표시명 작업완료)
  'shipped',
  'delivered',
  'completed',
];

/** 상태 한글 라벨 */
export const REPAIR_STATUS_LABEL: Record<string, string> = {
  intake: '신규접수',
  pickup_scheduled: '입고대기',
  cost_notified: '작업중',
  payment_confirmed: '작업중',  // 레거시
  repairing: '작업중',
  ready_to_ship: '작업완료',    // 2026-10-19 출고대기→작업완료 (DB 값 그대로, 표시만. 송장 여부와 무관한 "수리 끝" 상태)
  shipped: '출고완료',
  delivered: '배송완료',
  completed: '완료',
  cancelled: '취소',
  // 레거시
  picked_up: '입고완료',
  inspecting: '검수중',
};

/** 상태 색상 (Tailwind 클래스) */
export const REPAIR_STATUS_COLOR: Record<string, string> = toneClasses({
  intake: 'progress', pickup_scheduled: 'progress', cost_notified: 'wait', payment_confirmed: 'progress', repairing: 'progress', shipped: 'done', delivered: 'done', completed: 'done', cancelled: 'cancel', picked_up: 'progress', inspecting: 'progress', ready_to_ship: 'wait',
}); // 2026-11-15 상태 색 표(lib/ui/status-tone.ts)

/** 상태 전이 → 버튼 라벨 매핑 */
export const REPAIR_ACTION_LABEL: Record<string, string> = {
  intake: '접수',
  pickup_scheduled: '수거접수 완료',
  cost_notified: '입고 & 비용안내',
  repairing: '작업 시작',
  shipped: '출고',
  delivered: '배송완료',
  completed: '완료',
  cancelled: '취소',
  // 레거시
  picked_up: '입고완료',
  inspecting: '검수 시작',
  ready_to_ship: '작업완료',
};

/** 진행방식별 분기 라벨 (방문수거 intake → "수거접수 필요") */
export function getRepairDisplayLabel(status: RepairStatus, proceedType?: string | null): string {
  if (status === 'intake' && proceedType === '방문수거') return '수거접수 필요';
  if (status === 'intake' && proceedType === '직접방문') return '방문예정';
  if (status === 'intake' && proceedType === '출장수거') return '입고대기'; // 165: 출장 현장에서 맡아 옴 — 사무실 입고만 남음
  return REPAIR_STATUS_LABEL[status] || status;
}

/** 진행방식별 허용 전이 필터 */
export function getFilteredRepairTransitions(
  status: RepairStatus,
  proceedType?: string | null
): RepairStatus[] {
  const all = getAllowedRepairTransitions(status);
  if (status === 'intake' && proceedType === '방문수거') {
    return all.filter(s => s !== 'cost_notified'); // 방문수거: 수거접수 먼저
  }
  if (status === 'intake' && proceedType !== '방문수거') {
    return all.filter(s => s !== 'pickup_scheduled'); // 직접발송: 수거접수 스킵
  }
  return all;
}
