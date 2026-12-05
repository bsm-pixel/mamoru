/**
 * 복원수리 꼬리표 좌우 맞춤 (2026-12-05)
 *
 * 라벨 롤마다 좌우 위치가 조금씩 달라(이번엔 오른쪽으로 2.5mm) 글자가 패드 가운데를 벗어났다.
 * repair-tag.ts 의 기준 좌표(10-25 확정값)는 그대로 두고, 그 위에 이 보정값만 더한다.
 * 값은 설정(system_settings)에 저장 — 꼬리표 출력 창에서 0.5mm씩 맞춘다. 꼬리표에만 적용(제품·시리얼 라벨 무관).
 *
 * 부호: 음수 = 왼쪽으로, 양수 = 오른쪽으로 옮김(mm).
 */

export const TAG_SHIFT_KEY = 'label.repair_tag_shift_mm';
/** 처음 값 — 2026-12-05 실물이 오른쪽으로 2.5mm 쏠려 왼쪽으로 2.5mm */
export const TAG_SHIFT_DEFAULT = -2.5;
export const TAG_SHIFT_STEP = 0.5;
export const TAG_SHIFT_MAX = 5; // 패드 폭(≈15.4mm)을 넘게 밀지 않도록

/** 숫자가 아니면 처음 값, 0.5mm 단위로 맞추고 ±5mm 안으로 */
export function clampTagShift(v: unknown): number {
  const n = typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' ? Number(v) : NaN;
  if (!Number.isFinite(n)) return TAG_SHIFT_DEFAULT;
  const stepped = Math.round(n / TAG_SHIFT_STEP) * TAG_SHIFT_STEP;
  return Math.max(-TAG_SHIFT_MAX, Math.min(TAG_SHIFT_MAX, stepped)) + 0; // +0 : -0 방지
}

/** mm → 인쇄 칸(dot). 203dpi = 1mm 에 8칸 */
export function tagShiftDots(mm: number, dpi = 203): number {
  return Math.round((clampTagShift(mm) * dpi) / 25.4);
}

/** 화면 글 — "왼쪽 2.5mm" · "오른쪽 1mm" · "보정 없음" */
export function tagShiftLabel(mm: number): string {
  const v = clampTagShift(mm);
  if (v === 0) return '보정 없음';
  return `${v < 0 ? '왼쪽' : '오른쪽'} ${Math.abs(v)}mm`;
}
