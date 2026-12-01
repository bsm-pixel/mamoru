'use client';

/**
 * 제품군(리뷰 그룹) 바꿀 때 후기 옮기기 — 제품 상세 · 일괄 수정 표 공용 (2026-12-01)
 *
 * 후기는 들어올 때 제품군을 후기 자체에 복사해 둔다. 제품의 제품군만 A2 → 피오나로 바꾸면
 * A2로 저장된 예전 후기가 상품 상세에서 빠진다. 묶인 후기가 있으면 저장 전에 묻는다.
 */
import toast from 'react-hot-toast';
import { confirmAsk } from '@/components/ui/confirm-ask';

/** 'all' = 저장 뒤 제품군 이름을 제품·후기 전부 바꿈 / 'only' = 바꾸는 제품만 / null = 저장 취소 */
export type GroupMoveChoice = 'all' | 'only' | null;

/** excludeIds: 지금 함께 바꾸는 제품들 — 「다른 제품 N개」에서 뺀다 */
export async function askGroupMove(oldGroup: string, newGroup: string, excludeIds: string[]): Promise<GroupMoveChoice> {
  const from = oldGroup.trim();
  const to = newGroup.trim();
  if (!from || !to || from === to) return 'only'; // 비우거나 처음 넣는 경우엔 옮길 후기 없음
  let usage: { reviews: number; otherProducts: number };
  try {
    const qs = new URLSearchParams({ group: from, exclude: excludeIds.join(',') });
    const res = await fetch(`/api/products/group?${qs.toString()}`);
    if (!res.ok) throw new Error(await res.text());
    usage = await res.json();
  } catch {
    toast.error('제품군에 묶인 후기 수를 확인하지 못했습니다. 잠시 뒤 다시 저장해 주세요');
    return null;
  }
  if (usage.reviews === 0) return 'only';
  const others = usage.otherProducts > 0 ? `\n「${from}」를 쓰는 다른 제품 ${usage.otherProducts}개도 함께 「${to}」로 바뀝니다.` : '';
  if (await confirmAsk(
    `후기 ${usage.reviews}개도 「${to}」로 옮길까요?\n「${from}」로 묶인 후기 ${usage.reviews}개가 「${to}」 상세 페이지에 그대로 나오게 합니다.${others}`,
    { confirmLabel: usage.otherProducts > 0 ? '제품군 전체 이름 바꾸기' : '후기도 같이 옮기기' },
  )) return 'all';
  if (await confirmAsk(
    `제품만 「${to}」로 바꿀까요?\n후기 ${usage.reviews}개는 「${from}」에 남아, 바꾼 제품의 상세 페이지에는 나오지 않습니다.`,
    { confirmLabel: '제품만 바꾸기' },
  )) return 'only';
  return null;
}

/** 제품 저장이 끝난 뒤 호출 — 제품군 이름을 남은 제품·후기 전부 바꾼다 */
export async function moveGroup(from: string, to: string): Promise<boolean> {
  const res = await fetch('/api/products/group', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ from: from.trim(), to: to.trim() }),
  });
  const d = await res.json().catch(() => ({}));
  if (!res.ok) { toast.error(`제품은 저장했지만 후기를 옮기지 못했습니다: ${d.error || res.statusText}`); return false; }
  toast.success(`후기 ${d.reviews}개${d.products > 0 ? ` · 다른 제품 ${d.products}개` : ''}를 「${to.trim()}」로 옮겼습니다`);
  return true;
}
