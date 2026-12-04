'use client';

import { useCallback } from 'react';
import { useQuery } from '@tanstack/react-query';
import { createClient } from '@/lib/supabase/client';
import { CAUTION_TAG, cautionReason, cautionTitle } from '@/lib/customer/caution';

/** 한 고객의 활동유형 (아임웹주문 / 오프라인구매 / 복원수리) */
export interface ActivityTypes {
  has_order: boolean;
  has_sale: boolean;
  has_repair: boolean;
  /** 2026-12-04 주의 고객이면 마우스를 올렸을 때 보일 글(사유 · 날짜) — 칩 앞 작은 점으로 표시 */
  caution?: string;
}

function normalizePhone(phone?: string | null): string {
  return (phone || '').replace(/\D/g, '');
}

/** 주의 고객 전체(몇 명 안 됨) — 전화번호 → 사유 글. 고객 상세에서 표시를 바꾸면 ['caution-customers'] 를 새로 받는다 */
export function useCautionMap() {
  const supabase = createClient();
  const { data } = useQuery({
    queryKey: ['caution-customers'],
    staleTime: 5 * 60_000,
    queryFn: async () => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const { data, error } = await (supabase as any).from('customers').select('phone_normalized, memo')
        .contains('tags', [CAUTION_TAG]).is('merged_into_id', null);
      if (error) throw error;
      const map: Record<string, string> = {};
      for (const row of (data || []) as Array<{ phone_normalized: string | null; memo: string | null }>) {
        const p = normalizePhone(row.phone_normalized);
        if (p) map[p] = cautionTitle(cautionReason(row.memo));
      }
      return map;
    },
  });
  return useCallback((phone?: string | null): string | undefined => {
    const p = normalizePhone(phone);
    return p ? data?.[p] : undefined;
  }, [data]);
}

/**
 * 여러 전화번호의 활동유형을 배치로 조회 (RPC get_activity_types_by_phones).
 * 목록 화면에서 보이는 고객들의 phone 을 모아 한 번에 조회 → 행마다 칩 렌더.
 * 2026-12-04 주의 고객 표시도 여기서 같이 붙인다 — 이 칩을 쓰는 모든 목록(상담·복원수리·판매·주문·고객…)에 한 번에 나온다.
 * @returns (phone) => ActivityTypes | undefined  — 정규화 전화번호로 조회하는 lookup 함수
 */
export function useActivityTypes(phones: (string | null | undefined)[]) {
  const supabase = createClient();
  const normalized = Array.from(new Set(phones.map(normalizePhone).filter(Boolean)));
  const key = normalized.slice().sort().join(',');
  const cautionOf = useCautionMap();

  const { data } = useQuery({
    queryKey: ['activity-types', key],
    enabled: normalized.length > 0,
    staleTime: 60_000,
    queryFn: async () => {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const { data, error } = await (supabase as any).rpc('get_activity_types_by_phones', { phones: normalized });
      if (error) throw error;
      const map: Record<string, ActivityTypes> = {};
      for (const row of (data || []) as Array<ActivityTypes & { phone: string }>) {
        map[row.phone] = { has_order: row.has_order, has_sale: row.has_sale, has_repair: row.has_repair };
      }
      return map;
    },
  });

  return useCallback(
    (phone?: string | null): ActivityTypes | undefined => {
      const base = data?.[normalizePhone(phone)];
      const caution = cautionOf(phone);
      if (caution) return { has_order: !!base?.has_order, has_sale: !!base?.has_sale, has_repair: !!base?.has_repair, caution };
      return base;
    },
    [data, cautionOf]
  );
}
