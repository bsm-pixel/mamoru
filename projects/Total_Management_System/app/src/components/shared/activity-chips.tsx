import type { ActivityTypes } from '@/hooks/use-activity-types';

/** 활동유형 칩 — 색은 고객 상세 타임라인과 통일 (주문=emerald, 구매=blue, 수리=rose) */
const CHIPS: { key: 'has_order' | 'has_sale' | 'has_repair'; label: string; cls: string }[] = [
  { key: 'has_order', label: '주문', cls: 'bg-emerald-50 text-emerald-700' },
  { key: 'has_sale', label: '구매', cls: 'bg-blue-50 text-blue-700' },
  { key: 'has_repair', label: '수리', cls: 'bg-rose-50 text-rose-700' },
];

/**
 * 주의 고객 표시 (2026-12-04) — 글자 없이 작은 진회색 점. 매장에서 손님이 화면을 봐도 뜻을 알 수 없게.
 * 사유는 마우스를 올리면(title) 보인다.
 */
export function CautionDot({ title, className = '' }: { title: string; className?: string }) {
  return (
    <span data-caution-dot title={title} aria-label={title}
      className={`inline-block w-1.5 h-1.5 rounded-full bg-stone-700 align-middle cursor-help ${className}`} />
  );
}

/**
 * 고객 활동유형 칩 (주문/구매/수리) — 목록 이름 옆에 붙이는 초소형 배지.
 * types 가 없으면(로딩/활동없음) 아무것도 안 그림. 주의 고객이면 맨 앞에 작은 점.
 */
export function ActivityChips({ types, className = '' }: { types?: ActivityTypes; className?: string }) {
  if (!types) return null;
  const active = CHIPS.filter((c) => types[c.key]);
  if (active.length === 0 && !types.caution) return null;
  return (
    <span className={`inline-flex items-center gap-0.5 align-middle ${className}`}>
      {types.caution && <CautionDot title={types.caution} className="mr-0.5" />}
      {active.map((c) => (
        <span
          key={c.key}
          className={`inline-block px-1 py-px rounded text-[9px] font-semibold leading-none ${c.cls}`}
        >
          {c.label}
        </span>
      ))}
    </span>
  );
}
