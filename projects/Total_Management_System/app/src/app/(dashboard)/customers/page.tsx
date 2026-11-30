'use client';

import { useState, useMemo } from 'react';
import { Topbar } from '@/components/layout/topbar';
import { Card } from '@/components/ui/card';
import { Badge } from '@/components/ui/badge';
import { Skeleton } from '@/components/ui/skeleton';
import { useCustomers } from '@/hooks/use-customers';
import { useIsLg } from '@/hooks/use-grid-mode';
import { CustomerCreateModal } from '@/components/customers/customer-create-modal';
import { formatKRW, formatDate, formatPhone, CUSTOMER_TYPE_LABEL, CUSTOMER_TYPE_COLOR } from '@/lib/utils/format';
import { EmptyState } from '@/components/ui/empty-state';
import { SearchInput } from '@/components/ui/search-input';
import { Pagination } from '@/components/ui/pagination';
import { SlidePanel } from '@/components/ui/slide-panel';
import { DataGrid, type GridColumn } from '@/components/ui/data-grid';
import { CustomerDetailPanel } from '@/components/customers/customer-detail-panel';
import { activitySuffix } from '@/lib/customer/display';
import { useActivityTypes, type ActivityTypes } from '@/hooks/use-activity-types';
import { ActivityChips } from '@/components/shared/activity-chips';
import { Users, Plus } from 'lucide-react';
import type { Customer } from '@/lib/supabase/types';
import { TagBadges } from '@/components/shared/tag-selector';
import { NotePreview } from '@/components/shared/customer-notes';
import { useLatestCustomerNotes, type LatestNote } from '@/hooks/use-customer-notes';
import { useSetting } from '@/hooks/use-settings';
import { useListEscape } from '@/components/layout/list-keys';
import { useUrlSelection } from '@/hooks/use-url-selection';
import { usePageSize } from '@/hooks/use-page-size';
import { cleanCustomerSearch, CUSTOMER_SEARCH_MIN } from '@/lib/customer/search-filter';
import { emptyPaneCls } from '@/lib/ui/detail-pane';

// 고객유형 라벨/색은 format.ts SSOT(CUSTOMER_TYPE_LABEL/COLOR) 사용
const SOURCE_LABEL: Record<string, string> = {
  imweb: '아임웹',
  consultation: '상담',
  as: '복원수리',
  manual: '수동',
  event: '이벤트',          // 157: 이벤트 접수로 처음 등록된 고객
  stock_sale: '재고판매',   // 157
};

const FILTER_TYPES = [
  { value: '', label: '전체' },
  { value: 'retail', label: '일반' },
  { value: 'online', label: '온라인' },
  { value: 'dealer', label: '딜러' },
  { value: 'academy', label: '아카데미' },
];

/** PC 그리드 컬럼: 고객·유형·연락처·업체·유입·총구매·미수금 (CustomerRow와 동일 필드) */
/** 2026-11-30 총구매 = 판매·복원수리·아임웹·납품 합계(API trade_total). 옛 total_spent 칸은 아무도 채우지 않아 늘 0이었다 */
function spentOf(c: Customer): number {
  return (c as Customer & { trade_total?: number }).trade_total ?? c.total_spent ?? 0;
}

const CUSTOMER_COLUMNS: GridColumn<Customer>[] = [
  {
    key: 'name', label: '고객',
    render: (c) => (
      <div className="flex items-center gap-1.5 min-w-0">
        <span className="font-semibold text-indigo-black truncate">{c.name}</span>
        {activitySuffix(c.activity_name, c.position) && (
          <span className="text-[11px] text-neutral-400 truncate">{activitySuffix(c.activity_name, c.position)}</span>
        )}
      </div>
    ),
  },
  { key: 'type', label: '유형', minor: true, render: (c) => <span className={`px-2 py-0.5 rounded text-[10.5px] font-bold ${CUSTOMER_TYPE_COLOR[c.customer_type] || CUSTOMER_TYPE_COLOR.retail}`}>{CUSTOMER_TYPE_LABEL[c.customer_type] || '일반'}</span> },
  { key: 'phone', label: '연락처', render: (c) => <span className="text-neutral-600 tabular-nums">{c.phone ? formatPhone(c.phone) : '—'}</span> },
  { key: 'company', label: '업체/매장', render: (c) => <span className="text-neutral-500 truncate">{c.company_name || '—'}</span> },
  { key: 'source', label: '유입', minor: true, render: (c) => <span className="text-neutral-400 text-xs">{SOURCE_LABEL[c.source] || c.source || '—'}</span> },
  { key: 'spent', label: '총구매', align: 'right', render: (c) => <span className="font-semibold tabular-nums text-indigo-black">{spentOf(c) > 0 ? formatKRW(spentOf(c)) : '—'}</span> },
  { key: 'outstanding', label: '미수금', align: 'right', render: (c) => (c.outstanding_balance > 0 ? <span className="font-bold tabular-nums text-red-500">{formatKRW(c.outstanding_balance)}</span> : <span className="text-neutral-300">—</span>) },
];

export default function CustomersPage() {
  const [search, setSearch] = useState('');
  const [typeFilter, setTypeFilter] = useState('');
  const [tagFilter, setTagFilter] = useState('');
  const [page, setPage] = useState(1);
  const [showAdd, setShowAdd] = useState(false);
  const [selectedId, setSelectedId] = useUrlSelection(); // 2026-11-15 고른 건을 주소(?id=)에 — 뒤로 가기 = 상세 닫기
  useListEscape(() => { if (selectedId) setSelectedId(null); }); // 2026-11-15 Esc = 상세 닫기
  const limit = usePageSize(() => setPage(1)); // 2026-11-21 세로로 긴 화면은 높이에 맞게(보통 화면 · 휴대폰은 20건 그대로)
  const availableTags = useSetting<string[]>('customer.tags', []);

  const isLg = useIsLg();

  // 2026-11-15 숨긴 고객(거래가 있어 지울 수 없는 고객을 목록에서 뺀 것) 보기
  const [showHidden, setShowHidden] = useState(false);
  // 2026-11-20 두 글자부터 찾는다 — 한 글자일 때는 전체 목록을 그대로 둔다
  const keyword = cleanCustomerSearch(search);
  const activeSearch = keyword.length >= CUSTOMER_SEARCH_MIN ? keyword : '';
  const { data, isLoading } = useCustomers({
    search: activeSearch,
    type: typeFilter || undefined,
    page,
    limit,
    hidden: showHidden || undefined,
  });
  const rawCustomers = data?.customers || [];
  // 태그 필터 (클라이언트 사이드)
  const customers = tagFilter
    ? rawCustomers.filter((c: Record<string, unknown>) => Array.isArray(c.tags) && (c.tags as string[]).includes(tagFilter))
    : rawCustomers;
  const total = tagFilter ? customers.length : (data?.total || 0);
  const totalPages = Math.ceil((data?.total || 0) / limit);
  const { data: noteMap } = useLatestCustomerNotes(customers.map((c: Customer) => c.id));
  const customerActTypes = useActivityTypes(customers.map((c: Customer) => c.phone));

  // 고객 컬럼에 활동유형 칩을 붙인 버전 (첫 컬럼만 교체)
  const columns = useMemo<GridColumn<Customer>[]>(() => [
    {
      key: 'name', label: '고객',
      render: (c) => (
        <div className="flex items-center gap-1.5 min-w-0">
          <span className="font-semibold text-indigo-black truncate">{c.name}</span>
          {activitySuffix(c.activity_name, c.position) && (
            <span className="text-[11px] text-neutral-400 truncate">{activitySuffix(c.activity_name, c.position)}</span>
          )}
          <ActivityChips types={customerActTypes(c.phone)} className="shrink-0" />
        </div>
      ),
    },
    ...CUSTOMER_COLUMNS.slice(1).map((col) => (col.key !== 'company' ? col : {
      ...col,
      // 2026-11-20 상세 주소에서 걸린 고객은 왜 나왔는지 보이게 그 주소를 적어 준다
      render: (c: Customer) => {
        const hit = addressHit(c, activeSearch);
        return hit
          ? <span className="text-neutral-500 truncate" title={hit}><span className="text-[10.5px] text-neutral-400 mr-1">주소</span>{hit}</span>
          : <span className="text-neutral-500 truncate">{c.company_name || '—'}</span>;
      },
    })),
  ], [customerActTypes, activeSearch]);

  const listContent = isLoading ? (
    <div className="p-4 space-y-3">
      {Array.from({ length: 5 }).map((_, i) => (
        <Skeleton key={i} className="h-16 w-full" />
      ))}
    </div>
  ) : customers.length === 0 ? (
    <EmptyState icon={Users} message="고객이 없습니다" action={{ label: '고객 등록', onClick: () => setShowAdd(true) }} />
  ) : (
    <div className="divide-y divide-neutral-100">
      {customers.map((c) => (
        <CustomerRow
          key={c.id}
          customer={c}
          note={noteMap?.[c.id]}
          isSelected={selectedId === c.id}
          onClick={() => setSelectedId(c.id)}
          actTypes={customerActTypes(c.phone)}
          addressHit={addressHit(c, activeSearch)}
        />
      ))}
    </div>
  );

  return (
    <>
      {/* 2026-10-19 상단바=제목+새로고침만 — [고객 추가]는 검색줄(작업 영역)로 이동 */}
      <Topbar title="고객 관리" />

      <div className="bg-stone-50 min-h-screen px-4 md:px-6 py-4 space-y-3">
        {/* 작업줄 — 검색 + [고객 추가] (2026-10-19) */}
        <div className="flex items-center gap-2">
          <div className="flex-1 min-w-0">
            <SearchInput
              value={search}
              onChange={(v) => { setSearch(v); setPage(1); }}
              placeholder="고객명 · 연락처 · 매장명 · 활동명 · 상세 주소 (두 글자 이상)"
            />
          </div>
          <button data-new-action type="button" onClick={() => setShowAdd(true)}
            className="shrink-0 h-9 px-3 rounded-xl bg-stone-900 text-white text-xs font-semibold flex items-center gap-1 whitespace-nowrap">
            <Plus size={14} />고객 추가
          </button>
        </div>
        {search.trim().length > 0 && !activeSearch && (
          <p className="text-xs text-neutral-500 px-1">두 글자 이상 입력하면 찾습니다 (고객명 · 연락처 · 업체/매장명 · 활동명 · 상세 주소)</p>
        )}
        {showHidden && (
          <p className="text-xs text-neutral-600 bg-neutral-100 rounded-lg px-3 py-2">
            숨긴 고객만 보는 중입니다. 고객을 열어 「숨김 해제」를 누르면 다시 목록에 나옵니다.
            <button type="button" onClick={() => { setShowHidden(false); setPage(1); }} className="ml-2 font-semibold underline">돌아가기</button>
          </p>
        )}

        {/* 유형 필터 칩 */}
        <div className="flex gap-1.5 overflow-x-auto pb-1 items-center">
          {FILTER_TYPES.map((f) => (
            <button
              key={f.value}
              onClick={() => { setTypeFilter(f.value); setPage(1); }}
              className={`shrink-0 px-3 py-1.5 rounded-full text-xs font-semibold transition ${
                typeFilter === f.value
                  ? 'bg-stone-900 text-white'
                  : 'bg-neutral-100 text-neutral-500 hover:bg-neutral-200'
              }`}
            >
              {f.label}
            </button>
          ))}
          <button type="button" aria-pressed={showHidden} onClick={() => { setShowHidden((v) => !v); setPage(1); }}
            className={`shrink-0 ml-auto px-3 py-1.5 rounded-full text-xs font-semibold transition ${showHidden ? 'bg-stone-900 text-white' : 'text-neutral-400 hover:text-neutral-700'}`}>
            숨긴 고객 보기
          </button>
        </div>

        {/* 태그 필터 칩 */}
        {availableTags.length > 0 && (
          <div className="flex gap-1.5 overflow-x-auto pb-1">
            <button
              onClick={() => { setTagFilter(''); setPage(1); }}
              className={`shrink-0 px-2.5 py-1 rounded-full text-[11px] font-medium transition ${
                !tagFilter ? 'bg-blue-600 text-white' : 'bg-blue-50 text-blue-600 hover:bg-blue-100'
              }`}
            >전체 태그</button>
            {availableTags.map((t) => (
              <button
                key={t}
                onClick={() => { setTagFilter(tagFilter === t ? '' : t); setPage(1); }}
                className={`shrink-0 px-2.5 py-1 rounded-full text-[11px] font-medium transition ${
                  tagFilter === t ? 'bg-blue-600 text-white' : 'bg-blue-50 text-blue-600 hover:bg-blue-100'
                }`}
              >{t}</button>
            ))}
          </div>
        )}

        {/* PC: 밀집 그리드 + 우측 상세 (카드보기·토글 폐지 — 항상 그리드) */}
        {isLg && (
          <div className="flex gap-4 h-[calc(100vh-240px)]">
            {/* 좌측: 밀집 그리드 목록 */}
            <div className="flex-1 min-w-0 overflow-auto">
              <Card padding={false}>
                {isLoading ? (
                  <div className="p-4 space-y-3">{Array.from({ length: 5 }).map((_, i) => <Skeleton key={i} className="h-14 w-full" />)}</div>
                ) : (
                  <DataGrid
                    columns={columns}
                    rows={customers}
                    getRowKey={(c) => c.id}
                    selectedKey={selectedId ?? undefined}
                    onSelect={(c) => setSelectedId(c.id)}
                    emptyMessage="고객이 없습니다"
                  />
                )}
              </Card>
              <div className="mt-2">
                <Pagination page={page} totalPages={totalPages} total={total} onPageChange={setPage} unit="명" />
              </div>
            </div>

            {/* 우측: 고객 상세 모니터 (고정폭) */}
            <div className={`w-[440px] shrink-0 overflow-y-auto ${emptyPaneCls(!!selectedId)}`}>
              {selectedId ? (
                <CustomerDetailPanel customerId={selectedId} onDeleted={() => setSelectedId(null)} />
              ) : (
                <div className="flex flex-col items-center justify-center h-60 text-neutral-400">
                  <Users size={28} className="mb-2 opacity-40" />
                  <p className="text-xs">목록에서 고객을 선택하세요</p>
                </div>
              )}
            </div>
          </div>
        )}

        {/* 모바일: 목록만 */}
        {!isLg && (
          <>
            <Card padding={false}>{listContent}</Card>
            <Pagination page={page} totalPages={totalPages} total={total} onPageChange={setPage} unit="명" />
          </>
        )}
      </div>

      <CustomerCreateModal
        open={showAdd}
        onClose={() => setShowAdd(false)}
        onCreated={() => { /* 목록 자동 갱신 (queryClient invalidation은 모달 내부에서 처리) */ }}
      />

      {/* 모바일 전용 슬라이드 패널 */}
      {!isLg && (
        <SlidePanel
          open={!!selectedId}
          onClose={() => setSelectedId(null)}
          title="고객 상세"
          className="sm:w-[640px]"
        >
          {selectedId && <CustomerDetailPanel customerId={selectedId} onDeleted={() => setSelectedId(null)} />}
        </SlidePanel>
      )}
    </>
  );
}

/* 기존 AddCustomerModal → CustomerCreateModal 공통 컴포넌트로 교체 (customer-create-modal.tsx) */

/** 검색어가 이름 · 업체명이 아니라 상세 주소에서 걸렸으면 그 주소를 돌려준다(목록에 까닭을 보여 주려고) */
function addressHit(c: Customer, keyword: string): string | null {
  if (!keyword) return null;
  const k = keyword.toLowerCase();
  const has = (v: string | null | undefined) => !!v && v.toLowerCase().includes(k);
  if (has(c.name) || has(c.company_name) || has(c.activity_name)) return null;
  return has(c.address_detail) ? c.address_detail : null;
}

function CustomerRow({ customer, note, isSelected, onClick, actTypes, addressHit: hit }: { customer: Customer; note?: LatestNote; isSelected: boolean; onClick: () => void; actTypes?: ActivityTypes; addressHit?: string | null }) {
  const c = customer;
  return (
    <div
      onClick={onClick}
      className={`flex items-center gap-4 px-4 py-3 cursor-pointer hover:bg-stone-50/60 transition ${isSelected ? 'bg-stone-100 border-l-2 border-l-stone-900' : ''}`}
    >
      <div className="flex-1 min-w-0">
        <div className="flex items-center gap-2">
          <span className="text-sm font-semibold text-stone-900 truncate">{c.name}</span>
          {activitySuffix(c.activity_name, c.position) && (
            <span className="text-xs text-neutral-400 truncate shrink-0">{activitySuffix(c.activity_name, c.position)}</span>
          )}
          <ActivityChips types={actTypes} className="shrink-0" />
          <Badge className={CUSTOMER_TYPE_COLOR[c.customer_type] || CUSTOMER_TYPE_COLOR.retail}>
            {CUSTOMER_TYPE_LABEL[c.customer_type] || '일반'}
          </Badge>
        </div>
        <div className="flex items-center gap-3 mt-1 text-xs text-neutral-500">
          {c.phone && <span>{formatPhone(c.phone)}</span>}
          {c.company_name && <span>{c.company_name}</span>}
          {hit && <span className="truncate">주소 {hit}</span>}
          <span>{SOURCE_LABEL[c.source] || c.source}</span>
          <span>{formatDate(c.created_at)}</span>
        </div>
        <TagBadges tags={(c as Record<string, unknown>).tags as string[] | undefined} />
        <NotePreview note={note} className="mt-1" />
      </div>
      <div className="text-right shrink-0">
        {spentOf(c) > 0 && (
          <p className="text-sm font-bold">{formatKRW(spentOf(c))}</p>
        )}
        {c.outstanding_balance > 0 && (
          <p className="text-xs text-red-500 font-semibold">미수 {formatKRW(c.outstanding_balance)}</p>
        )}
      </div>
    </div>
  );
}
