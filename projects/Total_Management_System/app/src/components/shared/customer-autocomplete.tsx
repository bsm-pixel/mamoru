'use client';

import { useState, useRef, useEffect, useCallback } from 'react';
import { Search, X, Plus, User, Loader2 } from 'lucide-react';
import { useCustomerSearch, useCreateCustomer, type CustomerResult } from '@/hooks/use-customers';
import { formatPhone } from '@/lib/utils/format';
import { typingPhone } from '@/lib/utils/validate';
import { useCautionMap } from '@/hooks/use-activity-types';

export interface SelectedCustomer {
  id: string;
  name: string;
  phone: string | null;
  email: string | null;
  address_road: string | null;
  address_detail: string | null;
  postcode: string | null;
  ecount_customer_code: string | null;
  customer_type?: string;
  memo?: string | null;
  tags?: string[];
}

interface Props {
  selectedCustomer: SelectedCustomer | null;
  onSelect: (customer: SelectedCustomer) => void;
  onClear: () => void;
  /** 계약서용: email/address 필드도 신규등록 폼에 표시 */
  showExtendedFields?: boolean;
  /** 인라인 신규등록 버튼/폼 숨김. 외부에서 CustomerCreateModal 등으로 처리할 때 사용. */
  disableInlineNewForm?: boolean;
  /** 검색 칸의 id · Tab 순서 — 화면이 단축키(F8)나 Tab 순서로 이 칸을 짚을 때 */
  inputId?: string;
  inputTabIndex?: number;
}

const SOURCE_LABEL: Record<string, string> = {
  imweb: '온라인',
  consultation: '상담',
  as: '복원수리',
  manual: '수동',
  event: '이벤트',
  stock_sale: '재고판매',
};

export function CustomerAutocomplete({ selectedCustomer, onSelect, onClear, showExtendedFields, disableInlineNewForm, inputId, inputTabIndex }: Props) {
  const [query, setQuery] = useState('');
  const [debouncedQuery, setDebouncedQuery] = useState('');
  const [showDropdown, setShowDropdown] = useState(false);
  const [showNewForm, setShowNewForm] = useState(false);
  const [activeIdx, setActiveIdx] = useState(-1); // ↑↓ 로 지정한 결과 행

  // 신규 등록 폼 state
  const [newName, setNewName] = useState('');
  const [newPhone, setNewPhone] = useState('');
  const [newEmail, setNewEmail] = useState('');
  const [newAddress, setNewAddress] = useState('');

  const containerRef = useRef<HTMLDivElement>(null);
  const timerRef = useRef<NodeJS.Timeout>(undefined);
  const activeRef = useRef<HTMLButtonElement>(null);

  const { data: results = [], isLoading } = useCustomerSearch(debouncedQuery);
  const createCustomer = useCreateCustomer();
  const cautionOf = useCautionMap(); // 2026-12-04 주의 고객이면 고른 뒤 조용한 한 줄로 알림 (판매·상담·방문예약·빠른송장 공통)

  // 활성 행이 스크롤 밖이면 보이게 (setState 아님 → effect 안전)
  useEffect(() => { activeRef.current?.scrollIntoView({ block: 'nearest' }); }, [activeIdx]);

  // 디바운스 검색
  const handleQueryChange = useCallback((value: string) => {
    setQuery(value);
    setActiveIdx(-1); // 검색어 바뀌면 지정 초기화
    if (timerRef.current) clearTimeout(timerRef.current);
    if (value.length >= 2) {
      timerRef.current = setTimeout(() => setDebouncedQuery(value), 300);
      setShowDropdown(true);
      setShowNewForm(false);
    } else {
      setDebouncedQuery('');
      setShowDropdown(false);
    }
  }, []);

  // 외부 클릭 시 드롭다운 닫기
  useEffect(() => {
    function handleClickOutside(e: MouseEvent) {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setShowDropdown(false);
        setShowNewForm(false);
      }
    }
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  // 2026-11-15 최근에 고른 고객 5명 — 검색 칸을 누르면(글자를 치기 전) 먼저 보여 준다. 이 브라우저에만 저장
  const [recent, setRecent] = useState<CustomerResult[]>([]);
  const [showRecent, setShowRecent] = useState(false);
  const RECENT_KEY = 'tms.recent.customers';
  function loadRecent(): CustomerResult[] {
    try { const v = JSON.parse(localStorage.getItem(RECENT_KEY) || '[]'); return Array.isArray(v) ? v.slice(0, 5) : []; } catch { return []; }
  }
  function rememberRecent(c: CustomerResult) {
    try {
      const next = [c, ...loadRecent().filter((x) => x.id !== c.id)].slice(0, 5);
      localStorage.setItem(RECENT_KEY, JSON.stringify(next));
    } catch { /* 저장 못 해도 무시 */ }
  }

  // 고객 선택
  function handleSelect(customer: CustomerResult) {
    rememberRecent(customer);
    setShowRecent(false);
    onSelect({
      id: customer.id,
      name: customer.name,
      phone: customer.phone,
      email: customer.email,
      address_road: customer.address_road,
      address_detail: customer.address_detail,
      postcode: customer.postcode,
      ecount_customer_code: customer.ecount_customer_code,
      customer_type: (customer as unknown as { customer_type?: string }).customer_type,
      memo: (customer as unknown as { memo?: string }).memo || null,
      tags: (customer as unknown as { tags?: string[] }).tags || [],
    });
    setQuery('');
    setDebouncedQuery('');
    setShowDropdown(false);
    setShowNewForm(false);
  }

  // 신규 등록 폼 열기
  function openNewForm() {
    setNewName(query); // 검색어를 이름에 프리필
    setNewPhone('');
    setNewEmail('');
    setNewAddress('');
    setShowNewForm(true);
    setShowDropdown(false);
  }

  // 신규 등록 제출
  async function handleCreateCustomer() {
    if (!newName.trim()) return;

    const result = await createCustomer.mutateAsync({
      name: newName.trim(),
      phone: newPhone.trim() || undefined,
      email: newEmail.trim() || undefined,
      address_road: newAddress.trim() || undefined,
    });

    onSelect({
      id: result.customer.id,
      name: result.customer.name,
      phone: result.customer.phone,
      email: result.customer.email,
      address_road: result.customer.address_road,
      address_detail: result.customer.address_detail,
      postcode: result.customer.postcode,
      ecount_customer_code: result.customer.ecount_customer_code,
    });
    setQuery('');
    setDebouncedQuery('');
    setShowNewForm(false);
  }

  // 선택 완료 상태
  if (selectedCustomer) {
    return (
      <div className="space-y-2">
        <div className="flex items-center gap-2 p-2.5 rounded-lg border border-terracotta/30 bg-terracotta/5">
          <User size={14} className="text-terracotta shrink-0" />
          <div className="flex-1 min-w-0">
            <span className="text-sm font-semibold text-indigo-black">{selectedCustomer.name}</span>
            {selectedCustomer.phone && (
              <span className="text-xs text-neutral-500 ml-2">{formatPhone(selectedCustomer.phone)}</span>
            )}
          </div>
          <button title="선택 지우기" aria-label="선택 지우기"
            type="button"
            onClick={onClear}
            className="w-5 h-5 rounded-full bg-neutral-200 flex items-center justify-center hover:bg-neutral-300"
          >
            <X size={10} />
          </button>
        </div>
        {/* 선택된 고객의 연락처 (readonly) */}
        {selectedCustomer.phone && (
          <div className="text-xs text-neutral-500 px-1">
            연락처: {formatPhone(selectedCustomer.phone)}
          </div>
        )}
        {cautionOf(selectedCustomer.phone) && (
          <div data-caution-notice className="flex items-center gap-1.5 text-[11px] text-stone-600 px-1">
            <span className="inline-block w-1.5 h-1.5 rounded-full bg-stone-700 shrink-0" />
            {cautionOf(selectedCustomer.phone)}
          </div>
        )}
      </div>
    );
  }

  // 신규 등록 폼
  if (showNewForm) {
    return (
      <div ref={containerRef} className="space-y-2">
        <div className="p-3 rounded-lg border border-terracotta/30 bg-warm-ivory space-y-2">
          <p className="text-xs font-semibold text-terracotta">신규 고객 등록</p>
          <input
            type="text"
            value={newName}
            onChange={(e) => setNewName(e.target.value)}
            placeholder="고객명 *"
            className="w-full h-8 px-3 rounded border border-neutral-200 bg-white text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-1 focus:ring-terracotta/40"
          />
          <input
            type="tel"
            value={newPhone}
            onChange={(e) => setNewPhone(typingPhone(e.target.value))}
            placeholder="연락처 (010-0000-0000)"
            className="w-full h-8 px-3 rounded border border-neutral-200 bg-white text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-1 focus:ring-terracotta/40"
          />
          {showExtendedFields && (
            <>
              <input
                type="email"
                value={newEmail}
                onChange={(e) => setNewEmail(e.target.value)}
                placeholder="이메일"
                className="w-full h-8 px-3 rounded border border-neutral-200 bg-white text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-1 focus:ring-terracotta/40"
              />
              <input
                type="text"
                value={newAddress}
                onChange={(e) => setNewAddress(e.target.value)}
                placeholder="주소"
                className="w-full h-8 px-3 rounded border border-neutral-200 bg-white text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-1 focus:ring-terracotta/40"
              />
            </>
          )}
          <div className="flex gap-2 pt-1">
            <button
              type="button"
              onClick={() => { setShowNewForm(false); setShowDropdown(true); }}
              className="flex-1 h-8 rounded text-xs font-semibold bg-neutral-100 text-neutral-600 hover:bg-neutral-200"
            >
              취소
            </button>
            <button
              type="button"
              onClick={handleCreateCustomer}
              disabled={!newName.trim() || createCustomer.isPending}
              className="flex-1 h-8 rounded text-xs font-semibold bg-terracotta text-cream hover:bg-terracotta/90 disabled:opacity-50"
            >
              {createCustomer.isPending ? '등록중...' : '등록 + 선택'}
            </button>
          </div>
        </div>
      </div>
    );
  }

  // 검색 상태
  return (
    <div ref={containerRef} className="relative">
      <div className="relative">
        <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-neutral-400" />
        <input
          id={inputId}
          tabIndex={inputTabIndex}
          type="text"
          value={query}
          onChange={(e) => handleQueryChange(e.target.value)}
          onFocus={() => {
            if (debouncedQuery.length >= 2) setShowDropdown(true);
            else if (!query) { const r = loadRecent(); setRecent(r); setShowRecent(r.length > 0); }
          }}
          onBlur={() => setTimeout(() => setShowRecent(false), 150)}
          onKeyDown={(e) => {
            if (!showDropdown) return; // 드롭다운 없으면 기본 동작 유지
            if (e.key === 'ArrowDown') { e.preventDefault(); setActiveIdx((i) => Math.min(i + 1, results.length - 1)); return; }
            if (e.key === 'ArrowUp') { e.preventDefault(); setActiveIdx((i) => Math.max(i - 1, 0)); return; }
            // Esc: 드롭다운만 닫음. preventDefault/stopPropagation 으로 모달(native dialog)이 함께 닫히는 것 방지
            if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); setShowDropdown(false); setActiveIdx(-1); return; }
            // Tab = 고르고 다음 칸 (강조된 것, 없으면 첫 번째)
            if (e.key === 'Tab' && !e.shiftKey && !isLoading && results.length > 0 && query.trim()) { handleSelect(results[activeIdx >= 0 ? activeIdx : 0]); return; }
            if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) { // Ctrl+Enter 는 화면의 저장 키 — 여기서 고르지 않는다
              if (isLoading) { e.preventDefault(); return; }
              // ① ↑↓ 로 지정한 고객 선택
              if (activeIdx >= 0 && activeIdx < results.length) { e.preventDefault(); handleSelect(results[activeIdx]); return; }
              // ② 지정이 없으면 첫 번째 고객 (2026-11-15 검색 칸 규칙 통일)
              if (results.length >= 1) { e.preventDefault(); handleSelect(results[0]); return; }
              // ③ 결과 0명이면 신규 등록 폼 (인라인 허용 시)
              if (results.length === 0 && !disableInlineNewForm) { e.preventDefault(); openNewForm(); return; }
            }
          }}
          placeholder="고객명 또는 전화번호 검색..."
          className="w-full h-9 pl-8 pr-3 rounded-lg border border-neutral-200 bg-warm-ivory text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-2 focus:ring-terracotta/40"
        />
      </div>

      {/* 최근 고객 — 글자를 치기 전에만 */}
      {showRecent && !query && recent.length > 0 && (
        <div className="absolute z-50 w-full mt-1 bg-white rounded-lg border border-neutral-200 max-h-64 overflow-y-auto">
          <p className="px-3 pt-2 pb-1 text-[11px] font-semibold text-neutral-400">최근 고객</p>
          {recent.map((c) => (
            <button key={c.id} type="button" tabIndex={-1} onMouseDown={(e) => { e.preventDefault(); handleSelect(c); }}
              className="w-full px-3 py-2 text-left border-t border-neutral-50 hover:bg-neutral-50 flex items-center gap-2 min-w-0">
              <span className="text-sm font-semibold text-indigo-black shrink-0">{c.name}</span>
              {c.phone && <span className="text-xs text-neutral-500 shrink-0">{formatPhone(c.phone)}</span>}
              {c.company_name && <span className="text-xs text-neutral-400 truncate min-w-0">· {c.company_name}</span>}
            </button>
          ))}
        </div>
      )}

      {/* 드롭다운 */}
      {showDropdown && debouncedQuery.length >= 2 && (
        <div className="absolute z-50 w-full mt-1 bg-white rounded-lg border border-neutral-200 shadow-lg max-h-64 overflow-y-auto">
          {isLoading ? (
            <div className="flex items-center justify-center py-4 text-neutral-400">
              <Loader2 size={16} className="animate-spin mr-2" />
              <span className="text-xs">검색중...</span>
            </div>
          ) : results.length > 0 ? (
            <>
              {results.map((c, i) => (
                <button
                  key={c.id}
                  type="button"
                  ref={i === activeIdx ? activeRef : undefined}
                  onClick={() => handleSelect(c)}
                  onMouseEnter={() => setActiveIdx(i)}
                  className={`w-full px-3 py-2.5 text-left border-b border-neutral-50 last:border-b-0 ${
                    i === activeIdx ? 'bg-terracotta/10' : 'hover:bg-neutral-50'
                  }`}
                >
                  <div className="flex items-center gap-2 min-w-0">
                    <span className="text-sm font-semibold text-indigo-black shrink-0">{c.name}</span>
                    {c.phone && (
                      <span className="text-xs text-neutral-500 shrink-0">{formatPhone(c.phone)}</span>
                    )}
                    {/* 2026-11-23 매장명 — 같은 이름 고객을 구분 (빠른 찾기·병합 목록과 같은 「· 매장명」) */}
                    {c.company_name && (
                      <span className="text-xs text-neutral-400 truncate min-w-0">· {c.company_name}</span>
                    )}
                    <span className="text-[10px] px-1.5 py-0.5 rounded bg-neutral-100 text-neutral-500 ml-auto shrink-0">
                      {SOURCE_LABEL[c.source] || c.source}
                    </span>
                  </div>
                </button>
              ))}
              {/* 신규 등록 버튼 */}
              {!disableInlineNewForm && (
                <button
                  type="button"
                  onClick={openNewForm}
                  className="w-full px-3 py-2.5 text-left hover:bg-terracotta/5 border-t border-neutral-100 flex items-center gap-2"
                >
                  <Plus size={14} className="text-terracotta" />
                  <span className="text-sm text-terracotta font-semibold">
                    &quot;{query}&quot; 신규 등록
                  </span>
                </button>
              )}
            </>
          ) : (
            <>
              <div className="px-3 py-3 text-center">
                <p className="text-xs text-neutral-400">등록된 고객이 없습니다</p>
              </div>
              {!disableInlineNewForm && (
                <button
                  type="button"
                  onClick={openNewForm}
                  className="w-full px-3 py-2.5 text-left hover:bg-terracotta/5 border-t border-neutral-100 flex items-center gap-2"
                >
                  <Plus size={14} className="text-terracotta" />
                  <span className="text-sm text-terracotta font-semibold">
                    &quot;{query}&quot; 신규 등록
                  </span>
                </button>
              )}
            </>
          )}
        </div>
      )}
    </div>
  );
}
