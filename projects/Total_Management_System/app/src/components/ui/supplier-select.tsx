'use client';

import { useState, useRef, useEffect } from 'react';
import { useCustomers } from '@/hooks/use-customers';
import { ChevronDown, X } from 'lucide-react';
import { useEnterSelect } from '@/hooks/use-enter-select';
import { matchSearch } from '@/lib/utils/search-match';

interface SupplierSelectProps {
  value: string;          // supplier_id
  displayName?: string;   // 초기 표시용 이름
  onChange: (id: string, name: string) => void;
  placeholder?: string;
}

export function SupplierSelect({ value, displayName, onChange, placeholder = '매입처 선택' }: SupplierSelectProps) {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState('');
  const ref = useRef<HTMLDivElement>(null);

  const { data } = useCustomers({ type: 'supplier', limit: 50 });
  const suppliers = data?.customers || [];

  const filtered = search
    ? suppliers.filter((s) => matchSearch(search, s.name, s.company_name, s.phone))
    : suppliers;

  const selectedName = displayName || suppliers.find((s) => s.id === value)?.name || '';

  // 외부 클릭 시 닫기
  useEffect(() => {
    function handleClick(e: MouseEvent) {
      if (ref.current && !ref.current.contains(e.target as Node)) setOpen(false);
    }
    document.addEventListener('mousedown', handleClick);
    return () => document.removeEventListener('mousedown', handleClick);
  }, []);

  function handleSelect(id: string, name: string) {
    onChange(id, name);
    setSearch('');
    setOpen(false);
  }

  function handleClear() {
    onChange('', '');
    setSearch('');
  }

  // 검색 결과에서 ↑↓·Enter 로 바로 선택 (결과 1개면 Enter 만으로)
  const pick = useEnterSelect(filtered, (s) => handleSelect(s.id, s.company_name || s.name));

  return (
    <div ref={ref} className="relative">
      <div
        data-supplier-select
        onClick={() => setOpen(!open)}
        className="w-full h-9 px-3 rounded-lg border border-neutral-200 bg-warm-ivory text-sm flex items-center cursor-pointer hover:border-neutral-300 focus-within:ring-2 focus-within:ring-terracotta/40"
      >
        {value && selectedName ? (
          <div className="flex items-center justify-between w-full">
            <span className="truncate">{selectedName}</span>
            <button title="선택 지우기" aria-label="선택 지우기"
              onClick={(e) => { e.stopPropagation(); handleClear(); }}
              className="w-5 h-5 rounded flex items-center justify-center hover:bg-neutral-200"
            >
              <X size={12} />
            </button>
          </div>
        ) : (
          <div className="flex items-center justify-between w-full text-neutral-400">
            <span>{placeholder}</span>
            <ChevronDown size={14} />
          </div>
        )}
      </div>

      {open && (
        <div className="absolute z-50 mt-1 w-full bg-white border border-neutral-200 rounded-lg shadow-lg max-h-60 overflow-hidden">
          <div className="p-2 border-b border-neutral-100">
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="매입처 검색..."
              onKeyDown={pick.onKeyDown}
              autoFocus
              className="w-full h-8 px-2 rounded border border-neutral-200 bg-neutral-50 text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-1 focus:ring-terracotta/40"
            />
          </div>
          <div className="overflow-y-auto max-h-44">
            {filtered.length === 0 ? (
              <p className="text-xs text-neutral-400 text-center py-3">매입처 없음</p>
            ) : (
              filtered.map((s, si) => (
                <button
                  key={s.id}
                  onClick={() => handleSelect(s.id, s.company_name || s.name)}
                  onMouseEnter={() => pick.setActiveIdx(si)}
                  className={`w-full text-left px-3 py-2 text-sm transition ${pick.isActive(si) ? 'bg-neutral-100' : 'hover:bg-neutral-50'} ${
                    s.id === value ? 'bg-terracotta/5 text-terracotta font-medium' : ''
                  }`}
                >
                  <p className="truncate">
                    {s.company_name || s.name}
                    {/* 2026-12-01 납품처이면서 매입처로도 쓰는 거래처 — 구분 표시 */}
                    {s.customer_type !== 'supplier' && <span className="ml-1.5 text-[10px] px-1 py-0.5 rounded bg-neutral-100 text-neutral-500 align-middle">납품처</span>}
                  </p>
                  {s.company_name && s.name !== s.company_name && (
                    <p className="text-xs text-neutral-400 truncate">{s.name}</p>
                  )}
                </button>
              ))
            )}
          </div>
        </div>
      )}
    </div>
  );
}
