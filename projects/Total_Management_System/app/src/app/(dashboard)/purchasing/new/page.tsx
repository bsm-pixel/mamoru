'use client';

import { useState } from 'react';
import { useUnsavedGuard } from '@/hooks/use-unsaved-guard';
import { useFormDraft, DraftBanner } from '@/hooks/use-form-draft';
import { useRouter } from 'next/navigation';
import { Topbar } from '@/components/layout/topbar';
import { Card } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { useProducts } from '@/hooks/use-sales';
import { useCreatePurchaseOrder, useSupplierCatalog } from '@/hooks/use-purchasing';
import { useSetting } from '@/hooks/use-settings';
import { formatKRW, toLocalDateString } from '@/lib/utils/format';
import { SupplierSelect } from '@/components/ui/supplier-select';
import { LowStockPickerModal } from '@/components/purchasing/low-stock-picker-modal';
import { ArrowLeft, Minus, Plus, Trash2, AlertTriangle, Filter, Search } from 'lucide-react';
import type { Product } from '@/lib/supabase/types';
import { useEnterSelect } from '@/hooks/use-enter-select';
import { matchSearch } from '@/lib/utils/search-match';
import { MoneyInput } from '@/components/ui/money-input';
import { poTotals } from '@/lib/purchasing/po-totals';

interface POItem {
  product: Product | null;
  product_name: string;
  sku: string;
  quantity: number;
  unit_price: number;
}

export default function NewPurchaseOrderPage() {
  const router = useRouter();
  const { data: products = [] } = useProducts();
  const createPO = useCreatePurchaseOrder();

  const [supplierName, setSupplierName] = useState('');
  const [supplierId, setSupplierId] = useState('');
  const [orderDate, setOrderDate] = useState(toLocalDateString(new Date()));
  const [expectedDate, setExpectedDate] = useState('');
  const [memo, setMemo] = useState('');
  const [vatType, setVatType] = useState<'included' | 'separate' | 'none'>('included');
  const [currency, setCurrency] = useState<'KRW' | 'USD' | 'CNY'>('KRW');
  const [exchangeRate, setExchangeRate] = useState<number>(1);
  const [items, setItems] = useState<POItem[]>([]);
  const [shippingFee, setShippingFee] = useState(0); // 175 배송비(원, 별도)
  const [lowStockOpen, setLowStockOpen] = useState(false);
  const [catalogOnly, setCatalogOnly] = useState(false);
  const [productSearch, setProductSearch] = useState('');

  // 매입처 카탈로그 조회
  const { data: catalogData } = useSupplierCatalog(supplierId);
  const catalogProductIds = new Set((catalogData?.catalog || []).map(c => c.product_id));
  const catalogFeaturesMap = new Map((catalogData?.catalog || []).filter(c => c.features).map(c => [c.product_id, c.features]));

  const lowStockThreshold = useSetting<number>('inventory.low_stock_threshold', 3);
  const lowStockCount = products.filter(
    (p) => p.stock_quantity >= 0 && p.stock_quantity <= lowStockThreshold
  ).length;
  const [scope, setScope] = useState<'low' | 'all' | null>(null);
  const effScope = scope ?? (lowStockCount > 0 ? 'low' : 'all');
  const alreadyAddedIds = new Set(items.filter((i) => i.product?.id).map((i) => i.product!.id));

  // 매입품목 + 검색 필터링
  const displayProducts = (() => {
    let list = catalogOnly && supplierId
      ? products.filter(p => catalogProductIds.has(p.id))
      : products;
    if (productSearch) {
      list = list.filter(p => matchSearch(productSearch, p.name, p.sku, p.product_group));
    } else if (effScope === 'low') {
      // 2026-11-15 기본은 「저재고」만 — 전엔 제품 전체(버튼 175개)가 깔려 화면 길이가 4,600px 이었다. 검색하면 전체에서 찾는다
      list = list.filter((p) => p.stock_quantity >= 0 && p.stock_quantity <= lowStockThreshold);
    }
    return list;
  })();

  const foreignTotal = items.reduce((s, i) => s + i.quantity * i.unit_price, 0);
  const rate = currency !== 'KRW' && exchangeRate > 0 ? exchangeRate : 1;
  // 2026-12-01 총액 = 품목(부가세 적용) + 배송비 — 서버와 같은 계산(po-totals)
  const poCalc = poTotals({ foreignItemsTotal: foreignTotal, rate, vatType, shippingFee });
  const CURRENCY_SYMBOL: Record<string, string> = { KRW: '₩', USD: '$', CNY: '¥' };

  function addProduct(product: Product) {
    setItems((prev) => {
      const existing = prev.find((i) => i.product?.id === product.id);
      if (existing) {
        return prev.map((i) =>
          i.product?.id === product.id ? { ...i, quantity: i.quantity + 1 } : i
        );
      }
      return [...prev, {
        product,
        product_name: (product as Record<string, unknown>).purchase_name as string || product.name,
        sku: product.sku,
        quantity: 1,
        unit_price: product.price_purchase || product.price,
      }];
    });
  }

  function addMultipleProducts(selected: Product[]) {
    selected.forEach((p) => addProduct(p));
  }

  function updateItemQty(idx: number, delta: number) {
    setItems((prev) => prev.map((item, i) =>
      i === idx ? { ...item, quantity: Math.max(1, item.quantity + delta) } : item
    ));
  }

  function updateItemPrice(idx: number, price: number) {
    setItems((prev) => prev.map((item, i) =>
      i === idx ? { ...item, unit_price: price } : item
    ));
  }

  function removeItem(idx: number) {
    setItems((prev) => prev.filter((_, i) => i !== idx));
  }

  async function handleSubmit() {
    if (!supplierName.trim() || items.length === 0) return;

    await createPO.mutateAsync({
      supplier_id: supplierId || undefined,
      supplier_name: supplierName.trim(),
      order_date: orderDate,
      expected_date: expectedDate || undefined,
      memo: memo.trim() || undefined,
      vat_type: vatType,
      currency,
      exchange_rate: rate,
      ...(shippingFee > 0 ? { shipping_fee: shippingFee } : {}),
      items: items.map((i) => ({
        product_id: i.product?.id,
        product_name: i.product_name,
        sku: i.sku,
        quantity: i.quantity,
        unit_price: i.unit_price,
      })),
    });

    draft.clear(); // 저장 성공 — 임시 저장분을 지운다
    router.push('/purchasing');
  }

  // 검색 결과에서 ↑↓·Enter 로 바로 담기 (결과 1개면 Enter 만으로)
  const productPick = useEnterSelect(displayProducts, (p) => { addProduct(p); setProductSearch(''); });

  // 2026-11-15 넣다가 다른 메뉴를 누르면 한 번 묻는다 (저장 성공 뒤 스스로 이동할 때는 묻지 않음)
  const unsavedGuard = useUnsavedGuard(items.length > 0 || !!memo.trim());

  // 2026-11-21 임시 저장 — 창을 닫거나 새로고침해도 이어서 쓰기
  const draft = useFormDraft('purchase-new', 1, { supplierName, supplierId, expectedDate, memo, vatType, currency, exchangeRate, items, shippingFee }, items.length > 0 || !!memo.trim());
  const resumeDraft = () => {
    const d = draft.take();
    if (!d) return;
    setSupplierName(d.supplierName); setSupplierId(d.supplierId); setExpectedDate(d.expectedDate); setMemo(d.memo);
    setVatType(d.vatType); setCurrency(d.currency); setExchangeRate(d.exchangeRate); setItems(d.items); setShippingFee(d.shippingFee || 0);
  };

  return (
    <>
      {unsavedGuard}
      <Topbar title="발주 작성" />

      <div className="px-4 md:px-6 py-4 space-y-4">
        <DraftBanner at={draft.pendingAt} onResume={resumeDraft} onDiscard={draft.discard} />
        <Button variant="ghost" size="sm" onClick={() => router.push('/purchasing')}>
          <ArrowLeft size={14} />
          목록으로
        </Button>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
          {/* 좌측: 제품 선택 */}
          <div className="lg:col-span-2">
            <Card>
              <div className="flex items-center justify-between mb-3">
                <h3 className="text-sm font-bold text-stone-900">제품 선택</h3>
                <div className="flex items-center gap-2">
                  {supplierId && catalogProductIds.size > 0 && (
                    <button
                      onClick={() => setCatalogOnly(!catalogOnly)}
                      className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold transition ${
                        catalogOnly
                          ? 'bg-neutral-900 text-white'
                          : 'bg-neutral-100 text-neutral-500 hover:bg-neutral-200'
                      }`}
                    >
                      <Filter size={12} />
                      매입품목만 ({catalogProductIds.size})
                    </button>
                  )}
                  {lowStockCount > 0 && (
                    <button
                      onClick={() => setLowStockOpen(true)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full bg-amber-50 text-amber-600 text-xs font-semibold hover:bg-amber-100 transition"
                    >
                      <AlertTriangle size={13} />
                      저재고 {lowStockCount}건
                    </button>
                  )}
                </div>
              </div>
              <div className="relative mb-3">
                <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-neutral-400" />
                <input
                  type="text"
                  value={productSearch}
                  onChange={(e) => setProductSearch(e.target.value)}
                  placeholder="제품명, SKU, 제품군 검색..."
                  onKeyDown={productPick.onKeyDown}
                  className="w-full h-8 pl-8 pr-3 rounded-lg border border-neutral-200 bg-stone-50 text-xs placeholder:text-neutral-400 focus:outline-none focus:ring-2 focus:ring-stone-400 transition"
                />
              </div>
              {!productSearch && (
                <div className="flex items-center gap-1.5 mb-2" role="radiogroup" aria-label="보여 줄 제품">
                  {([['low', `저재고만 ${lowStockCount}`], ['all', `전체 ${products.length}`]] as const).map(([k, label]) => (
                    <button key={k} type="button" role="radio" aria-checked={effScope === k} onClick={() => setScope(k)}
                      className={`h-8 px-3 rounded-lg text-xs font-semibold border transition ${effScope === k ? 'bg-stone-900 text-white border-stone-900' : 'bg-white text-neutral-600 border-neutral-200 hover:bg-neutral-50'}`}>
                      {label}
                    </button>
                  ))}
                  <span className="text-[11px] text-neutral-400 ml-1">검색하면 전체에서 찾습니다</span>
                </div>
              )}
              {displayProducts.length === 0 && (
                <p className="py-6 text-center text-xs text-neutral-400">{productSearch ? '맞는 제품이 없습니다' : '저재고 제품이 없습니다 — [전체]를 누르거나 검색하세요'}</p>
              )}
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
                {displayProducts.map((p, pi) => {
                  const inList = items.find((i) => i.product?.id === p.id);
                  return (
                    <button
                      key={p.id}
                      onClick={() => addProduct(p)}
                      onMouseEnter={() => productPick.setActiveIdx(pi)}
                      className={`p-3 rounded-lg border text-left transition ${
                        inList
                          ? 'border-stone-900 bg-stone-100'
                          : productPick.isActive(pi)
                            ? 'border-stone-900/40 bg-neutral-100'
                            : 'border-neutral-200 bg-white hover:border-stone-900/40'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-1">
                        <p className="text-sm font-semibold text-stone-900 truncate">{p.name}</p>
                        {p.stock_quantity >= 0 && (
                          <span className={`text-xs font-bold shrink-0 ${p.stock_quantity === 0 ? 'text-red-500' : p.stock_quantity <= 3 ? 'text-amber-500' : 'text-neutral-400'}`}>
                            {p.stock_quantity}
                          </span>
                        )}
                      </div>
                      <p className="text-xs text-neutral-500">{p.sku.startsWith('IW-') ? '' : p.sku}</p>
                      <div className="flex items-center gap-1 mt-1">
                        <p className="text-xs text-neutral-600">
                          {/* 2026-11-15 「-」만 보여 왜 비었는지 알 수 없었다 — 매입가를 넣지 않은 제품이다(제품 상세에서 입력) */}
                          {p.price_purchase > 0 ? `매입가 ${formatKRW(p.price_purchase)}` : '매입가 미입력'}
                        </p>
                        {catalogFeaturesMap.has(p.id) && (
                          <span className="text-[10px] text-blue-500 truncate">{catalogFeaturesMap.get(p.id)}</span>
                        )}
                      </div>
                    </button>
                  );
                })}
              </div>
            </Card>
          </div>

          {/* 우측: 발주 정보 */}
          <div className="space-y-4">
            <Card>
              <h3 className="text-sm font-bold text-stone-900 mb-3">매입처 정보</h3>
              <div className="space-y-3">
                <div>
                  <label className="text-xs text-neutral-500">매입처 *</label>
                  <SupplierSelect
                    value={supplierId}
                    displayName={supplierName}
                    onChange={(id, name) => { setSupplierId(id); setSupplierName(name); }}
                    placeholder="매입처 선택"
                  />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="text-xs text-neutral-500">발주일</label>
                    <input
                      type="date"
                      value={orderDate}
                      onChange={(e) => setOrderDate(e.target.value)}
                      className="w-full h-9 px-3 rounded-lg border border-neutral-200 bg-stone-50 text-sm focus:outline-none focus:ring-2 focus:ring-stone-400"
                    />
                  </div>
                  <div>
                    <label className="text-xs text-neutral-500">입고 예정일</label>
                    <input
                      type="date"
                      value={expectedDate}
                      onChange={(e) => setExpectedDate(e.target.value)}
                      className="w-full h-9 px-3 rounded-lg border border-neutral-200 bg-stone-50 text-sm focus:outline-none focus:ring-2 focus:ring-stone-400"
                    />
                  </div>
                </div>
                <div>
                  <label className="text-xs text-neutral-500">메모</label>
                  <input
                    type="text"
                    value={memo}
                    onChange={(e) => setMemo(e.target.value)}
                    placeholder="메모 (선택)"
                    className="w-full h-9 px-3 rounded-lg border border-neutral-200 bg-stone-50 text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-2 focus:ring-stone-400"
                  />
                </div>
                {/* 통화 + 환율 */}
                <div>
                  <label className="text-xs text-neutral-500">통화</label>
                  <div className="flex gap-1.5 mt-1">
                    {(['KRW', 'USD', 'CNY'] as const).map((c) => (
                      <button key={c} type="button" onClick={() => { setCurrency(c); if (c === 'KRW') setExchangeRate(1); }}
                        className={`flex-1 py-1.5 text-xs rounded-md border transition ${currency === c ? 'bg-neutral-900 text-white border-neutral-900' : 'bg-white text-neutral-500 border-neutral-200'}`}>
                        {c === 'KRW' ? '₩ 원화' : c === 'USD' ? '$ 달러' : '¥ 위안'}
                      </button>
                    ))}
                  </div>
                </div>
                {currency !== 'KRW' && (
                  <div>
                    <label className="text-xs text-neutral-500">환율 (1 {currency} = ₩)</label>
                    <input
                      type="number"
                      value={exchangeRate || ''}
                      onChange={(e) => setExchangeRate(Number(e.target.value) || 0)}
                      placeholder="예: 195"
                      className="w-full h-9 px-3 rounded-lg border border-neutral-200 bg-stone-50 text-sm focus:outline-none focus:ring-2 focus:ring-stone-400"
                    />
                  </div>
                )}
              </div>
            </Card>

            {/* 품목 목록 */}
            <Card>
              <h3 className="text-sm font-bold text-stone-900 mb-3">발주 품목 ({items.length})</h3>
              {items.length === 0 ? (
                <p className="text-xs text-neutral-400 text-center py-4">제품을 선택해주세요</p>
              ) : (
                <div className="space-y-3">
                  {items.map((item, idx) => (
                    <div key={idx} className="border-b border-neutral-50 pb-2 last:border-0">
                      <div className="flex items-center justify-between">
                        <p className="text-sm font-medium truncate flex-1">{item.product_name}</p>
                        <button title="삭제" aria-label="삭제" onClick={() => removeItem(idx)} className="w-6 h-6 rounded bg-red-50 flex items-center justify-center hover:bg-red-100 text-red-500">
                          <Trash2 size={12} />
                        </button>
                      </div>
                      <div className="flex items-center gap-2 mt-1">
                        <div className="flex items-center gap-1">
                          <button title="수량 줄이기" aria-label="수량 줄이기" onClick={() => updateItemQty(idx, -1)} className="w-6 h-6 rounded bg-neutral-100 flex items-center justify-center hover:bg-neutral-200">
                            <Minus size={12} />
                          </button>
                          <input
                            type="number"
                            value={item.quantity}
                            onChange={(e) => {
                              const val = Math.max(1, parseInt(e.target.value) || 1);
                              setItems((prev) => prev.map((it, i) => i === idx ? { ...it, quantity: val } : it));
                            }}
                            className="w-10 h-6 text-sm font-semibold text-center rounded border border-neutral-200 bg-transparent [appearance:textfield] [&::-webkit-inner-spin-button]:appearance-none"
                          />
                          <button title="수량 늘리기" aria-label="수량 늘리기" onClick={() => updateItemQty(idx, 1)} className="w-6 h-6 rounded bg-neutral-100 flex items-center justify-center hover:bg-neutral-200">
                            <Plus size={12} />
                          </button>
                        </div>
                        <span className="text-xs text-neutral-500">x</span>
                        <MoneyInput
                          value={item.unit_price}
                          onChange={(val) => updateItemPrice(idx, val)}
                          className="w-24 h-7 px-2 rounded border border-neutral-200 bg-stone-50 text-xs text-right"
                        />
                        <span className="text-xs font-semibold ml-auto">
                          {currency !== 'KRW' && <span className="text-neutral-400 mr-1">{CURRENCY_SYMBOL[currency]}{(item.quantity * item.unit_price).toLocaleString()}</span>}
                          {formatKRW(Math.round(item.quantity * item.unit_price * rate))}
                        </span>
                      </div>
                    </div>
                  ))}
                </div>
              )}

              {/* 부가세 유형 */}
              <div className="mt-3 pt-3 border-t border-neutral-200">
                <label className="text-xs font-semibold text-neutral-600 mb-2 block">부가세 유형</label>
                <div className="flex gap-1.5 mb-3">
                  {([['included', '포함'], ['separate', '별도'], ['none', '미적용']] as const).map(([key, label]) => (
                    <button key={key} type="button" onClick={() => setVatType(key)}
                      className={`flex-1 py-1.5 text-xs rounded-md border transition ${vatType === key ? 'bg-neutral-900 text-white border-neutral-900' : 'bg-white text-neutral-500 border-neutral-200'}`}>
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              {items.length > 0 && (
                <div className="space-y-1">
                  {(() => {
                    const { supply, vat } = poCalc;
                    const payment = poCalc.total;
                    return (
                      <div className="space-y-0.5">
                        <div className="flex justify-between text-xs text-neutral-500">
                          <span>공급가액</span>
                          <span>{formatKRW(supply)}</span>
                        </div>
                        {vatType !== 'none' && (
                          <div className="flex justify-between text-xs text-neutral-500">
                            <span>부가세 (10%)</span>
                            <span>{formatKRW(vat)}</span>
                          </div>
                        )}
                        {currency !== 'KRW' && (
                          <div className="flex justify-between text-xs text-neutral-400 pt-1">
                            <span>외화 합계</span>
                            <span>{CURRENCY_SYMBOL[currency]}{foreignTotal.toLocaleString()} × {rate} = </span>
                          </div>
                        )}
                        {/* 175 배송비(별도) — 총액·잔금에 포함 */}
                        <div className="flex items-center justify-between text-xs text-neutral-500 pt-1" data-po-new-shipping>
                          <span>배송비 (별도)</span>
                          <MoneyInput value={shippingFee} onChange={(v) => setShippingFee(v)} placeholder="0"
                            className="w-28 h-7 px-2 rounded border border-neutral-200 bg-white text-xs" />
                        </div>
                        <div className="flex justify-between text-sm font-bold pt-1">
                          <span>합계 (KRW)</span>
                          <span className="text-stone-900">{formatKRW(payment)}</span>
                        </div>
                      </div>
                    );
                  })()}
                </div>
              )}
            </Card>

            <Button
              className="w-full"
              disabled={!supplierName.trim() || items.length === 0 || createPO.isPending}
              onClick={handleSubmit}
            >
              {createPO.isPending ? '생성 중...' : `발주 생성 (${formatKRW(poCalc.total)})`}
            </Button>
          </div>
        </div>
      </div>

      <LowStockPickerModal
        open={lowStockOpen}
        onClose={() => setLowStockOpen(false)}
        products={catalogOnly && supplierId ? displayProducts : products}
        threshold={lowStockThreshold}
        alreadyAddedIds={alreadyAddedIds}
        onAdd={addMultipleProducts}
      />
    </>
  );
}
