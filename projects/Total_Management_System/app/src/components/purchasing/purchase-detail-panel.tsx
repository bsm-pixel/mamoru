'use client';

import { useState } from 'react';
import { runLater } from '@/lib/ui/undo-toast';
import { Card } from '@/components/ui/card';
import { Badge } from '@/components/ui/badge';
import { Button } from '@/components/ui/button';
import { Skeleton } from '@/components/ui/skeleton';
import { ConfirmModal } from '@/components/ui/confirm-modal';
import { usePurchaseOrder, useUpdatePurchaseOrder, useDeletePurchaseOrder } from '@/hooks/use-purchasing';
import { formatKRW, formatDate, calcVAT, formatDateFull } from '@/lib/utils/format';
import { useProducts } from '@/hooks/use-sales';
import { useQueryClient } from '@tanstack/react-query';
import { Truck, Pencil, Minus, Plus, Trash2, X, Save, Printer } from 'lucide-react';
import toast from 'react-hot-toast';
import { POPrintModal } from '@/components/lazy-modals';
import { backdropClose } from '@/lib/ui/backdrop';
import { EscClose } from '@/components/ui/esc-close';
import { useEnterSelect } from '@/hooks/use-enter-select';
import { toneClasses } from '@/lib/ui/status-tone';
import { confirmAsk } from '@/components/ui/confirm-ask';
import { matchSearch } from '@/lib/utils/search-match';
import { DangerZone, DangerLink } from '@/components/ui/action-section';
import { MoneyInput, MoneyText } from '@/components/ui/money-input';
import { poTotals, type PoVatType } from '@/lib/purchasing/po-totals';

const STATUS_LABEL: Record<string, string> = {
  draft: '작성중', ordered: '발주완료', deposit_paid: '선납완료',
  partial: '부분입고', received: '입고완료', balance_paid: '잔금완료', cancelled: '취소',
};
const STATUS_COLOR: Record<string, string> = toneClasses({
  draft: 'cancel', ordered: 'progress', deposit_paid: 'progress', partial: 'wait', received: 'done', balance_paid: 'done', cancelled: 'cancel',
}); // 2026-11-15 상태 색 표(lib/ui/status-tone.ts)

interface Props {
  purchaseId: string;
  /** 2026-11-15 발주를 지운 뒤 — 옆 상세 칸을 닫는다(전엔 지운 발주의 버튼이 그대로 남았다) */
  onDeleted?: () => void;
}

export function PurchaseDetailPanel({ purchaseId, onDeleted }: Props) {
  const { data, isLoading } = usePurchaseOrder(purchaseId);
  const updatePO = useUpdatePurchaseOrder();
  const deletePO = useDeletePurchaseOrder();
  const queryClient = useQueryClient();
  const { data: products = [] } = useProducts();
  const [depositInput, setDepositInput] = useState('');
  const [editing, setEditing] = useState(false);
  const [editItems, setEditItems] = useState<Array<{ product_id?: string; product_name: string; sku?: string; quantity: number; unit_price: number }>>([]);
  const [editMemo, setEditMemo] = useState('');
  const [shipEdit, setShipEdit] = useState<number | null>(null); // 175 배송비 고치는 중(값) / null = 보기
  const [addSearch, setAddSearch] = useState('');
  const [editExpectedDate, setEditExpectedDate] = useState('');
  const [saving, setSaving] = useState(false);
  const [showPrint, setShowPrint] = useState(false);
  // 입고검수 모달 — 품목별 실수령 수량
  const [receiveItems, setReceiveItems] = useState<Array<{ id: string; name: string; ordered: number; already: number; received: number; unit_price: number }>>([]);
  const [showReceive, setShowReceive] = useState(false);
  const [receiving, setReceiving] = useState(false);
  // 제품 추가 후보 — 이미 담은 것 제외 + 이름·SKU 검색
  const addableProducts = products.filter((p) => {
    if (editItems.find((ei) => ei.product_id === p.id)) return false;
    const q = addSearch.trim().toLowerCase();
    if (!q) return true;
    return matchSearch(q, p.name, p.sku);
  });
  function addEditItem(p: typeof products[number]) {
    setEditItems(prev => [...prev, { product_id: p.id, product_name: p.name, sku: p.sku, quantity: 1, unit_price: p.price_purchase || p.price }]);
  }
  // 검색 결과에서 ↑↓·Enter 로 바로 담기 (결과 1개면 Enter 만으로)
  const addPick = useEnterSelect(addableProducts, (p) => { addEditItem(p); setAddSearch(''); });

  const [pendingAction, setPendingAction] = useState<{
    status: string; label: string; msg: string; variant?: 'danger' | 'default'; extra?: Record<string, unknown>;
  } | null>(null);

  if (isLoading) {
    return <div className="space-y-4"><Skeleton className="h-48" /><Skeleton className="h-32" /></div>;
  }
  if (!data?.order) {
    return (
      <div className="flex flex-col items-center justify-center h-60 text-neutral-400">
        <Truck size={28} className="mb-2 opacity-40" />
        <p className="text-sm">발주 정보를 찾을 수 없습니다</p>
      </div>
    );
  }

  const { order: po, items } = data;
  const poVatType = ((po as Record<string, unknown>).vat_type as string) || 'included';
  const poCurrency = ((po as Record<string, unknown>).currency as string) || 'KRW';
  const poRate = ((po as Record<string, unknown>).exchange_rate as number) || 1;
  const isForeign = poCurrency !== 'KRW';
  // 175 배송비 — 총액에 포함. 공급가액·부가세는 품목 기준(저장값 우선, 옛 발주는 총액−배송비로 계산)
  const shipFee = Number((po as Record<string, unknown>).shipping_fee || 0);
  const savedSupply = (po as Record<string, unknown>).supply_amount as number | undefined;
  const savedVat = (po as Record<string, unknown>).vat_amount as number | undefined;
  const { supply, vat } = savedSupply != null && savedVat != null && savedSupply + savedVat > 0
    ? { supply: savedSupply, vat: savedVat }
    : calcVAT(po.total_amount - shipFee, poVatType as 'included' | 'separate' | 'none');
  const shipEditable = po.status !== 'balance_paid' && po.status !== 'cancelled' && !po.balance_paid_at;
  const CURRENCY_SYMBOL: Record<string, string> = { KRW: '₩', USD: '$', CNY: '¥' };

  async function handleAction(status: string, extra?: Record<string, unknown>) {
    // 2026-11-21 발주 취소는 끝 상태(되돌아갈 길 없음) — 확인 뒤에도 5초 동안 되돌릴 수 있게 미뤘다가 실행
    if (status === 'cancelled') { runLater('5초 뒤 발주를 취소합니다', () => updatePO.mutate({ id: purchaseId, status, ...extra })); return; }
    await updatePO.mutateAsync({ id: purchaseId, status, ...extra });
  }

  return (
    <div className="flex-1 overflow-y-auto space-y-4 pr-1">
      {/* 헤더 */}
      <div className="flex items-center justify-between">
        <div>
          <h3 className="text-sm font-bold text-stone-900">{po.po_number}</h3>
          <p className="text-xs text-neutral-500 mt-0.5">
            {po.supplier_name} · {formatDate(po.order_date)}
            {poCurrency !== 'KRW' && <span className="ml-1 text-neutral-400">({poCurrency} 환율 {poRate})</span>}
          </p>
        </div>
        <div className="flex items-center gap-2">
          {po.status !== 'draft' && po.status !== 'cancelled' && (
            <Button variant="ghost" size="sm" onClick={() => setShowPrint(true)}>
              <Printer size={14} />발주서
            </Button>
          )}
          {(po.status === 'draft' || po.status === 'ordered' || po.status === 'deposit_paid') && !po.balance_paid_at && !editing && (
            <Button variant="ghost" size="sm" onClick={() => {
              setEditing(true);
              setEditItems(items.map((i) => ({ product_id: i.product_id || undefined, product_name: i.product_name, sku: i.sku || undefined, quantity: i.quantity, unit_price: i.unit_price })));
              setEditMemo(po.memo || '');
              setEditExpectedDate(po.expected_date || '');
            }}>
              <Pencil size={14} />
              편집
            </Button>
          )}
          {(() => {
            // 입고 전이지만 잔금까지 다 냈으면 '선납완료' 대신 '결제완료' 로
            const paidEarly = !!po.balance_paid_at && (po.status === 'ordered' || po.status === 'deposit_paid');
            return <Badge className={paidEarly ? 'bg-emerald-100 text-emerald-700' : (STATUS_COLOR[po.status] || '')}>{paidEarly ? '결제완료' : (STATUS_LABEL[po.status] || po.status)}</Badge>;
          })()}
        </div>
      </div>

      {/* 발주 정보 */}
      <Card>
        <div className="grid grid-cols-2 gap-3 text-sm">
          <div>
            <span className="text-xs text-neutral-500">매입처</span>
            <p className="font-semibold">{po.supplier_name}</p>
          </div>
          <div>
            <span className="text-xs text-neutral-500">발주일</span>
            <p>{formatDateFull(po.order_date)}</p>
          </div>
          {po.expected_date && (
            <div>
              <span className="text-xs text-neutral-500">입고 예정일</span>
              <p>{formatDateFull(po.expected_date)}</p>
            </div>
          )}
          {po.received_date && (
            <div>
              <span className="text-xs text-neutral-500">입고일</span>
              <p>{formatDateFull(po.received_date)}</p>
            </div>
          )}
        </div>
        {po.memo && <p className="mt-3 pt-3 border-t border-neutral-100 text-sm text-neutral-600">{po.memo}</p>}
      </Card>

      {/* 품목 */}
      {editing ? (
        /* ── 편집 모드 ── */
        <Card>
          <div className="flex items-center justify-between mb-2">
            <h4 className="text-xs font-semibold text-neutral-500">품목 편집</h4>
            <div className="flex gap-1">
              <Button variant="ghost" size="sm" onClick={() => setEditing(false)}><X size={14} />취소</Button>
              <Button size="sm" loading={saving} onClick={async () => {
                if (editItems.length === 0) { toast.error('품목을 추가해주세요'); return; }
                setSaving(true);
                try {
                  await updatePO.mutateAsync({
                    id: purchaseId,
                    items: editItems,
                    memo: editMemo,
                    expected_date: editExpectedDate || undefined,
                  });
                  queryClient.invalidateQueries({ queryKey: ['purchase-order', purchaseId] });
                  setEditing(false);
                  toast.success('발주 수정 완료');
                } catch (err) {
                  toast.error(String(err));
                } finally { setSaving(false); }
              }}><Save size={14} />저장</Button>
            </div>
          </div>
          {po.status !== 'draft' && (
            <p className="text-[10px] text-amber-600 mb-2">선납/발주 후 수정 — 저장 시 총액·잔금이 자동 재계산됩니다 (선납이 새 총액보다 많으면 잔금 0·과지급). 입고 후엔 수정 불가.</p>
          )}

          {/* 메모 + 예정일 */}
          <div className="grid grid-cols-2 gap-2 mb-3">
            <div>
              <label className="text-xs text-neutral-500">입고 예정일</label>
              <input type="date" value={editExpectedDate} onChange={(e) => setEditExpectedDate(e.target.value)}
                className="w-full h-8 px-2 rounded border border-neutral-200 bg-stone-50 text-xs focus:outline-none focus:ring-2 focus:ring-stone-400" />
            </div>
            <div>
              <label className="text-xs text-neutral-500">메모</label>
              <input type="text" value={editMemo} onChange={(e) => setEditMemo(e.target.value)} placeholder="메모"
                className="w-full h-8 px-2 rounded border border-neutral-200 bg-stone-50 text-xs focus:outline-none focus:ring-2 focus:ring-stone-400" />
            </div>
          </div>

          {/* 편집 품목 목록 */}
          <div className="space-y-2 mb-3">
            {editItems.map((item, idx) => (
              <div key={idx} className="flex flex-wrap items-center gap-2 py-1 border-b border-neutral-50 last:border-0">
                <div className="w-full sm:flex-1 sm:w-auto min-w-0">
                  <p className="text-xs font-medium truncate">{item.product_name}</p>
                </div>
                <div className="flex items-center gap-1">
                  <button title="수량 줄이기" aria-label="수량 줄이기" onClick={() => setEditItems(prev => prev.map((it, i) => i === idx ? { ...it, quantity: Math.max(1, it.quantity - 1) } : it))}
                    className="w-6 h-6 rounded bg-neutral-100 flex items-center justify-center hover:bg-neutral-200"><Minus size={10} /></button>
                  <span className="text-xs font-semibold w-6 text-center">{item.quantity}</span>
                  <button title="수량 늘리기" aria-label="수량 늘리기" onClick={() => setEditItems(prev => prev.map((it, i) => i === idx ? { ...it, quantity: it.quantity + 1 } : it))}
                    className="w-6 h-6 rounded bg-neutral-100 flex items-center justify-center hover:bg-neutral-200"><Plus size={10} /></button>
                </div>
                <MoneyInput value={item.unit_price} onChange={(val) => setEditItems(prev => prev.map((it, i) => i === idx ? { ...it, unit_price: val } : it))}
                  className="w-20 h-7 px-2 rounded border border-neutral-200 bg-stone-50 text-xs text-right" />
                <button title="삭제" aria-label="삭제" onClick={() => setEditItems(prev => prev.filter((_, i) => i !== idx))}
                  className="w-6 h-6 rounded bg-red-50 flex items-center justify-center hover:bg-red-100 text-red-500"><Trash2 size={10} /></button>
              </div>
            ))}
          </div>

          {/* 제품 추가 — 검색 + 스크롤 리스트 */}
          <div>
            <p className="text-xs text-neutral-400 mb-1">제품 추가</p>
            <input
              type="text"
              placeholder="제품명·SKU 검색..."
              value={addSearch}
              onChange={(e) => setAddSearch(e.target.value)}
              onKeyDown={addPick.onKeyDown}
              className="w-full h-8 px-3 mb-1.5 rounded-lg border border-neutral-200 text-xs placeholder:text-neutral-400 focus:outline-none focus:ring-1 focus:ring-neutral-300"
            />
            <div className="max-h-[200px] overflow-y-auto border border-neutral-100 rounded-lg divide-y divide-neutral-50">
              {addableProducts.length === 0 && <p className="px-3 py-3 text-xs text-neutral-400 text-center">검색 결과 없음</p>}
              {addableProducts.map((p, pi) => (
                <button key={p.id}
                  onClick={() => addEditItem(p)}
                  onMouseEnter={() => addPick.setActiveIdx(pi)}
                  className={`w-full flex items-center justify-between px-3 py-2 text-xs transition text-left ${addPick.isActive(pi) ? 'bg-neutral-100' : 'hover:bg-neutral-50'}`}>
                  <span className="truncate font-medium">{p.name}</span>
                  <span className="text-neutral-400 shrink-0 ml-2">{formatKRW(p.price_purchase || p.price)}</span>
                </button>
              ))}
            </div>
          </div>

          {/* 합계 */}
          <div className="mt-3 pt-3 border-t border-neutral-200 flex justify-between text-sm font-bold">
            <span>합계</span>
            <span className="text-stone-900">{formatKRW(editItems.reduce((s, i) => s + i.quantity * i.unit_price, 0))}</span>
          </div>
        </Card>
      ) : (
      <Card>
        <h4 className="text-xs font-semibold text-neutral-500 mb-2">발주 품목</h4>
        <div className="space-y-2">
          {items.map((item) => {
            const adjusted = item.received_quantity != null && item.received_quantity !== item.quantity;
            const lineKrw = Math.round((item.received_quantity ?? item.quantity) * item.unit_price * poRate);
            return (
            <div key={item.id} className="flex items-center justify-between py-1.5">
              <div>
                <p className="text-sm font-medium">{item.product_name}</p>
                <p className="text-xs text-neutral-500">
                  {item.sku && !item.sku.startsWith('IW-') && `${item.sku} · `}
                  {isForeign ? `${CURRENCY_SYMBOL[poCurrency]}${item.unit_price.toLocaleString()}` : formatKRW(item.unit_price)} ×{' '}
                  {adjusted ? (
                    <span className="text-orange-600 font-medium">입고 {item.received_quantity} / 주문 {item.quantity}</span>
                  ) : (
                    <>{item.quantity}{item.received_quantity != null ? ' (입고완료)' : ''}</>
                  )}
                </p>
              </div>
              <div className="text-right shrink-0">
                {isForeign && (
                  <span className="text-[10px] text-neutral-400 mr-1">{CURRENCY_SYMBOL[poCurrency]}{((item.received_quantity ?? item.quantity) * item.unit_price).toLocaleString()}</span>
                )}
                <span className={`text-sm font-bold ${adjusted ? 'text-orange-600' : ''}`}>{formatKRW(lineKrw)}</span>
              </div>
            </div>
          ); })}
        </div>
        <div className="mt-3 pt-3 border-t border-neutral-200 space-y-1">
          {/* 175 배송비(별도) — 총액에 포함, 잔금 지불 전까지 고칠 수 있음 */}
          {(shipFee > 0 || shipEditable) && (
            <div className="flex items-center justify-between text-xs text-neutral-600" data-po-shipping>
              <span>배송비 (별도)</span>
              {shipEdit !== null ? (
                <span className="flex items-center gap-1">
                  <MoneyInput value={shipEdit} onChange={(v) => setShipEdit(v)} className="w-24 h-7 px-2 rounded border border-neutral-200 text-xs" />
                  <button type="button" disabled={updatePO.isPending}
                    onClick={async () => { await updatePO.mutateAsync({ id: purchaseId, shipping_fee: shipEdit }); setShipEdit(null); }}
                    className="px-2 h-7 rounded bg-neutral-900 text-white text-[11px] disabled:opacity-50">저장</button>
                  <button type="button" onClick={() => setShipEdit(null)} className="px-2 h-7 rounded border border-neutral-200 text-[11px]">닫기</button>
                </span>
              ) : (
                <span className="flex items-center gap-2">
                  <span className="tabular-nums">{formatKRW(shipFee)}</span>
                  {shipEditable && <button type="button" onClick={() => setShipEdit(shipFee)} className="text-[11px] text-neutral-400 underline underline-offset-2 hover:text-neutral-700">{shipFee > 0 ? '고치기' : '넣기'}</button>}
                </span>
              )}
            </div>
          )}
          <div className="flex justify-between text-sm font-bold">
            <span>합계 {items.some((i) => i.received_quantity != null && i.received_quantity !== i.quantity) && <span className="text-[10px] font-normal text-orange-600">(입고 기준)</span>}</span>
            <span className="text-stone-900">{formatKRW(po.total_amount)}</span>
          </div>
          <div className="flex justify-between text-xs text-neutral-500">
            <span>공급가액 {formatKRW(supply)}</span>
            {poVatType !== 'none' && <span>부가세 {formatKRW(vat)}</span>}
            {poVatType === 'none' && <span className="text-neutral-400">부가세 미적용</span>}
          </div>
          {/* 부가세 유형 변경 (입고 전까지) */}
          {po.status !== 'received' && po.status !== 'balance_paid' && po.status !== 'cancelled' && (
            <div className="flex gap-1 mt-2">
              {([['included', '포함'], ['separate', '별도'], ['none', '미적용']] as const).map(([key, label]) => (
                <button key={key} onClick={() => {
                  if (key !== poVatType) updatePO.mutate({ id: purchaseId, vat_type: key });
                }}
                  className={`flex-1 py-1 text-[10px] rounded border transition ${poVatType === key ? 'bg-neutral-900 text-white border-neutral-900' : 'bg-white text-neutral-400 border-neutral-200 hover:border-neutral-300'}`}>
                  부가세 {label}
                </button>
              ))}
            </div>
          )}
        </div>
      </Card>
      )}

      {/* 결제 현황 */}
      <Card>
        <h4 className="text-xs font-semibold text-neutral-500 mb-2">결제 현황</h4>
        <div className="grid grid-cols-3 gap-3 text-center">
          <div>
            <p className="text-xs text-neutral-400">총액</p>
            <p className="text-sm font-bold">{formatKRW(po.total_amount)}</p>
          </div>
          <div>
            <p className="text-xs text-neutral-400">선납</p>
            <p className="text-sm font-bold text-blue-600">{formatKRW(po.deposit_amount)}</p>
          </div>
          <div>
            <p className="text-xs text-neutral-400">잔금</p>
            {po.balance_paid_at ? (
              <>
                <p className="text-sm font-bold text-green-600">{formatKRW(Math.max(0, po.total_amount - po.deposit_amount))}</p>
                <p className="text-[10px] text-green-600">지불완료 ✓ {formatDate(po.balance_paid_at)}</p>
              </>
            ) : (
              <p className={`text-sm font-bold ${po.status === 'cancelled' ? 'text-neutral-300 line-through' : po.balance_amount > 0 ? 'text-red-500' : 'text-green-600'}`}>
                {formatKRW(po.balance_amount)}
              </p>
            )}
          </div>
        </div>
      </Card>

      {/* 액션 */}
      {po.status !== 'cancelled' && po.status !== 'balance_paid' && (
        <Card>
          <h4 className="text-xs font-semibold text-neutral-500 mb-2">액션</h4>
          <div className="space-y-2">
            {po.status === 'draft' && (
              <Button className="w-full" onClick={() => setPendingAction({ status: 'ordered', label: '발주 확정', msg: '이 발주를 확정합니다.' })} disabled={updatePO.isPending}>
                발주 확정
              </Button>
            )}
            {(po.status === 'ordered' || po.status === 'draft') && (
              <div className="flex gap-2">
                <MoneyText value={depositInput} onChange={(val) => setDepositInput(val)}
                  placeholder={`선납금`}
                  className="flex-1 h-9 px-3 rounded-lg border border-neutral-200 bg-stone-50 text-sm placeholder:text-neutral-400 focus:outline-none focus:ring-2 focus:ring-stone-400" />
                <Button variant="secondary" onClick={() => setPendingAction({
                  status: 'deposit_paid', label: '선납 처리',
                  msg: `선납금 ${formatKRW(parseInt(depositInput) || Math.round(po.total_amount / 2))}을 처리합니다.`,
                  extra: { deposit_amount: parseInt(depositInput) || Math.round(po.total_amount / 2) },
                })} disabled={updatePO.isPending}>
                  선납
                </Button>
              </div>
            )}
            {(po.status === 'ordered' || po.status === 'deposit_paid' || po.status === 'partial') && (
              <Button className="w-full bg-green-600 hover:bg-green-700" onClick={() => {
                setReceiveItems(items.map((i) => {
                  const already = i.received_quantity ?? 0;
                  return { id: i.id, name: i.product_name, ordered: i.quantity, already, received: Math.max(0, i.quantity - already), unit_price: i.unit_price };
                }));
                setShowReceive(true);
              }} disabled={updatePO.isPending}>
                {po.status === 'partial' ? '추가 입고' : '입고 확인 (재고 증가)'}
              </Button>
            )}
            {/* 입고 전 잔금 지불 기록 — 업체가 발송 시작했고 잔금만 먼저 보낸 경우 */}
            {(po.status === 'ordered' || po.status === 'deposit_paid' || po.status === 'partial') && po.balance_amount > 0 && !po.balance_paid_at && (
              <Button className="w-full" variant="secondary" onClick={() => setPendingAction({
                status: 'balance_paid', label: '잔금 지불 처리',
                msg: `잔금 ${formatKRW(po.balance_amount)} 을 지불완료로 기록합니다.\n(입고 상태는 그대로 — 물건 도착 후 "입고 확인"을 누르면 자동으로 잔금완료가 됩니다)`,
              })} disabled={updatePO.isPending}>
                잔금 지불 처리 (입고 전)
              </Button>
            )}
            {po.status === 'received' && po.balance_amount > 0 && !po.balance_paid_at && (
              <Button className="w-full" onClick={() => setPendingAction({ status: 'balance_paid', label: '잔금 완료', msg: `잔금 ${formatKRW(po.balance_amount)}을 완료 처리합니다.` })} disabled={updatePO.isPending}>
                잔금 완료
              </Button>
            )}
            <DangerZone>
              <DangerLink onClick={() => setPendingAction({ status: 'cancelled', label: '발주 취소', msg: '이 발주를 취소합니다. 취소한 발주는 「취소」 탭에 남습니다.', variant: 'danger' })} disabled={updatePO.isPending}>
                발주 취소 (취소 탭으로 이동)
              </DangerLink>
            </DangerZone>
          </div>
        </Card>
      )}

      {/* 취소 건 삭제 */}
      {po.status === 'cancelled' && (
        <Card>
          <Button
            variant="ghost"
            className="w-full text-red-500 hover:text-red-600"
            onClick={async () => {
              if (!(await confirmAsk('이 발주를 영구 삭제합니다. 되돌릴 수 없습니다.'))) return;
              deletePO.mutate(purchaseId, {
                onSuccess: () => {
                  queryClient.removeQueries({ queryKey: ['purchase-order', purchaseId] });
                  onDeleted?.();
                },
              });
            }}
            disabled={deletePO.isPending}
          >
            <Trash2 size={14} />
            {deletePO.isPending ? '삭제 중...' : '발주 삭제'}
          </Button>
        </Card>
      )}

      {/* 확인 모달 */}
      {pendingAction && (
        <ConfirmModal
          open={!!pendingAction}
          onClose={() => setPendingAction(null)}
          onConfirm={() => handleAction(pendingAction.status, pendingAction.extra)}
          title={pendingAction.label}
          message={<span className="whitespace-pre-wrap">{pendingAction.msg}</span>}
          confirmLabel={pendingAction.status === 'cancelled' ? '취소 확정' : pendingAction.label}
          variant={pendingAction.variant || 'default'}
        />
      )}
      {showPrint && <POPrintModal purchaseId={purchaseId} onClose={() => setShowPrint(false)} />}

      {/* 입고검수 모달 — 품목별 실수령 수량 (제작품이라 주문≠입고 흔함) */}
      {showReceive && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4" {...backdropClose(() => { if (!receiving) setShowReceive(false); })}>
          <EscClose onClose={() => { if (!receiving) setShowReceive(false); }} />
          <div className="bg-white rounded-xl shadow-xl w-full max-w-md max-h-[85vh] flex flex-col" onClick={(e) => e.stopPropagation()}>
            <div className="p-4 border-b border-neutral-100">
              <h3 className="text-sm font-bold text-stone-900">입고 검수</h3>
              <p className="text-xs text-neutral-400 mt-0.5">이번에 받은 수량을 입력하세요. (기입고 = 이전에 받은 누적)</p>
            </div>
            <div className="p-4 overflow-y-auto flex-1 space-y-2">
              {receiveItems.map((r, idx) => {
                const cum = r.already + r.received;
                return (
                  <div key={r.id} className="flex items-center gap-2">
                    <span className="flex-1 text-sm truncate">{r.name}</span>
                    <span className="text-[11px] text-neutral-400 shrink-0">주문 {r.ordered}{r.already > 0 ? ` · 기입고 ${r.already}` : ''}</span>
                    <input type="number" min={0} value={r.received}
                      onChange={(e) => { const v = Math.max(0, parseInt(e.target.value) || 0); setReceiveItems((prev) => prev.map((it, i) => i === idx ? { ...it, received: v } : it)); }}
                      className={`w-16 h-8 px-2 rounded border text-sm text-right focus:outline-none focus:ring-1 focus:ring-neutral-300 ${cum !== r.ordered ? 'border-orange-400 bg-orange-50' : 'border-neutral-200'}`} />
                    <span className="text-[10px] text-neutral-400 w-6 shrink-0">자루</span>
                  </div>
                );
              })}
            </div>
            {(() => {
              // 이번 배치 합계 + 누적(완료 시 종료 기준) 총액
              const batchForeign = receiveItems.reduce((s, r) => s + r.received * r.unit_price, 0);
              const cumForeign = receiveItems.reduce((s, r) => s + (r.already + r.received) * r.unit_price, 0);
              const batchKrw = Math.round(batchForeign * poRate);
              const cumKrw = Math.round(cumForeign * poRate);
              // 완료 시 총액 — 계산 한 곳(po-totals) · 배송비 포함 (cumKrw 는 이미 원화라 환율 1)
              const cumTotal = poTotals({ foreignItemsTotal: cumKrw, rate: 1, vatType: poVatType as PoVatType, shippingFee: shipFee }).total;
              const fullyReceived = receiveItems.every((r) => r.already + r.received >= r.ordered);
              const newBalance = po.balance_paid_at ? 0 : Math.max(0, cumTotal - po.deposit_amount);
              const overpaid = !po.balance_paid_at && po.deposit_amount > cumTotal ? po.deposit_amount - cumTotal : 0;
              return (
                <div className="px-4 py-3 border-t border-neutral-100 text-xs space-y-1">
                  <div className="flex justify-between"><span className="text-neutral-500">이번 입고분</span><span className="font-semibold">{formatKRW(poVatType === 'separate' ? batchKrw + Math.round(batchKrw * 0.1) : batchKrw)}</span></div>
                  <div className="flex justify-between"><span className="text-neutral-500">완료 시 총액 (받은 수량 기준)</span><span className="font-semibold">{formatKRW(cumTotal)}{cumTotal !== po.total_amount && <span className="text-orange-600 ml-1">({cumTotal < po.total_amount ? '−' : '+'}{formatKRW(Math.abs(cumTotal - po.total_amount))})</span>}</span></div>
                  <div className="flex justify-between"><span className="text-neutral-500">선납</span><span className="text-blue-600">{formatKRW(po.deposit_amount)}</span></div>
                  {overpaid > 0 && <p className="text-[11px] text-amber-600">⚠ 완료 시 선납이 {formatKRW(overpaid)} 많아집니다 — 환불 또는 다음 발주 이월 검토</p>}
                  <p className="text-[10px] text-neutral-400 pt-1">
                    <b>분할 입고</b> = 이번 받은 만큼만 재고↑, 발주는 열어둠(나머지 추후 추가 입고).{' '}
                    <b>입고 완료</b> = 이번 받은 만큼 재고↑ + 발주 종료(나머지는 미입고로 받은 수량 기준 정산).
                    {fullyReceived ? ' (전량 입고 → 분할 눌러도 자동 완료)' : ''}
                  </p>
                  <p className="text-[10px] text-neutral-400">선납 {formatKRW(po.deposit_amount)} · 완료 시 잔금 {po.balance_paid_at ? '지불완료 ✓' : formatKRW(newBalance)}</p>
                </div>
              );
            })()}
            <div className="p-4 border-t border-neutral-100 flex gap-2">
              <button onClick={() => { if (!receiving) setShowReceive(false); }} disabled={receiving}
                className="px-3 py-2 rounded-lg bg-neutral-100 text-neutral-600 text-sm font-semibold hover:bg-neutral-200 disabled:opacity-50">취소</button>
              <button disabled={receiving || receiveItems.every((r) => r.received <= 0)} onClick={async () => {
                setReceiving(true);
                try {
                  await updatePO.mutateAsync({ id: purchaseId, status: 'partial', received_items: receiveItems.map((r) => ({ id: r.id, received_quantity: r.received })) });
                  queryClient.invalidateQueries({ queryKey: ['purchase-order', purchaseId] });
                  setShowReceive(false);
                } catch (err) { toast.error(String(err)); }
                finally { setReceiving(false); }
              }} className="flex-1 py-2 rounded-lg bg-orange-500 text-white text-sm font-semibold hover:bg-orange-600 disabled:opacity-50">{receiving ? '처리 중...' : '분할 입고'}</button>
              <button disabled={receiving} onClick={async () => {
                setReceiving(true);
                try {
                  await updatePO.mutateAsync({ id: purchaseId, status: 'received', received_items: receiveItems.map((r) => ({ id: r.id, received_quantity: r.received })) });
                  queryClient.invalidateQueries({ queryKey: ['purchase-order', purchaseId] });
                  setShowReceive(false);
                } catch (err) { toast.error(String(err)); }
                finally { setReceiving(false); }
              }} className="flex-1 py-2 rounded-lg bg-green-600 text-white text-sm font-semibold hover:bg-green-700 disabled:opacity-50">{receiving ? '처리 중...' : '입고 완료'}</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
