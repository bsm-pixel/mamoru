/**
 * 입고 대기 판매 — 2026-12-01 (마이그 176 offline_sale_items.awaiting_qty)
 *
 * 판매 한 건 안의 두 흐름을 나눈다:
 *   · 돈 · 고객 흐름 → 주문받는 즉시 판매 등록(매출 · 미수금 · 고객 이력)
 *   · 물건 흐름     → 실물이 있을 때 재고에서 뺀다
 * 재고가 모자란 채 판매하면(발주는 했고 아직 입고 전) 모자란 수량을 품목의 awaiting_qty 에 적고 재고는 건드리지 않는다.
 * 전엔 「0 − 1 → 0」으로 잘려 빚이 사라지고, 입고하면 재고가 실제보다 1개 많아졌다(아임웹에도 1개 팔 수 있다고 나감).
 *
 * awaiting_qty 가 줄어드는 곳(=그때 재고에서 뺀다):
 *   1) 발주 입고 — 받은 수량을 오래된 입고 대기 판매부터 먼저 채운다. 남는 것만 재고 · 아임웹에 더한다
 *      (아임웹은 예약된 물건을 「판매 가능」으로 한 번도 보지 않는다)
 *   2) 판매 상세 [재고에서 빼기] · 출고 · 고객 수령 완료 — 그때 남은 입고 대기분을 뺀다
 * 판매 취소 · 반품은 실제로 뺀 수량(quantity − awaiting_qty)만 되돌린다.
 */
import { isStockUntracked } from '@/lib/inventory/untracked';

export interface BackorderLine {
  product_id?: string | null;
  quantity: number;
  serial_ids?: string[];
  manual_serials?: string[];
  /** 판매 입력에서 「입고 대기로 등록」에 동의한 줄 */
  backorder?: boolean;
}

/** 줄마다 입고 대기 수량. 시리얼을 고른 줄 · 재고 미사용 제품 · 동의 안 한 줄은 0 */
export function computeBackorder(lines: BackorderLine[], stockByProduct: Record<string, number | null | undefined>): number[] {
  const out = lines.map(() => 0);
  const byProduct: Record<string, number[]> = {};
  lines.forEach((l, i) => { if (l.product_id) (byProduct[l.product_id] ||= []).push(i); });
  for (const [pid, idxs] of Object.entries(byProduct)) {
    const stock = stockByProduct[pid];
    if (stock == null || isStockUntracked({ stock_quantity: stock })) continue;
    // 이 제품을 이번 판매에서 빼려는 총수량(시리얼 줄은 시리얼 수)
    const total = idxs.reduce((s, i) => s + (lines[i].serial_ids?.length || lines[i].quantity || 0), 0);
    let shortage = Math.max(0, total - Math.max(0, stock));
    for (const i of idxs) {
      const l = lines[i];
      if (shortage <= 0) break;
      if (!l.backorder || (l.serial_ids?.length || 0) > 0 || (l.manual_serials?.length || 0) > 0) continue;
      const take = Math.min(l.quantity, shortage);
      out[i] = take;
      shortage -= take;
    }
  }
  return out;
}

type Db = any; // eslint-disable-line @typescript-eslint/no-explicit-any
type ImwebStock = (prodNo: number, delta: number) => Promise<unknown>;

/**
 * 발주 입고 때 — 받은 batch 중 입고 대기 판매 몫을 먼저 채운다(오래된 판매부터).
 * 반환 allocated 만큼은 재고 · 아임웹에 더하지 않는다(받자마자 손님 몫으로 빠짐).
 * 176 칸이 없거나 조회가 실패하면 0 (예전처럼 전량 재고로).
 */
export async function allocateAwaitingOnReceive(db: Db, productId: string, batch: number): Promise<{ allocated: number; allocations: Array<{ sale_id: string; item_id: string; qty: number }> }> {
  const none = { allocated: 0, allocations: [] as Array<{ sale_id: string; item_id: string; qty: number }> };
  if (!productId || batch <= 0) return none;
  // ⚠️ offline_sale_items 에는 created_at 칸이 없다(2026-12-01 운영 실측에서 발견) → 순서는 판매(offline_sales)의 created_at 으로
  const { data: items, error } = await db
    .from('offline_sale_items')
    .select('id, sale_id, awaiting_qty')
    .eq('product_id', productId)
    .gt('awaiting_qty', 0);
  if (error) console.error('[awaiting] 입고 대기 조회 실패 — 이번 입고는 전량 재고로:', productId, error.message);
  if (error || !items || items.length === 0) return none;
  // 취소 · 반품된 판매의 입고 대기는 건너뛴다(취소 때 0으로 지우지만 혹시 남은 것 방어) + 오래된 판매부터
  const saleIds = [...new Set((items as Array<{ sale_id: string }>).map((i) => i.sale_id))];
  const { data: sales } = await db.from('offline_sales').select('id, created_at, cancelled_at, returned_at').in('id', saleIds);
  const saleRows = (sales || []) as Array<{ id: string; created_at: string | null; cancelled_at: string | null; returned_at: string | null }>;
  const live = new Set(saleRows.filter((s) => !s.cancelled_at && !s.returned_at).map((s) => s.id));
  const madeAt: Record<string, string> = {};
  for (const s of saleRows) madeAt[s.id] = s.created_at || '';
  const ordered = [...(items as Array<{ id: string; sale_id: string; awaiting_qty: number }>)]
    .sort((a, b) => (madeAt[a.sale_id] || '').localeCompare(madeAt[b.sale_id] || ''));
  let left = batch;
  const allocations: Array<{ sale_id: string; item_id: string; qty: number }> = [];
  for (const it of ordered) {
    if (left <= 0) break;
    if (!live.has(it.sale_id)) continue;
    const take = Math.min(left, it.awaiting_qty);
    const { error: upErr } = await db.from('offline_sale_items')
      .update({ awaiting_qty: it.awaiting_qty - take })
      .eq('id', it.id).eq('awaiting_qty', it.awaiting_qty); // 동시에 다른 곳이 채웠으면 건너뜀
    if (upErr) continue;
    allocations.push({ sale_id: it.sale_id, item_id: it.id, qty: take });
    left -= take;
  }
  return { allocated: batch - left, allocations };
}

/**
 * 판매의 남은 입고 대기분을 지금 재고에서 뺀다 — [재고에서 빼기] · 출고 · 고객 수령 완료.
 * 반환: 뺀 총수량. 176 칸이 없으면 0.
 */
export async function fulfillSaleAwaiting(db: Db, saleId: string, updateImwebStock?: ImwebStock): Promise<number> {
  const { data: items, error } = await db.from('offline_sale_items').select('*').eq('sale_id', saleId);
  if (error || !items) return 0;
  const waiting = (items as Array<{ id: string; product_id: string | null; awaiting_qty?: number | null }>).filter((i) => (i.awaiting_qty || 0) > 0);
  let total = 0;
  for (const it of waiting) {
    const qty = it.awaiting_qty || 0;
    const { error: upErr } = await db.from('offline_sale_items').update({ awaiting_qty: 0 }).eq('id', it.id).eq('awaiting_qty', qty);
    if (upErr) continue;
    total += qty;
    if (!it.product_id) continue;
    const { data: prod } = await db.from('products').select('stock_quantity, raw_stock, imweb_product_no').eq('id', it.product_id).single();
    if (!prod || isStockUntracked(prod)) continue;
    await db.from('products').update({
      stock_quantity: Math.max(0, (prod.stock_quantity || 0) - qty),
      raw_stock: Math.max(0, (prod.raw_stock || 0) - qty), // 입고 대기 줄은 시리얼 없는 판매 → 보관에서 뺀다
    }).eq('id', it.product_id);
    if (prod.imweb_product_no && updateImwebStock) {
      try { await updateImwebStock(Number(prod.imweb_product_no), -qty); }
      catch (e) { console.error('[awaiting] 아임웹 재고 동기화 실패:', prod.imweb_product_no, e); }
    }
  }
  return total;
}

/** 취소 · 반품 때 — 남은 입고 대기를 지운다(재고에서 뺀 적 없으니 되돌릴 것도 없음) */
export async function clearSaleAwaiting(db: Db, saleId: string): Promise<void> {
  const { error } = await db.from('offline_sale_items').update({ awaiting_qty: 0 }).eq('sale_id', saleId).gt('awaiting_qty', 0);
  if (error && !/awaiting_qty/.test(String(error.message || ''))) console.error('[awaiting] 입고 대기 지우기 실패:', saleId, error);
}
