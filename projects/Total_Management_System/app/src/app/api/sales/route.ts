import { NextRequest, NextResponse } from 'next/server';
import { createServerSupabaseClient } from '@/lib/supabase/server';
import { updateImwebStock } from '@/lib/imweb/client';
import { recalcOutstanding } from '@/lib/outstanding';
import { insertOfflineSale } from '@/lib/sales/insert-offline-sale';
import { createFieldRepairFromSale } from '@/lib/repair/intake';
import { completeConsultationFromSale } from '@/lib/consultation/complete-from-sale';
import { errMsg } from '@/lib/utils/err';
import { todayKST } from '@/lib/utils/kst';
import { isStockUntracked } from '@/lib/inventory/untracked';
import { computeBackorder } from '@/lib/sales/awaiting';

/** GET /api/sales — 오프라인 판매 목록 */
export async function GET(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const url = req.nextUrl;
    const search = url.searchParams.get('search');
    const page = parseInt(url.searchParams.get('page') || '1');
    const limit = parseInt(url.searchParams.get('limit') || '20');
    const from = (page - 1) * limit;
    const to = from + limit - 1;

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    let query = (supabase as any)
      .from('offline_sales')
      .select('*', { count: 'exact' })
      .order('sale_date', { ascending: false })
      .range(from, to);

    if (search) {
      query = query.or(
        `customer_name.ilike.%${search}%,customer_phone.ilike.%${search}%,sale_number.ilike.%${search}%`
      );
    }

    const { data, count, error } = await query;
    if (error) throw error;

    return NextResponse.json({ sales: data || [], total: count || 0 });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}

/** POST /api/sales — 오프라인 판매 생성 */
export async function POST(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const body = await req.json();
    const { sale, items } = body as {
      sale: {
        customer_id?: string;
        customer_name: string;
        customer_phone?: string;
        sale_date?: string;
        total_amount: number;
        discount_amount?: number;
        paid_amount: number;
        payment_method: string;
        payment_status?: string;
        payment_detail?: Record<string, number>;
        customer_type?: string;
        memo?: string;
        supply_amount?: number;
        vat_amount?: number;
        is_vat_included?: boolean;
        sale_channel?: string;
        source_consultation_id?: string;     // 070: 상담 → 판매 link
      };
      items: Array<{
        product_id?: string;
        product_name: string;
        sku?: string;
        category?: string;
        quantity: number;
        unit_price: number;
        total_price: number;
        supply_amount?: number;
        vat_amount?: number;
        serial_ids?: string[];
        manual_serials?: string[];
        /** 176 판매 입력에서 「입고 대기로 등록」에 동의한 줄 — 재고가 모자란 만큼 입고 대기 */
        backorder?: boolean;
      }>;
    };

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    // 165: 출장 현장 맡김 — 판매 저장 후 연결된 복원수리 건을 만든다. 연락처 없으면 판매 전에 거부(반쪽 저장 방지)
    const fieldRepair = (body as { field_repair?: { qty_mamoru?: number; qty_other?: number } }).field_repair;
    const frQtyM = Math.max(0, Math.floor(Number(fieldRepair?.qty_mamoru) || 0));
    const frQtyO = Math.max(0, Math.floor(Number(fieldRepair?.qty_other) || 0));
    // 2026-11-09 출장 채널만 — 화면이 아닌 경로로 다른 채널에 실려 와도 출장수거 건을 만들지 않는다
    // 2026-12-01 매장(store)도 — 매장에서 맡아 택배로 돌려보내는 건(직접발송 흐름 · 접수 알림톡 없음)
    const wantsFieldRepair = !!fieldRepair && frQtyM + frQtyO > 0 && (sale.sale_channel === 'field' || sale.sale_channel === 'store');
    if (wantsFieldRepair && !sale.customer_phone?.trim()) {
      return NextResponse.json({ error: '가위를 수거하려면 고객 연락처가 필요합니다' }, { status: 400 });
    }

    // 무결성 가드 — 같은 판매 안에서 동일 시리얼이 두 품목에 중복 배정되면 거부
    //   (한 물리 시리얼 = 한 품목. 자동생성/수동입력 중복 시 한쪽이 덮어써지는 손상 방지) 2026-06-11
    {
      const allManual: string[] = [];
      const allSerialIds: string[] = [];
      for (const it of items) {
        for (const s of (it.manual_serials || [])) { const v = String(s).trim(); if (v) allManual.push(v); }
        for (const sid of (it.serial_ids || [])) { if (sid) allSerialIds.push(sid); }
      }
      const dupManual = allManual.find((v, i) => allManual.indexOf(v) !== i);
      const dupId = allSerialIds.find((v, i) => allSerialIds.indexOf(v) !== i);
      if (dupManual || dupId) {
        return NextResponse.json({
          error: `같은 판매에 동일 시리얼이 중복 배정되었습니다${dupManual ? `: "${dupManual}"` : ''}. 품목마다 다른 시리얼을 지정해주세요.`,
          code: 'SERIAL_DUPLICATE_IN_PAYLOAD',
        }, { status: 400 });
      }
    }

    const saleDate = sale.sale_date || todayKST();

    // 복합결제 서버 안전망: payment_detail 합계 = 실제 수납액 → paid_amount/status 강제(클라 값 무시, 회계 정합)
    let effPaidAmount = sale.paid_amount;
    let effPaymentStatus = sale.payment_status || 'paid';
    if (sale.payment_method === 'mixed' && sale.payment_detail) {
      const pd = sale.payment_detail;
      const detailSum = (pd.card || 0) + (pd.cash || 0) + (pd.transfer || 0);
      const net = sale.total_amount - (sale.discount_amount || 0);
      effPaidAmount = Math.min(detailSum, net);
      effPaymentStatus = detailSum >= net ? 'paid' : detailSum <= 0 ? 'unpaid' : 'partial';
    }

    // VAT 자동 계산 — 카드 금액 기준
    let supplyAmount = sale.supply_amount || 0;
    let vatAmount = sale.vat_amount || 0;
    const cardAmount = sale.payment_method === 'mixed'
      ? (sale.payment_detail?.card || 0)
      : sale.payment_method === 'card' ? sale.paid_amount : 0;
    const isVatIncluded = sale.is_vat_included ?? (cardAmount > 0);
    if (isVatIncluded && !supplyAmount && cardAmount > 0) {
      supplyAmount = Math.round(cardAmount / 1.1);
      vatAmount = cardAmount - supplyAmount;
    }

    // 판매 레코드 생성 — 판매번호 채번+중복재시도는 공용 insertOfflineSale (SSOT)
    const salePayload = {
      customer_id: sale.customer_id || null,
      customer_name: sale.customer_name,
      customer_phone: sale.customer_phone || null,
      sale_date: saleDate,
      total_amount: sale.total_amount,
      discount_amount: sale.discount_amount || 0,
      paid_amount: effPaidAmount,
      payment_method: sale.payment_method,
      payment_status: effPaymentStatus,
      payment_detail: sale.payment_detail || null,
      memo: sale.memo || null,
      supply_amount: supplyAmount,
      vat_amount: vatAmount,
      is_vat_included: isVatIncluded,
      sale_channel: sale.sale_channel || 'offline',
      customer_type: sale.customer_type || null,
      contract_id: (sale as Record<string, unknown>).contract_id || null,
      source_consultation_id: sale.source_consultation_id || null,
      created_by: user.id,
    };
    // 176 입고 대기 — 재고가 모자란 만큼(동의한 줄만) 재고를 빼지 않고 품목에 적어 둔다. 판매 행을 만들기 전에 계산 · 칸 확인
    const backorderPids = [...new Set(items.filter((i) => i.backorder && i.product_id).map((i) => i.product_id as string))];
    let awaitingByLine: number[] = items.map(() => 0);
    if (backorderPids.length > 0) {
      const { data: stockRows } = await db.from('products').select('id, stock_quantity').in('id', backorderPids);
      const stockBy: Record<string, number> = {};
      for (const r of (stockRows || []) as Array<{ id: string; stock_quantity: number }>) stockBy[r.id] = r.stock_quantity;
      awaitingByLine = computeBackorder(items, stockBy);
      if (awaitingByLine.some((n) => n > 0)) {
        const probe = await db.from('offline_sale_items').select('awaiting_qty').limit(1);
        if (probe.error) {
          return NextResponse.json({ error: '입고 대기 칸이 아직 없습니다 — Supabase에서 176번 SQL을 먼저 실행해 주세요' }, { status: 400 });
        }
      }
    }

    const created = await insertOfflineSale(db, saleDate, salePayload);

    // 2026-11-22 계약서 → 판매: 계약서 쪽에도 판매를 이어 둔다(전엔 판매→계약 한쪽만 남아 「전환된 판매 보기」·삭제 막기가 안 됐다)
    if (salePayload.contract_id) {
      const { error: linkErr } = await db.from('contracts').update({ offline_sale_id: created.id }).eq('id', salePayload.contract_id).is('offline_sale_id', null);
      if (linkErr) console.error('[sales] 계약서 연결 실패:', linkErr.message);
    }

    // 항목별 id 매핑 (시리얼 → sale_item 연결용)
    const itemIdMap: Record<number, string> = {};

    // 시리얼 수량 서버 검증: 시리얼 지정 시 수량과 일치해야 함
    for (const item of items) {
      if (item.serial_ids && item.serial_ids.length > 0 && item.serial_ids.length !== item.quantity) {
        return NextResponse.json(
          { error: `${item.product_name}: 시리얼 ${item.serial_ids.length}개 ≠ 수량 ${item.quantity}` },
          { status: 400 }
        );
      }
    }

    // 판매 항목 생성
    if (items.length > 0) {
      const saleItems = items.map((item, lineIdx) => {
        let itemSupply = item.supply_amount || 0;
        let itemVat = item.vat_amount || 0;
        if (isVatIncluded && !itemSupply) {
          itemSupply = Math.round(item.total_price / 1.1);
          itemVat = item.total_price - itemSupply;
        }
        return {
          sale_id: created.id,
          product_id: item.product_id || null,
          product_name: item.product_name,
          sku: item.sku || null,
          category: item.category || null,
          quantity: item.quantity,
          unit_price: item.unit_price,
          total_price: item.total_price,
          supply_amount: itemSupply,
          vat_amount: itemVat,
          // 176 입고 대기 수량 — 0이면 아예 안 보낸다(칸 없는 DB에서도 판매가 저장되게)
          ...(awaitingByLine[lineIdx] > 0 ? { awaiting_qty: awaitingByLine[lineIdx] } : {}),
        };
      });

      const { data: insertedItems, error: itemsError } = await db
        .from('offline_sale_items')
        .insert(saleItems)
        .select('id, product_id, product_name');

      if (itemsError) throw itemsError;

      // 항목별 id 매핑 (시리얼 연결용) — 블록 밖에서도 접근 가능하도록
      for (let i = 0; i < (insertedItems || []).length; i++) {
        itemIdMap[i] = insertedItems[i].id;
      }
    }

    // 시리얼 연결: previous_zone 저장 후 status → sold (낙관적 잠금) + sale_item_id 매핑
    for (let itemIdx = 0; itemIdx < items.length; itemIdx++) {
      const item = items[itemIdx];
      const saleItemId = itemIdMap[itemIdx] || null;
      const serialIds = item.serial_ids || [];
      if (serialIds.length === 0) continue;

      const { data: currentSerials } = await db
        .from('product_serials')
        .select('id, warehouse_zone')
        .in('id', serialIds)
        .eq('status', 'in_stock');

      if (!currentSerials || currentSerials.length !== serialIds.length) {
        return NextResponse.json(
          { error: `시리얼 ${serialIds.length}개 중 ${currentSerials?.length || 0}개만 판매 가능 (이미 판매/반품된 시리얼 확인)` },
          { status: 409 }
        );
      }

      for (const serial of currentSerials) {
        const { count } = await db
          .from('product_serials')
          .update({
            previous_zone: serial.warehouse_zone,
            status: 'sold',
            sold_via: 'offline',
            offline_sale_id: created.id,
            sale_item_id: saleItemId, // 준비표 매칭용
            sold_at: new Date().toISOString(),
            sold_to_name: sale.customer_name,
            sold_to_phone: sale.customer_phone || null,
          })
          .eq('id', serial.id)
          .eq('status', 'in_stock')
          .select('id', { count: 'exact', head: true });

        if (count === 0) {
          return NextResponse.json(
            { error: `시리얼 ${serial.id}이(가) 다른 판매에 이미 할당됨` },
            { status: 409 }
          );
        }
      }
    }

    // 직접 입력 시리얼: product_serials에 자동 등록 + 즉시 sold + sale_item_id 연결
    // Phase A 서버 안전망 — 다른 판매에 sold 시리얼은 명시 동의(allow_serial_transfer) 없이 강탈 금지 (2026-05-18)
    const allowTransfer = (body as Record<string, unknown>).allow_serial_transfer === true;
    for (let itemIdx = 0; itemIdx < items.length; itemIdx++) {
      const item = items[itemIdx];
      const saleItemId = itemIdMap[itemIdx] || null;
      const manualSerials = (item as Record<string, unknown>).manual_serials as string[] | undefined;
      if (manualSerials && manualSerials.length > 0) {
        for (const serialNumber of manualSerials) {
          if (!serialNumber.trim()) continue;
          // 중복 체크
          const { data: existing } = await db
            .from('product_serials')
            .select('id, offline_sale_id, status')
            .eq('serial_number', serialNumber.trim())
            .limit(1);

          if (existing && existing.length > 0) {
            const sr = existing[0] as { id: string; offline_sale_id: string | null; status: string };
            // 다른 판매에 이미 매핑되어 있으면 강탈 금지 (명시 동의 없이)
            if (sr.offline_sale_id && sr.offline_sale_id !== created.id && !allowTransfer) {
              return NextResponse.json({
                error: `시리얼 "${serialNumber.trim()}" 은 이미 다른 판매에 등록되어 있습니다. 명시적 이전 동의가 필요합니다.`,
                code: 'SERIAL_DUPLICATE_TRANSFER_BLOCKED',
                conflicting_serial: serialNumber.trim(),
                conflicting_sale_id: sr.offline_sale_id,
              }, { status: 409 });
            }
            // 이미 있으면 sold로 전환 + product_id + sale_item_id 업데이트
            await db.from('product_serials').update({
              product_id: item.product_id || null,
              sale_item_id: saleItemId,
              status: 'sold',
              sold_via: 'offline',
              offline_sale_id: created.id,
              sold_at: new Date().toISOString(),
              sold_to_name: sale.customer_name,
              sold_to_phone: sale.customer_phone || null,
              previous_zone: 'ready',
            }).eq('id', sr.id);
          } else {
            // 없으면 새로 생성 + 즉시 sold + sale_item_id 연결
            await db.from('product_serials').insert({
              serial_number: serialNumber.trim(),
              product_id: item.product_id || null,
              sale_item_id: saleItemId,
              status: 'sold',
              warehouse_zone: 'ready',
              previous_zone: 'ready',
              sold_via: 'offline',
              offline_sale_id: created.id,
              sold_at: new Date().toISOString(),
              sold_to_name: sale.customer_name,
              sold_to_phone: sale.customer_phone || null,
            });
          }
        }
      }
    }

    // 재고 차감 + 아임웹 동기화 — 상품별 병렬 처리
    const productQtyMap: Record<string, number> = {};
    items.forEach((item, lineIdx) => {
      if (item.product_id && item.quantity > 0) {
        const serialQty = item.serial_ids?.length || 0;
        // 176 입고 대기분은 지금 빼지 않는다(발주 입고 · 출고 · 수령 완료 때 뺀다)
        const qty = (serialQty > 0 ? serialQty : item.quantity) - (awaitingByLine[lineIdx] || 0);
        if (qty > 0) productQtyMap[item.product_id] = (productQtyMap[item.product_id] || 0) + qty;
      }
    });

    await Promise.all(Object.entries(productQtyMap).map(async ([productId, qty]) => {
      const { data: prod } = await db
        .from('products')
        .select('stock_quantity, raw_stock, imweb_product_no')
        .eq('id', productId)
        .single();
      if (!prod || isStockUntracked(prod)) return; // 58번: 재고 미사용(-1)은 재고를 건드리지 않는다

      // 해당 제품의 시리얼 사용 여부 확인
      const itemsForProduct = items.filter((i) => i.product_id === productId);
      const hasSerials = itemsForProduct.some((i) => i.serial_ids && i.serial_ids.length > 0);

      const newStock = Math.max(0, (prod.stock_quantity || 0) - qty);
      const updateData: Record<string, unknown> = { stock_quantity: newStock };

      // 시리얼 없는 판매(B2B) → 보관창고(raw_stock)에서 차감
      if (!hasSerials) {
        updateData.raw_stock = Math.max(0, (prod.raw_stock || 0) - qty);
      }

      await db.from('products').update(updateData).eq('id', productId);

      // 아임웹 재고 동기화 — delta(증감값) 전달
      if (prod.imweb_product_no) {
        try {
          await updateImwebStock(Number(prod.imweb_product_no), -qty);
        } catch (e) {
          console.error('[imweb] 판매 재고 동기화 실패:', prod.imweb_product_no, e);
        }
      }
    }));

    const paymentStatus = effPaymentStatus;

    // 미수금 자동 반영: 멱등 재계산 (±diff 누적 X — drift 방지)
    if (sale.customer_id) {
      await recalcOutstanding(db, sale.customer_id);
    }

    // 077: 회계 자동 연동 — 입금된 금액을 cash_transactions(income)에 자동 기록
    // (paid 또는 partial이고 paid_amount > 0인 경우만 — unpaid는 입금 발생 X)
    if (effPaidAmount > 0 && paymentStatus !== 'unpaid') {
      try {
        await db.from('cash_transactions').insert({
          transaction_date: saleDate,
          type: 'income',
          category: '매출입금',
          amount: effPaidAmount,
          memo: `${created.sale_number} ${sale.customer_name}`,
          source_type: 'offline_sale',
          source_id: created.id,
          created_by: user.id,
        });
      } catch (e) {
        // cashflow INSERT 실패해도 판매는 유지 (회계 페이지에서 수동 보정 가능)
        console.error('[sales POST] cashflow auto-insert 실패:', e);
      }
    }

    // 165: 출장 현장 맡김 → 복원수리 건 생성 (판매는 이미 저장됨 — 실패해도 판매는 유지하고 화면에 알린다)
    let repairAsId: string | undefined;
    let repairError: string | undefined;
    if (wantsFieldRepair) {
      try {
        const rsItems = items.filter((i) => i.category === 'RS');
        const shippingFee = rsItems.filter((i) => i.product_name === '배송비').reduce((s, i) => s + (i.total_price || 0), 0);
        const serviceCost = rsItems.filter((i) => i.product_name !== '배송비').reduce((s, i) => s + (i.total_price || 0), 0);
        const r = await createFieldRepairFromSale(db, {
          saleId: created.id,
          saleNumber: created.sale_number,
          customerId: sale.customer_id || null,
          name: sale.customer_name,
          phone: sale.customer_phone!.trim(),
          qtyMamoru: frQtyM,
          qtyOther: frQtyO,
          serviceCost,
          shippingFee,
          paid: paymentStatus === 'paid',
          paymentMethod: sale.payment_method || null,
          kind: sale.sale_channel === 'store' ? 'store' : 'field',
        });
        repairAsId = r.asId;
      } catch (e) {
        repairError = e instanceof Error ? e.message : JSON.stringify(e);
        console.error('[sales POST] 출장 맡김 복원수리 생성 실패 (판매는 저장됨):', repairError);
      }
    }

    // 2026-11-10 상담에서 넘어온 판매 → 상담 자동 완료 (실패해도 판매는 유지)
    if (sale.source_consultation_id) {
      try {
        await completeConsultationFromSale(db, { consultationId: sale.source_consultation_id, saleNumber: created.sale_number, userId: user.id });
      } catch (e) {
        console.error('[sales POST] 상담 자동 완료 실패 (판매는 저장됨):', e);
      }
    }

    // 176 입고 대기로 등록된 총수량 — 화면 안내용
    return NextResponse.json({ sale: created, saleNumber: created.sale_number, repairAsId, repairError, awaitingQty: awaitingByLine.reduce((a, n) => a + n, 0) });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : JSON.stringify(err);
    console.error('[sales POST] error:', message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
