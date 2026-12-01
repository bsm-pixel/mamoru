import { NextRequest, NextResponse } from 'next/server';
import { createServerSupabaseClient } from '@/lib/supabase/server';
import { updateImwebStock } from '@/lib/imweb/client';
import { recalcOutstanding } from '@/lib/outstanding';
import { computeDeliveryTotals } from '@/lib/deliveries/totals';
import { COURIER_LOTTE, isDirectHandover } from '@/lib/shipping/couriers';
import { insertReturn } from '@/lib/returns/insert-return';
import { PICKUP_COURIER, PICKUP_IN_PERSON } from '@/lib/returns/transitions';
import { applyDeliveryReturn, isReturnableDeliveryItem, summarizeReturnItems, type DeliveryReturnItem } from '@/lib/deliveries/apply-return';
import { toLocalDateString } from '@/lib/utils/format';
import { bookReturnPickupFor } from '@/lib/returns/book-pickup';
import { errMsg } from '@/lib/utils/err';
import { todayKST } from '@/lib/utils/kst';
import { isStockUntracked } from '@/lib/inventory/untracked';

/** GET /api/deliveries/[id] — 납품 상세 */
export async function GET(
  _req: NextRequest,
  { params }: { params: Promise<{ id: string }> },
) {
  try {
    const { id } = await params;
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    const [dlRes, itemsRes] = await Promise.all([
      db.from('deliveries').select('*').eq('id', id).single(),
      db.from('delivery_items').select('*').eq('delivery_id', id),
    ]);

    if (dlRes.error) throw dlRes.error;
    const dl = dlRes.data;

    // ── 합포장 정보 (158, 2026-10-07) ── 마이그 158 전이면 컬럼이 없어 쿼리가 에러 → 빈 값으로 둔다(기존 화면 무영향)
    //   mergedInto      : 이 건이 얹혀 가는 원 송장 납품
    //   mergedChildren  : 이 건의 송장에 얹힌 납품들
    //   mergeCandidates : 지금 묶을 수 있는 같은 거래처의 송장 있는 납품 (납품확정·송장 없음일 때만)
    let mergedInto: Record<string, unknown> | null = null;
    let mergedChildren: Array<Record<string, unknown>> = [];
    let mergeCandidates: Array<Record<string, unknown>> = [];
    const COLS = 'id, dl_number, tracking_number, courier_name, status, total_amount, delivery_date';
    if (dl.merged_into_delivery_id) {
      const { data } = await db.from('deliveries').select(COLS).eq('id', dl.merged_into_delivery_id).maybeSingle();
      mergedInto = data || null;
    }
    {
      const { data } = await db.from('deliveries').select(COLS)
        .eq('merged_into_delivery_id', id).is('cancelled_at', null);
      mergedChildren = data || [];
    }
    if (dl.status === 'confirmed' && !dl.tracking_number && !dl.cancelled_at && dl.customer_id) {
      const { data } = await db.from('deliveries').select(COLS)
        .eq('customer_id', dl.customer_id).neq('id', id)
        .not('tracking_number', 'is', null)
        .is('merged_into_delivery_id', null)   // 이미 얹혀 가는 건은 원본이 아니다
        .is('cancelled_at', null).is('delivered_at', null)
        .in('status', ['confirmed', 'shipped'])
        .order('delivery_date', { ascending: false })
        .limit(10);
      mergeCandidates = data || [];
    }

    // 164: 이 납품에서 생긴 반품 건 (마이그 164 전이면 컬럼이 없어 에러 → 빈 배열, 기존 화면 무영향)
    let returns: Array<Record<string, unknown>> = [];
    {
      const { data, error } = await db.from('returns')
        .select('id, return_number, status, pickup_method, items, qty, product_name, refund_amount, applied_at, pickup_invoice_number, created_at')
        .eq('delivery_id', id).order('created_at', { ascending: false });
      if (!error) returns = data || [];
    }

    return NextResponse.json({
      delivery: dl,
      items: itemsRes.data || [],
      returns,
      mergedInto,
      mergedChildren,
      mergeCandidates,
    });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}

/** PATCH /api/deliveries/[id] — 상태 전환 + 편집 */
export async function PATCH(
  req: NextRequest,
  { params }: { params: Promise<{ id: string }> },
) {
  try {
    const { id } = await params;
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;
    const body = await req.json();
    const { action } = body as { action: string };

    // 납품 건 조회
    const { data: dl, error: dlErr } = await db.from('deliveries').select('*').eq('id', id).single();
    if (dlErr || !dl) return NextResponse.json({ error: '납품 건을 찾을 수 없습니다' }, { status: 404 });

    // ── 납품 확정 (draft → confirmed): 재고 차감 ──
    if (action === 'confirm') {
      if (dl.status !== 'draft') return NextResponse.json({ error: '작성중 상태에서만 확정 가능합니다' }, { status: 400 });

      // 재고 차감
      const { data: items } = await db.from('delivery_items').select('product_id, quantity').eq('delivery_id', id);
      if (items) {
        const qtyMap: Record<string, number> = {};
        for (const item of items) {
          if (item.product_id) qtyMap[item.product_id] = (qtyMap[item.product_id] || 0) + item.quantity;
        }
        for (const [productId, qty] of Object.entries(qtyMap)) {
          const { data: prod } = await db.from('products').select('stock_quantity, raw_stock, imweb_product_no').eq('id', productId).single();
          if (!prod || isStockUntracked(prod)) continue; // 58번: 재고 미사용(-1)은 재고를 건드리지 않는다
          const newStock = Math.max(0, (prod.stock_quantity || 0) - qty);
          const newRaw = Math.max(0, (prod.raw_stock || 0) - qty);
          await db.from('products').update({ stock_quantity: newStock, raw_stock: newRaw }).eq('id', productId);

          // 아임웹 동기화 — 납품 확정 시 차감(-)
          if (prod.imweb_product_no) {
            try {
              await updateImwebStock(Number(prod.imweb_product_no), -qty);
            } catch (e) { console.error('[imweb] 납품 재고 동기화 실패:', e); }
          }
        }
      }

      await db.from('deliveries').update({ status: 'confirmed', updated_at: new Date().toISOString() }).eq('id', id);
      return NextResponse.json({ success: true, status: 'confirmed' });
    }

    // ── 출고 완료 (confirmed → shipped) ── 수동 처리 (집하 자동감지 실패 시 백업)
    if (action === 'ship') {
      if (dl.status !== 'confirmed') return NextResponse.json({ error: '납품확정 상태에서만 출고 가능합니다' }, { status: 400 });
      // 🐛 110 버그 수정: 기존엔 `body.tracking_number || null` 이라, 송장이 이미 발급된 건에
      //    수동 [출고 완료] 를 누르면 **송장번호가 null 로 지워졌다.**
      //    (전엔 송장 생성 즉시 shipped 라 이 버튼을 누를 일이 없어 안 드러났던 버그)
      // 150: 직접전달(거래처 방문 수령·직접 배달)은 송장이 없다 → 남아있던 송장번호를 지운다.
      //      그 외엔 기존 규칙 유지(입력 없으면 기존 송장 보존).
      const direct = isDirectHandover(body.courier_name);
      const trackingNumber = direct ? null : (body.tracking_number || dl.tracking_number || null);
      // 택배사: 명시값 → 기존값 → (송장이 있으면) 롯데. 송장도 택배사도 없으면 null
      const courierName = direct
        ? String(body.courier_name)
        : (body.courier_name || dl.courier_name || (trackingNumber ? COURIER_LOTTE : null));
      const shipFields = {
        status: 'shipped',
        shipped_date: todayKST(),
        tracking_number: trackingNumber,
        courier_name: courierName,
        shipped_source: 'manual',   // 110: 집하 자동감지와 구분
        updated_at: new Date().toISOString(),
      };
      await db.from('deliveries').update(shipFields).eq('id', id);
      // 158: 이 송장에 합포장한 건들도 같은 박스다 → 같은 방법·같은 번호로 함께 출고 처리
      //      (다른 택배사로 바꿔 보냈거나 직접 전달한 경우도 그대로 따라간다). 마이그 158 전이면 조용히 무시.
      const { data: shippedChildren } = await db.from('deliveries').update(shipFields)
        .eq('merged_into_delivery_id', id).eq('status', 'confirmed').is('cancelled_at', null).select('id');
      // 얹혀 가던 건을 따로 출고 처리했다면(다른 번호·직접전달) 더는 합포장이 아니다
      if (dl.merged_into_delivery_id && (direct || (body.tracking_number && body.tracking_number !== dl.tracking_number))) {
        await db.from('deliveries').update({ merged_into_delivery_id: null }).eq('id', id);
      }
      return NextResponse.json({ success: true, status: 'shipped', mergedShipped: shippedChildren?.length || 0 });
    }

    // ── 합포장 (158, 2026-10-07) ── 새 송장을 만들지 않고, 같은 거래처의 기존 송장에 얹는다.
    //   상태는 그대로 confirmed(=출고대기). 출고완료·배송완료는 원 송장과 **같은 시점에** 바뀐다:
    //   크론 [4-A](집하)·[4](배송완료)가 건마다 송장번호로 조회하므로 같은 번호면 같은 회차에 함께 처리되고,
    //   원 건을 수동 [출고 완료] 하면 위 ship 이 함께 올린다.
    if (action === 'merge_shipment') {
      if (dl.status !== 'confirmed') return NextResponse.json({ error: '납품확정 상태에서만 합포장할 수 있습니다' }, { status: 400 });
      if (dl.cancelled_at) return NextResponse.json({ error: '취소된 납품입니다' }, { status: 400 });
      if (dl.tracking_number) return NextResponse.json({ error: '이미 송장이 있습니다. 먼저 송장을 취소해 주세요' }, { status: 400 });
      const targetId = String(body.target_id || '');
      if (!targetId || targetId === id) return NextResponse.json({ error: '합포장할 납품을 골라 주세요' }, { status: 400 });

      const { data: target, error: tErr } = await db.from('deliveries').select('*').eq('id', targetId).single();
      if (tErr || !target) return NextResponse.json({ error: '합포장할 납품을 찾을 수 없습니다' }, { status: 404 });
      if (target.customer_id !== dl.customer_id) return NextResponse.json({ error: '같은 거래처의 납품만 합포장할 수 있습니다' }, { status: 400 });
      if (!target.tracking_number || target.cancelled_at || target.delivered_at) {
        return NextResponse.json({ error: '그 납품의 송장이 없거나 이미 배송이 끝났습니다' }, { status: 400 });
      }
      if (target.merged_into_delivery_id) {
        return NextResponse.json({ error: '그 납품도 다른 송장에 합포장된 건입니다. 원래 송장 건을 골라 주세요' }, { status: 400 });
      }

      const { error: mErr } = await db.from('deliveries').update({
        tracking_number: target.tracking_number,
        courier_name: target.courier_name || COURIER_LOTTE,
        merged_into_delivery_id: target.id,
        updated_at: new Date().toISOString(),
      }).eq('id', id);
      if (mErr) {
        // 마이그 158(merged_into_delivery_id 컬럼) 미실행이 가장 흔한 원인
        return NextResponse.json({ error: `합포장 저장 실패 — 마이그레이션 158을 실행했는지 확인해 주세요 (${mErr.message})` }, { status: 500 });
      }
      // 원 건이 이미 기사님께 넘어간 뒤(출고완료)에 묶었다면 이 건도 바로 출고완료 — 다음 크론을 기다릴 이유가 없다
      if (target.status === 'shipped') {
        await db.from('deliveries').update({
          status: 'shipped',
          shipped_date: target.shipped_date || todayKST(),
          shipped_source: target.shipped_source || 'manual',
        }).eq('id', id);
      }
      return NextResponse.json({ success: true, status: target.status === 'shipped' ? 'shipped' : 'confirmed', mergedInto: target.dl_number });
    }

    // ── 송장 취소 (150, 2026-09-15) ──
    //   🔴 ALPS 취소 API 는 호출하지 않는다. 실제로 성공한 적이 없어(사장님 실측) 매번 실패 경고만 띄웠다.
    //      올바른 순서는 **ALPS 에서 직접 집하취소 → 이 버튼으로 TMS 정리** 다. 화면 문구도 그렇게 안내한다.
    //      (잘 되는 반품 수거접수 bookReturnPickup(02) 와는 완전히 다른 API 라 서로 영향 없음)
    //   납품 자체는 살린다 — 재고·매출·미수금 불변. 상태만 출고대기 이전(confirmed)으로 되돌린다.
    if (action === 'cancel_shipment') {
      if (!dl.tracking_number) return NextResponse.json({ error: '송장이 없습니다' }, { status: 400 });
      if (dl.status === 'settled') return NextResponse.json({ error: '정산 완료 건은 송장을 취소할 수 없습니다' }, { status: 400 });
      if (dl.cancelled_at) return NextResponse.json({ error: '취소된 납품입니다' }, { status: 400 });

      const clearFields = {
        tracking_number: null,
        courier_name: null,
        // 출고완료까지 갔던 건이면 출고 흔적도 함께 지운다(재출고 시 상태 오염 방지 — 판매 DELETE /ship 과 같은 규칙)
        status: 'confirmed',
        shipped_date: null,
        shipped_source: null,
        delivered_at: null,
        updated_at: new Date().toISOString(),
      };
      await db.from('deliveries').update(clearFields).eq('id', id);
      // 158: 합포장 정리 — 아래 두 줄은 마이그 158 전이면 조용히 실패한다(위 본 처리는 이미 끝남)
      //   · 얹혀 가던 건이면 → 합포장만 푼다(원 송장 건은 그대로)
      //   · 원 송장 건이면   → 그 송장이 사라진 것이므로 얹힌 건들도 함께 송장을 지운다(죽은 번호가 남으면 영영 출고대기)
      await db.from('deliveries').update({ merged_into_delivery_id: null }).eq('id', id);
      const { data: freed } = await db.from('deliveries')
        .update({ ...clearFields, merged_into_delivery_id: null })
        .eq('merged_into_delivery_id', id).neq('status', 'settled').is('cancelled_at', null).select('id');
      return NextResponse.json({ success: true, status: 'confirmed', mergedCleared: freed?.length || 0 });
    }

    // ── 정산 완료 (shipped → settled) ──
    if (action === 'settle') {
      if (dl.status !== 'shipped') return NextResponse.json({ error: '출고완료 상태에서만 정산 가능합니다' }, { status: 400 });

      // 미수금: 아래 정산 반영 후 recalcOutstanding 로 재계산
      await db.from('deliveries').update({
        status: 'settled',
        payment_status: 'paid',
        // 납품 total_amount는 이미 net(할인 반영) → 완납액 = total (할인 재차감 시 과소수납)
        paid_amount: (dl.total_amount || 0),
        updated_at: new Date().toISOString(),
      }).eq('id', id);
      await recalcOutstanding(db, dl.customer_id);
      return NextResponse.json({ success: true, status: 'settled' });
    }

    // ── 취소 (draft/confirmed → cancelled) ──
    if (action === 'cancel') {
      if (dl.status === 'shipped' || dl.status === 'settled') {
        return NextResponse.json({ error: '출고/정산 완료 건은 취소할 수 없습니다' }, { status: 400 });
      }
      if (dl.cancelled_at) return NextResponse.json({ error: '이미 취소된 납품입니다' }, { status: 400 });

      const reason = body.reason || '';

      // confirmed였다면 재고 복원
      if (dl.status === 'confirmed') {
        const { data: items } = await db.from('delivery_items').select('product_id, quantity').eq('delivery_id', id);
        if (items) {
          for (const item of items) {
            if (!item.product_id) continue;
            const { data: prod } = await db.from('products').select('stock_quantity, raw_stock, imweb_product_no').eq('id', item.product_id).single();
            if (!prod || isStockUntracked(prod)) continue; // 58번: 재고 미사용(-1)은 재고를 건드리지 않는다
            const newStock = (prod.stock_quantity || 0) + item.quantity;
            const newRaw = (prod.raw_stock || 0) + item.quantity;
            await db.from('products').update({ stock_quantity: newStock, raw_stock: newRaw }).eq('id', item.product_id);

            if (prod.imweb_product_no) {
              try {
                await updateImwebStock(Number(prod.imweb_product_no), +item.quantity); // 취소 → 재고 복구(+)
              } catch (e) { console.error('[imweb] 납품취소 재고 동기화 실패:', e); }
            }
          }
        }
      }

      // 미수금: 아래 취소 반영 후 recalcOutstanding 로 재계산
      await db.from('deliveries').update({
        cancelled_at: new Date().toISOString(),
        cancelled_reason: reason,
        updated_at: new Date().toISOString(),
      }).eq('id', id);
      // 158: 납품이 취소되면 이 송장에 합포장한 건들은 자기 송장을 다시 만들어야 한다 → 송장·합포장 표시를 함께 푼다
      //      (마이그 158 전이면 조용히 무시)
      await db.from('deliveries')
        .update({ tracking_number: null, courier_name: null, merged_into_delivery_id: null, updated_at: new Date().toISOString() })
        .eq('merged_into_delivery_id', id).eq('status', 'confirmed').is('cancelled_at', null);
      await recalcOutstanding(db, dl.customer_id);
      return NextResponse.json({ success: true, action: 'cancelled' });
    }

    // ── 반품 처리 (164, 2026-10-21) ── 출고된 납품의 전체·부분 반품
    //   여기서는 반품 건(returns, source='delivery')만 만든다. 금액·재고는 **입고 시점에** applyDeliveryReturn 이 1회 반영.
    //   · 이미 받음(대면수령) → 바로 입고 + 반영
    //   · 롯데 반품수거 접수  → 접수와 동시에 ALPS 반품수거(02)까지 (2026-10-21 사장님 확정) → [입고완료] 때 반영
    //                          ALPS 실패 시 반품 건은 남기고 pickupError 로 알린다(반품·교환 메뉴에서 재시도)
    //   거래처(B2B) 건이라 반품 알림톡은 보내지 않는다.
    if (action === 'return') {
      if (dl.cancelled_at) return NextResponse.json({ error: '취소된 납품입니다' }, { status: 400 });
      if (!['shipped', 'settled'].includes(dl.status)) {
        return NextResponse.json({ error: '출고된 납품만 반품할 수 있습니다. 출고 전이면 납품 취소를 써 주세요' }, { status: 400 });
      }
      const pickupMethod = body.pickup_method === PICKUP_IN_PERSON ? PICKUP_IN_PERSON : PICKUP_COURIER;
      const reqItems = (Array.isArray(body.items) ? body.items : []) as Array<{ delivery_item_id: string; qty: number }>;

      const { data: dlItems } = await db.from('delivery_items').select('*').eq('delivery_id', id);
      // 아직 입고 안 된(반영 전) 반품이 잡아둔 수량 — 같은 가위를 두 번 반품 접수하지 않게
      const { data: pendingRets } = await db.from('returns').select('items')
        .eq('delivery_id', id).is('applied_at', null).neq('status', 'cancelled');
      const pendingQty: Record<string, number> = {};
      for (const pr of pendingRets || []) {
        for (const it of ((pr.items || []) as DeliveryReturnItem[])) {
          pendingQty[it.delivery_item_id] = (pendingQty[it.delivery_item_id] || 0) + (it.qty || 0);
        }
      }

      const retItems: DeliveryReturnItem[] = [];
      for (const ri of reqItems) {
        const qty = Math.floor(Number(ri.qty) || 0);
        if (qty <= 0) continue;
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const di = (dlItems || []).find((d: any) => d.id === ri.delivery_item_id);
        if (!di || !isReturnableDeliveryItem(di)) {
          return NextResponse.json({ error: '반품할 수 없는 품목이 포함돼 있습니다' }, { status: 400 });
        }
        const left = (di.quantity || 0) - (pendingQty[di.id] || 0);
        if (qty > left) {
          return NextResponse.json({ error: `${di.product_name}: 반품 가능 수량은 ${Math.max(0, left)}개입니다` }, { status: 400 });
        }
        retItems.push({
          delivery_item_id: di.id, product_id: di.product_id || null, product_name: di.product_name,
          category: di.category || null, qty, unit_price: di.unit_price || 0,
        });
      }
      if (retItems.length === 0) return NextResponse.json({ error: '반품할 수량을 골라 주세요' }, { status: 400 });

      // 수거지 = 이번 납품의 별도 배송지(159) → 없으면 거래처 등록 주소
      let cust: Record<string, unknown> | null = null;
      if (dl.customer_id) {
        const { data } = await db.from('customers').select('name, phone, postcode, address_road, address_detail').eq('id', dl.customer_id).single();
        cust = data || null;
      }
      const useShip = !!dl.ship_address_road;
      const nowIso = new Date().toISOString();
      const inHand = pickupMethod === PICKUP_IN_PERSON;
      const totalQty = retItems.reduce((s, i) => s + i.qty, 0);

      const created = await insertReturn(db, toLocalDateString(new Date()), {
        return_type: 'refund',
        source: 'delivery',
        delivery_id: id,
        items: retItems,
        product_id: retItems.length === 1 ? retItems[0].product_id : null,
        product_name: summarizeReturnItems(retItems),
        qty: totalQty,
        customer_id: dl.customer_id || null,
        name: dl.customer_name || (cust?.name as string) || null,
        phone: (cust?.phone as string) || dl.customer_phone || null,
        postcode: useShip ? dl.ship_postcode : ((cust?.postcode as string) || null),
        address: useShip ? dl.ship_address_road : ((cust?.address_road as string) || null),
        address_detail: useShip ? (dl.ship_address_detail || null) : ((cust?.address_detail as string) || null),
        pickup_method: pickupMethod,
        status: inHand ? 'inbound' : 'requested',
        requested_at: nowIso,
        ...(inHand ? { inbound_at: nowIso } : {}),
        refund_amount: 0,
        reason: body.reason || null,
        created_by: user.id,
      });

      // 이미 받음 → 지금 반영
      let applied = null;
      if (inHand) applied = await applyDeliveryReturn(db, created.id);

      // 롯데 반품수거 → 지금 ALPS 접수 (취소 API 없음 → 화면에서 수거지 확인 후 누름)
      let pickupInvoice: string | null = null;
      let pickupError: string | null = null;
      if (!inHand) {
        try {
          const b = await bookReturnPickupFor(db, created.id);
          if (b.ok) pickupInvoice = b.invoiceNumber;
          else pickupError = b.error;
        } catch (e) {
          pickupError = `롯데 반품 수거접수 오류: ${String(e)}`;
        }
      }

      return NextResponse.json({
        success: true,
        returnId: created.id,
        returnNumber: created.return_number,
        applied: !!applied?.applied,
        refundDue: applied?.refundDue || 0,
        returnStatus: applied?.returnStatus || null,
        pickupInvoice,
        pickupError,
      });
    }

    // ── 결제상태 변경 ──
    if (action === 'update_payment') {
      const { payment_status: newStatus, paid_amount: newPaid } = body as {
        payment_status: string; paid_amount?: number;
      };
      // 납품 total_amount는 이미 net → 완납액 = total
      const newPaidVal = newStatus === 'paid' ? (dl.total_amount || 0) : (newPaid || 0);

      await db.from('deliveries').update({
        payment_status: newStatus,
        paid_amount: newPaidVal,
        updated_at: new Date().toISOString(),
      }).eq('id', id);

      // 미수금: 멱등 재계산 (±diff 누적 X)
      await recalcOutstanding(db, dl.customer_id);

      return NextResponse.json({ success: true });
    }

    // ── 메모/기타 필드 + 품목 편집 ──
    const updates: Record<string, unknown> = {};
    if (body.memo !== undefined) updates.memo = body.memo;
    if (body.expected_date !== undefined) updates.expected_date = body.expected_date;
    if (body.tracking_number !== undefined) updates.tracking_number = body.tracking_number;

    // 품목 편집 — draft 에서만. 재고는 '확정' 시 현재 delivery_items 기준으로 차감하므로
    //   draft 교체는 재고에 영향 없음(안전). 단 미수금(outstanding)은 생성 시 이미 반영됐으므로 총액 변동분 조정.
    if (Array.isArray(body.items)) {
      if (dl.status !== 'draft') {
        return NextResponse.json({ error: '작성중(draft) 상태에서만 품목을 수정할 수 있습니다' }, { status: 400 });
      }
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const editItems = body.items as Array<any>;
      if (editItems.length === 0) {
        return NextResponse.json({ error: '품목이 비어 있습니다' }, { status: 400 });
      }
      // 기존 품목 교체
      await db.from('delivery_items').delete().eq('delivery_id', id);
      await db.from('delivery_items').insert(editItems.map((it) => ({
        delivery_id: id,
        product_id: it.product_id || null,
        product_name: it.product_name,
        sku: it.sku || null,
        category: it.category || null,
        quantity: it.quantity,
        unit_price: it.unit_price,
        total_price: it.quantity * it.unit_price,
      })));

      // 총액 재계산 (생성 POST 와 동일 공식 — 복원수리 RS는 VAT 제외)
      const vatTypeVal = (dl.vat_type || 'included') as 'included' | 'separate' | 'none';
      const discountVal = dl.discount_amount || 0;
      const { supplyAmount, vatAmount, totalAmount } = computeDeliveryTotals(editItems, vatTypeVal, discountVal);
      updates.total_amount = totalAmount;
      updates.supply_amount = supplyAmount;
      updates.vat_amount = vatAmount;

      // 미수금: 아래 deliveries 업데이트(총액 변동) 후 recalcOutstanding 로 재계산
    }

    if (Object.keys(updates).length > 0) {
      updates.updated_at = new Date().toISOString();
      await db.from('deliveries').update(updates).eq('id', id);
    }

    // 품목 편집으로 총액이 바뀌었으면 미수금 멱등 재계산
    if (Array.isArray(body.items) && dl.customer_id) {
      await recalcOutstanding(db, dl.customer_id);
    }

    return NextResponse.json({ success: true });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}
