import { NextRequest, NextResponse } from 'next/server';
import { createServerSupabaseClient } from '@/lib/supabase/server';
import { errMsg } from '@/lib/utils/err';
import { todayKST, addDays, addMonths } from '@/lib/utils/kst';
import { poTotals, type PoVatType } from '@/lib/purchasing/po-totals';

/** GET /api/purchasing — 발주 목록 */
export async function GET(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const url = req.nextUrl;
    const status = url.searchParams.get('status');
    const search = url.searchParams.get('search');
    const page = parseInt(url.searchParams.get('page') || '1');
    const limit = parseInt(url.searchParams.get('limit') || '20');
    const from = (page - 1) * limit;
    const to = from + limit - 1;

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    let query = db
      .from('purchase_orders')
      .select('*', { count: 'exact' })
      .order('created_at', { ascending: false })
      .range(from, to);

    if (status) query = query.eq('status', status);
    if (search) {
      query = query.or(`supplier_name.ilike.%${search}%,po_number.ilike.%${search}%`);
    }
    const dateRange = url.searchParams.get('date_range');
    if (dateRange && dateRange !== 'all') {
      let dateFrom: string;
      if (dateRange === 'today') dateFrom = todayKST();
      else if (dateRange === 'week') dateFrom = addDays(todayKST(), -7);
      else dateFrom = addMonths(todayKST(), -1);
      query = query.gte('order_date', dateFrom);
    }

    const { data, count, error } = await query;
    if (error) throw error;

    return NextResponse.json({ orders: data || [], total: count || 0 });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}

/** POST /api/purchasing — 발주 생성 */
export async function POST(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const body = await req.json();
    const { supplier_id, supplier_name, order_date, expected_date, memo, vat_type, currency, exchange_rate, items, shipping_fee } = body as {
      supplier_id?: string;
      supplier_name: string;
      order_date?: string;
      expected_date?: string;
      memo?: string;
      vat_type?: 'included' | 'separate' | 'none';
      currency?: string;
      exchange_rate?: number;
      /** 175: 배송비(원, 별도) */
      shipping_fee?: number;
      items: Array<{
        product_id?: string;
        product_name: string;
        sku?: string;
        quantity: number;
        unit_price: number;
      }>;
    };

    if (!supplier_name?.trim()) {
      return NextResponse.json({ error: '매입처명은 필수입니다' }, { status: 400 });
    }
    if (!items || items.length === 0) {
      return NextResponse.json({ error: '품목을 추가해주세요' }, { status: 400 });
    }
    if (shipping_fee !== undefined && shipping_fee !== null && (!Number.isFinite(Number(shipping_fee)) || Number(shipping_fee) < 0)) {
      return NextResponse.json({ error: '배송비는 0원 이상 숫자로 적어 주세요' }, { status: 400 });
    }

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    // 발주번호 생성: PO-YYYYMMDD-NNN
    const poDate = order_date || todayKST();
    const dateStr = poDate.replace(/-/g, '');
    const { count } = await db
      .from('purchase_orders')
      .select('*', { count: 'exact', head: true })
      .gte('order_date', poDate);
    const seq = String((count || 0) + 1).padStart(3, '0');
    const poNumber = `PO-${dateStr}-${seq}`;

    // 합계 계산 — 외화 환산 + 부가세
    const vatTypeVal = vat_type || 'included';
    const currencyVal = currency || 'KRW';
    const rateVal = (currencyVal !== 'KRW' && exchange_rate && exchange_rate > 0) ? exchange_rate : 1;

    // 외화 합계 (items의 unit_price는 외화 단가) → 원 환산 · 부가세 · 배송비 — 계산은 lib/purchasing/po-totals 한 곳
    const foreignTotal = items.reduce((s, i) => s + i.quantity * i.unit_price, 0);
    const t = poTotals({ foreignItemsTotal: foreignTotal, rate: rateVal, vatType: vatTypeVal as PoVatType, shippingFee: shipping_fee });
    const supplyAmount = t.supply;
    const vatAmount = t.vat;
    const storedTotal = t.total;

    const { data: order, error: poError } = await db
      .from('purchase_orders')
      .insert({
        po_number: poNumber,
        supplier_id: supplier_id || null,
        supplier_name: supplier_name.trim(),
        order_date: poDate,
        expected_date: expected_date || null,
        total_amount: storedTotal,
        balance_amount: storedTotal,
        is_vat_included: vatTypeVal === 'included',
        vat_type: vatTypeVal,
        supply_amount: supplyAmount,
        vat_amount: vatAmount,
        currency: currencyVal,
        exchange_rate: rateVal,
        memo: memo || null,
        created_by: user.id,
        // 175 배송비 — 0이면 아예 안 보낸다(칸이 아직 없는 DB에서도 발주가 만들어지게)
        ...(t.shippingFee > 0 ? { shipping_fee: t.shippingFee } : {}),
      })
      .select()
      .single();

    if (poError && /shipping_fee/.test(String(poError.message || ''))) {
      return NextResponse.json({ error: '배송비 칸이 아직 없습니다 — Supabase에서 175번 SQL을 먼저 실행해 주세요(배송비 0원이면 그대로 만들어집니다)' }, { status: 400 });
    }
    if (poError) throw poError;

    // 품목 생성
    const poItems = items.map((item) => ({
      po_id: order.id,
      product_id: item.product_id || null,
      product_name: item.product_name,
      sku: item.sku || null,
      quantity: item.quantity,
      unit_price: item.unit_price,
      total_price: item.quantity * item.unit_price,
    }));

    const { error: itemsError } = await db
      .from('purchase_order_items')
      .insert(poItems);

    if (itemsError) throw itemsError;

    return NextResponse.json({ order, poNumber });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}
