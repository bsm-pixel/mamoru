import { NextRequest, NextResponse } from 'next/server';
import { createServerSupabaseClient } from '@/lib/supabase/server';
import { updateImwebStock } from '@/lib/imweb/client';
import { errMsg } from '@/lib/utils/err';
import { isStockUntracked } from '@/lib/inventory/untracked';

/**
 * POST /api/inventory/adjust — 재고 수동 조정
 * body: { product_id, adjustment_type, quantity, reason }
 */
export async function POST(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const body = await req.json();
    const { product_id, adjustment_type, quantity, reason } = body;

    if (!product_id || !adjustment_type || quantity === undefined || quantity === 0) {
      return NextResponse.json({ error: '필수 항목을 입력해주세요 (제품, 유형, 수량)' }, { status: 400 });
    }

    const validTypes = ['damage', 'correction', 'return', 'other'];
    if (!validTypes.includes(adjustment_type)) {
      return NextResponse.json({ error: `유효하지 않은 조정 유형: ${adjustment_type}` }, { status: 400 });
    }

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    // 현재 재고 조회
    const { data: product, error: fetchErr } = await db
      .from('products')
      .select('id, name, stock_quantity, raw_stock')
      .eq('id', product_id)
      .single();

    if (fetchErr || !product) {
      return NextResponse.json({ error: '제품을 찾을 수 없습니다' }, { status: 404 });
    }

    if (isStockUntracked(product)) { // 58번: 재고 미사용(-1)은 재고를 건드리지 않는다
      return NextResponse.json({ error: '재고 관리를 꺼 둔 제품입니다 — 제품 상세에서 재고 관리를 켠 뒤 조정해 주세요' }, { status: 400 });
    }
    const newQty = (product.stock_quantity || 0) + quantity;
    const newRaw = (product.raw_stock || 0) + quantity; // 보관창고에도 반영
    if (newQty < 0) {
      return NextResponse.json({
        error: `재고가 부족합니다. 현재 ${product.stock_quantity}개, 조정 ${quantity}개`,
      }, { status: 400 });
    }

    // 재고 업데이트 (stock_quantity + raw_stock 둘 다)
    const { error: updateErr } = await db
      .from('products')
      .update({
        stock_quantity: newQty,
        raw_stock: Math.max(0, newRaw), // 음수 방지
        updated_at: new Date().toISOString(),
      })
      .eq('id', product_id);

    if (updateErr) throw updateErr;

    // 아임웹 재고 동기화 (증감값 전달)
    const { data: prodForImweb } = await db
      .from('products')
      .select('imweb_product_no')
      .eq('id', product_id)
      .single();
    let imwebResult: unknown = null;
    if (prodForImweb?.imweb_product_no) {
      try {
        // quantity가 이미 증감값 (+5 또는 -3 등)이므로 그대로 전달
        imwebResult = await updateImwebStock(Number(prodForImweb.imweb_product_no), quantity);
      } catch (e) {
        imwebResult = { error: String(e) };
        console.error('[imweb] 재고 조정 동기화 실패:', prodForImweb.imweb_product_no, e);
      }
    }

    // 조정 이력 기록
    const { data: adjustment, error: insertErr } = await db
      .from('stock_adjustments')
      .insert({
        product_id,
        adjustment_type,
        quantity,
        reason: reason?.trim() || null,
        adjusted_by: user.id,
      })
      .select()
      .single();

    if (insertErr) throw insertErr;

    return NextResponse.json({
      adjustment,
      product_name: product.name,
      previous_qty: product.stock_quantity,
      new_qty: newQty,
      imweb_sync: imwebResult,
    });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}

/**
 * GET /api/inventory/adjust — 조정 이력 조회
 * ?product_id=xxx&limit=20
 */
export async function GET(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const sp = req.nextUrl.searchParams;
    const productId = sp.get('product_id');
    const limit = parseInt(sp.get('limit') || '20');

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    let query = db
      .from('stock_adjustments')
      .select('*, products(name, sku)')
      .order('created_at', { ascending: false })
      .limit(limit);

    if (productId) {
      query = query.eq('product_id', productId);
    }

    const { data, error } = await query;
    if (error) throw error;

    return NextResponse.json({ adjustments: data || [] });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}
