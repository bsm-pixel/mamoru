import { NextRequest, NextResponse } from 'next/server';
import { createServerSupabaseClient } from '@/lib/supabase/server';
import { errMsg } from '@/lib/utils/err';

/**
 * 제품군(리뷰 그룹) 이름 바꾸기 — 2026-12-01 사장님 승인
 *
 * 후기는 들어올 때 그 시점의 제품군을 후기 자체(reviews.product_group)에 복사해 둔다.
 * 상품 상세 후기는 「지금 제품의 제품군 = 후기의 제품군」으로 찾으므로,
 * 제품군만 A2 → 피오나로 바꾸면 A2로 저장된 예전 후기가 상세에서 조용히 빠졌다.
 *
 * GET  ?group=A2&exclude=<제품id,…>  → 그 제품군을 쓰는 후기 수 · (exclude 빼고) 다른 제품 수
 * POST { from: 'A2', to: '피오나' } → 제품 · 후기의 제품군을 한꺼번에 바꾼다 (지우는 것 없음, 반대로 한 번 더 하면 되돌아감)
 */

const MAX_LEN = 50;

export async function GET(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const group = (req.nextUrl.searchParams.get('group') || '').trim();
    const exclude = new Set((req.nextUrl.searchParams.get('exclude') || '').split(',').map((x) => x.trim()).filter(Boolean)); // 함께 바꾸는 제품들
    if (!group) return NextResponse.json({ reviews: 0, otherProducts: 0 });

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;
    const [rv, pr] = await Promise.all([
      db.from('reviews').select('id').eq('product_group', group),
      db.from('products').select('id').eq('product_group', group),
    ]);
    if (rv.error) throw rv.error;
    if (pr.error) throw pr.error;
    const otherProducts = ((pr.data || []) as Array<{ id: string }>).filter((p) => !exclude.has(p.id)).length;
    return NextResponse.json({ reviews: (rv.data || []).length, otherProducts });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}

export async function POST(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const body = await req.json().catch(() => ({}));
    const from = String(body?.from ?? '').trim();
    const to = String(body?.to ?? '').trim();
    if (!from || !to) return NextResponse.json({ error: '바꿀 제품군과 새 이름을 모두 적어 주세요' }, { status: 400 });
    if (from === to) return NextResponse.json({ error: '새 이름이 지금과 같습니다' }, { status: 400 });
    if (to.length > MAX_LEN) return NextResponse.json({ error: `제품군 이름은 ${MAX_LEN}자까지입니다` }, { status: 400 });

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;
    const prodRes = await db.from('products').update({ product_group: to }).eq('product_group', from).select('id');
    if (prodRes.error) throw prodRes.error;
    const revRes = await db.from('reviews').update({ product_group: to }).eq('product_group', from).select('id');
    if (revRes.error) {
      // 후기 쪽이 실패하면 제품 쪽을 원래대로 — 제품만 바뀌어 후기가 끊기는 상태로 두지 않는다
      const ids = ((prodRes.data || []) as Array<{ id: string }>).map((p) => p.id);
      if (ids.length) await db.from('products').update({ product_group: from }).in('id', ids);
      throw revRes.error;
    }
    const products = (prodRes.data || []).length;
    const reviews = (revRes.data || []).length;
    console.log('[products/group] 제품군 이름 바꿈', { from, to, products, reviews, by: user.id });
    return NextResponse.json({ ok: true, products, reviews });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}
