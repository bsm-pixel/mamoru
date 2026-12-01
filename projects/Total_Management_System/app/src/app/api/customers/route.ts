import { NextRequest, NextResponse } from 'next/server';
import { createServerSupabaseClient } from '@/lib/supabase/server';
import { errMsg } from '@/lib/utils/err';
import { phoneError, emailError } from '@/lib/utils/validate';
import { HIDDEN_TAG, NOT_HIDDEN_FILTER } from '@/lib/customer/hidden';
import { customerSearchOr } from '@/lib/customer/search-filter';
import { tradeTotalsByCustomer, type TradeTotals } from '@/lib/customer/trade-totals';

/** GET /api/customers — 고객 목록 (검색/필터/페이징) */
export async function GET(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const url = req.nextUrl;
    const search = url.searchParams.get('search');
    const customerType = url.searchParams.get('type');
    const page = parseInt(url.searchParams.get('page') || '1');
    const limit = parseInt(url.searchParams.get('limit') || '20');
    const from = (page - 1) * limit;
    const to = from + limit - 1;

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    // withFlag: 매입처 목록에 「매입처로도 씀」(is_supplier) 거래처를 함께 넣을지 (2026-12-01, 마이그 174)
    const buildQuery = (withFlag: boolean) => {
      let query = db
        .from('customers')
        .select('*', { count: 'exact' })
        .is('merged_into_id', null) // 병합으로 흡수된 고객 숨김
        .order('created_at', { ascending: false })
        .range(from, to);

      // 2026-11-20 검색 조건은 한 곳(search-filter)에서 — 활동명 · 상세 주소도 찾고, 두 글자부터 찾는다
      const orFilter = customerSearchOr(search);
      if (orFilter) query = query.or(orFilter);

      // 2026-11-15 숨긴 고객(꼬리표 「숨김」)은 목록에서 뺀다. ?hidden=1 이면 숨긴 고객만
      if (url.searchParams.get('hidden') === '1') query = query.contains('tags', [HIDDEN_TAG]);
      else query = query.or(NOT_HIDDEN_FILTER);

      if (customerType === 'supplier' && withFlag) {
        // 납품처(딜러 등)이면서 매입도 하는 거래처 — 유형은 그대로, 매입처 선택 칸에 함께 나온다
        query = query.or('customer_type.eq.supplier,is_supplier.eq.true');
      } else if (customerType) {
        query = query.eq('customer_type', customerType);
      } else {
        query = query.neq('customer_type', 'supplier'); // 고객 목록에서 매입처 제외 (매입처로도 쓰는 딜러는 그대로 나옴)
      }
      return query;
    };

    let { data, count, error } = await buildQuery(true);
    // 마이그 174 를 아직 실행하기 전(칸 없음)이면 예전처럼 유형만으로 — 매입처 선택 칸이 비지 않게
    if (error && customerType === 'supplier' && /is_supplier/.test(String(error.message || ''))) {
      ({ data, count, error } = await buildQuery(false));
    }
    if (error) throw error;

    // 2026-11-30 「총구매」 — customers.total_spent 는 아무도 채우지 않는 칸이라 모두 「—」였다.
    //   이 쪽(최대 limit 명)의 판매·복원수리·아임웹 주문·납품을 모아 고객 상세와 같은 기준으로 계산해 trade_total 로 붙인다
    const rows = (data || []) as Array<{ id: string }>;
    const ids = rows.map((c) => c.id);
    let byId: Record<string, TradeTotals> = {};
    if (ids.length > 0 && customerType !== 'supplier') { // 매입처 목록은 매입 화면이 따로 셈
      const [s, r, o, d] = await Promise.all([
        db.from('offline_sales').select('customer_id, paid_amount, cancelled_at, returned_at').in('customer_id', ids),
        db.from('repairs').select('customer_id, status, total_amount, paid_at').in('customer_id', ids),
        db.from('orders').select('customer_id, status, paid_amount').in('customer_id', ids),
        db.from('deliveries').select('customer_id, status, paid_amount, cancelled_at').in('customer_id', ids),
      ]);
      const firstErr = s.error || r.error || o.error || d.error;
      if (firstErr) console.error('[customers] 거래 합계 조회 실패 — 총구매 칸은 비워 보냄', firstErr);
      else byId = tradeTotalsByCustomer(ids, { sales: s.data || [], repairs: r.data || [], orders: o.data || [], deliveries: d.data || [] });
    }
    const customers = rows.map((c) => (byId[c.id] ? { ...c, trade_total: byId[c.id].totalAmount, trade_count: byId[c.id].totalCount } : c));

    return NextResponse.json({ customers, total: count || 0 });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}

/** POST /api/customers — 고객 신규 등록 */
export async function POST(req: NextRequest) {
  try {
    const supabase = await createServerSupabaseClient();
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });

    const body = await req.json();
    const { name, phone, email, postcode, address_road, address_detail, customer_type, company_name, activity_name, position, memo, tags, force } = body as {
      name: string;
      phone?: string;
      email?: string;
      postcode?: string;
      address_road?: string;
      address_detail?: string;
      customer_type?: string;
      company_name?: string;
      activity_name?: string;
      position?: string;
      memo?: string;
      tags?: string[];
      force?: boolean; // 같은 전화 중복 경고 무시하고 강제 등록
    };

    if (!name?.trim()) {
      return NextResponse.json({ error: '고객명은 필수입니다' }, { status: 400 });
    }
    // 2026-11-15 서버에서도 검사 — 전엔 연락처 abc123 · 이메일 notanemail 이 그대로 저장됐다
    const inputErr = phoneError(phone) || emailError(email);
    if (inputErr) return NextResponse.json({ error: inputErr }, { status: 400 });

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const db = supabase as any;

    // 같은 전화번호 중복 방지 — 수기 등록도 phone_normalized 기준으로 기존 고객 검사 (접수 자동매칭과 정합)
    const phoneNorm = (phone || '').replace(/\D/g, '');
    if (phoneNorm && !force) {
      const { data: dup } = await db
        .from('customers')
        .select('id, name, phone, customer_type, company_name, source')
        .eq('phone_normalized', phoneNorm)
        .is('merged_into_id', null)
        .limit(1);
      if (dup && dup.length > 0) {
        return NextResponse.json(
          { error: '이미 등록된 전화번호입니다', existing: dup[0] },
          { status: 409 }
        );
      }
    }

    const { data: customer, error } = await db
      .from('customers')
      .insert({
        name: name.trim(),
        phone: phone || null,
        email: email || null,
        postcode: postcode || null,
        address_road: address_road || null,
        address_detail: address_detail || null,
        customer_type: customer_type || 'retail',
        company_name: company_name || null,
        activity_name: activity_name?.trim() || null,
        position: position?.trim() || null,
        memo: memo || null,
        tags: Array.isArray(tags) ? tags : [],
        source: 'manual',
        // 2026-11-15 매입처 등록 창이 받던 사업자 정보 — 전엔 칸만 있고 저장되지 않았다
        ...Object.fromEntries(['business_number', 'representative', 'business_type', 'business_category', 'contact_channel'].filter((k) => typeof body[k] === 'string' && body[k].trim()).map((k) => [k, body[k].trim()])),
      })
      .select()
      .single();

    if (error) throw error;

    return NextResponse.json({ customer });
  } catch (err) {
    return NextResponse.json({ error: errMsg(err) }, { status: 500 });
  }
}
