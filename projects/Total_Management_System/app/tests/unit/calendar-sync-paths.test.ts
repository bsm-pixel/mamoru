import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';

/**
 * 달력(구글 캘린더) 일정이 남거나 옛 시간에 머무는 사고 재발 방지 — 2026-11-30
 * 고객 셀프 취소·일정변경 경로가 상태/방문시간만 바꾸고 달력 동기화를 빼먹어 취소된 예약이 달력에 남았다.
 * 고객이 직접 부르는 공개 경로 중 예약 상태·방문시간을 바꾸는 곳은 반드시 달력 동기화를 부른다.
 */
const API = path.join(__dirname, '../../src/app/api');
const read = (p: string) => fs.readFileSync(path.join(API, p), 'utf8');

describe('고객 셀프 변경 경로는 달력도 함께 고친다', () => {
  const cases: Array<[string, RegExp]> = [
    ['repair/public/cancel/route.ts', /syncRepairToCalendar\(/],
    ['repair/public/resched/route.ts', /syncRepairToCalendar\(/],
    ['consultation/public/cancel/route.ts', /syncConsultationToCalendar\(/],
    ['consultation/public/resched/route.ts', /syncConsultationToCalendar\(/],
  ];
  for (const [file, re] of cases) {
    it(`${file} 가 달력 동기화를 부른다`, () => {
      expect(read(file)).toMatch(re);
    });
  }

  it('달력 지우기가 실패하면 일정 번호를 비우지 않는다(다시 지울 수 있게)', () => {
    for (const f of ['../../lib/google/repair-calendar-sync.ts', '../../lib/google/calendar-sync.ts']) {
      const src = fs.readFileSync(path.join(API, f), 'utf8');
      const deletes = src.match(/await deleteCalendarEvent\(/g) || [];
      const guarded = src.match(/const del = await deleteCalendarEvent\([^)]*\);\s*(?:\/\/[^\n]*\n\s*)*if \(!del\.ok\) return;/g) || [];
      expect(guarded.length, `${f}: 실패 확인 없이 id 를 비우는 지우기가 있다`).toBe(deletes.length);
    }
  });

  it('매시 보정 크론이 취소됐는데 달력에 남은 직접방문 건을 정리한다', () => {
    const src = read('cron/repair-calendar-backfill/route.ts');
    expect(src).toMatch(/\.eq\('status', 'cancelled'\)/);
    expect(src).toMatch(/\.not\('google_event_id', 'is', null\)/);
  });
});
