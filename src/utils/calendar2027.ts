/**
 * DA02 2027 Calendar Utility — exact match with LICH_DIEM_DANH & BC TUẦN TEST 2027
 * from DA02_PN16_TAN_PHU_2027.xlsx:
 *   - Week runs Monday -> Sunday.
 *   - Month & Year are determined by SUNDAY (Chủ nhật).
 *   - WEEK_KEY format: "YYYY-MM-W#" (e.g. "2027-01-W1" = 28/12/2026 - 03/01/2027).
 */

import { getWeekInfoFromDate } from './dates';

export interface Da02WeekInfo {
  weekKey: string;         // e.g. '2027-01-W1'
  isoWeekKey: string;      // matching app AttendanceWeekDoc key
  year: number;
  month: number;           // 1..12 (by Sunday)
  weekInMonth: number;     // 1..5
  monday: Date;
  sunday: Date;
  startIso: string;        // YYYY-MM-DD
  endIso: string;          // YYYY-MM-DD
  label: string;           // e.g. 'TUẦN 1 (28/12/2026 - 03/01/2027)'
  shortRange: string;      // e.g. '28/12 - 03/01'
  monthKey: string;        // e.g. '2027-01'
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function toIsoDate(d: Date): string {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function toVnDate(d: Date): string {
  return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`;
}

function toShortVn(d: Date): string {
  return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}`;
}

/**
 * Finds the first Sunday that falls inside `year` (month 1, day 1..7),
 * then walks week-by-week for every Sunday in `year`.
 */
export function getDa02CalendarWeeks(year = 2027): Da02WeekInfo[] {
  const jan1 = new Date(year, 0, 1);
  const firstSunday = new Date(jan1);
  const day = jan1.getDay(); // 0 = Sun
  const offsetToSunday = day === 0 ? 0 : 7 - day;
  firstSunday.setDate(jan1.getDate() + offsetToSunday);

  const weeks: Da02WeekInfo[] = [];
  const monthCounters: Record<number, number> = {};

  const cursor = new Date(firstSunday);
  while (cursor.getFullYear() === year) {
    const sunday = new Date(cursor);
    const monday = new Date(sunday);
    monday.setDate(sunday.getDate() - 6);

    const month = sunday.getMonth() + 1;
    monthCounters[month] = (monthCounters[month] ?? 0) + 1;
    const weekInMonth = monthCounters[month];
    const monthKey = `${year}-${pad2(month)}`;
    const weekKey = `${monthKey}-W${weekInMonth}`;

    // Map to app's ISO weekKey using Thursday of this Monday-Sunday week
    const thursday = new Date(monday);
    thursday.setDate(monday.getDate() + 3);
    const isoWeekKey = getWeekInfoFromDate(thursday).weekKey;

    weeks.push({
      weekKey,
      isoWeekKey,
      year,
      month,
      weekInMonth,
      monday,
      sunday,
      startIso: toIsoDate(monday),
      endIso: toIsoDate(sunday),
      label: `TUẦN ${weekInMonth} (${toVnDate(monday)} - ${toVnDate(sunday)})`,
      shortRange: `${toShortVn(monday)} - ${toShortVn(sunday)}`,
      monthKey,
    });

    cursor.setDate(cursor.getDate() + 7);
  }

  return weeks;
}

export function getDa02WeeksForMonth(year: number, month: number): Da02WeekInfo[] {
  return getDa02CalendarWeeks(year).filter((w) => w.month === month);
}

export function getDa02WeekByDate(dateInput: Date | string, fallbackYear = 2027): Da02WeekInfo | null {
  const d =
    typeof dateInput === 'string'
      ? new Date(dateInput.includes('T') ? dateInput : `${dateInput}T00:00:00`)
      : dateInput;
  if (Number.isNaN(d.getTime())) return null;

  // Sunday of this Monday-Sunday week
  const sunday = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const day = sunday.getDay();
  if (day !== 0) {
    sunday.setDate(sunday.getDate() + (7 - day));
  }
  const targetYear = sunday.getFullYear();
  const weeks = getDa02CalendarWeeks(targetYear || fallbackYear);
  const sundayIso = toIsoDate(sunday);
  return weeks.find((w) => w.endIso === sundayIso) ?? null;
}

export function getDa02RequiredWeeksPerMonth(year = 2027): Record<number, number> {
  const counts: Record<number, number> = {};
  for (const w of getDa02CalendarWeeks(year)) {
    counts[w.month] = (counts[w.month] ?? 0) + 1;
  }
  return counts;
}
