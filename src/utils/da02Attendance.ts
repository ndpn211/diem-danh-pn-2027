/**
 * DA02 Attendance Helpers:
 * Implements the exact rule separating "Đi tư gia" (ĐI TG) and "Được tư gia" (ĐƯỢC TG):
 *   - If BOTH are checked for a member in the same week, ONLY count "ĐI TG" (no double counting).
 *   - Bàn-Chúa (BC) and Nói tiên tri (NTT) are independent.
 */

import { AttendanceWeekDoc, isAttending, Member, getChurchReportMembers } from '../types';
import { getDa02CalendarWeeks, Da02WeekInfo } from './calendar2027';

export type EffectiveHomeVisitType = 'go' | 'received' | 'none';

export function getEffectiveHomeVisit(
  didGo: boolean,
  wasReceived: boolean
): EffectiveHomeVisitType {
  if (didGo) return 'go';           // Priority rule: ĐI TG wins if both checked
  if (wasReceived) return 'received';
  return 'none';
}

export interface Da02WeeklyReportRow {
  week: Da02WeekInfo;
  hasData: boolean;
  cn: number;
  pa: number;
  diTg: number;
  duocTg: number;
  tongTg: number;
  tn: number;
  bc: number;
  ntt: number;
  ncss: number;
  baptism: number;
  duplicateTgWarnings: number; // count of members who had BOTH đi TG & được TG checked
}

export interface Da02MonthlyReportRow {
  month: number;
  monthKey: string;
  requiredWeeks: number;
  recordedWeeks: number;
  isComplete: boolean;
  ntxConfirmed: boolean;
  ntxCount: number;
  pa: number | null;
  bt: number;
  diTg: number | null;
  duocTg: number | null;
  tongTg: number | null;
  tn: number | null;
  ntt: number | null;
  cn: number | null;
  ncss: number | null;
  bc: number | null;
  /** Provisional values (Tạm tính - col F) even when weeks are incomplete */
  provisional: {
    pa: number;
    diTg: number;
    duocTg: number;
    tongTg: number;
    tn: number;
    ntt: number;
    cn: number;
    ncss: number;
    bc: number;
  };
}

function avg(nums: number[]): number {
  if (nums.length === 0) return 0;
  return Math.round((nums.reduce((s, n) => s + n, 0) / nums.length) * 10) / 10;
}

export function buildDa02WeeklyRows(params: {
  year: number;
  members: Member[];
  attendance: Record<string, AttendanceWeekDoc>;
  homeVisitReceived: Record<string, Record<string, boolean>>;
}): Da02WeeklyReportRow[] {
  const { year, members, attendance, homeVisitReceived } = params;
  const officialMembers = getChurchReportMembers(members).filter((m) => m.isActive);
  const weeks = getDa02CalendarWeeks(year);

  return weeks.map((week) => {
    const doc = attendance[week.isoWeekKey] ?? attendance[week.weekKey];
    const records = doc?.records ?? {};
    const receivedMap = homeVisitReceived[week.weekKey] ?? homeVisitReceived[week.isoWeekKey] ?? {};

    let cn = 0, pa = 0, diTg = 0, duocTg = 0, tn = 0, bc = 0, ntt = 0, ncss = 0, duplicateTgWarnings = 0;

    for (const m of officialMembers) {
      const mask = records[m.id] ?? 0;
      if (isAttending(mask, 1)) cn += 1;
      if (isAttending(mask, 2)) pa += 1;
      const didGo = isAttending(mask, 4);
      const wasReceived = Boolean(receivedMap[m.id]);
      if (didGo && wasReceived) duplicateTgWarnings += 1;
      const eff = getEffectiveHomeVisit(didGo, wasReceived);
      if (eff === 'go') diTg += 1;
      else if (eff === 'received') duocTg += 1;
      if (isAttending(mask, 8)) tn += 1;
      if (isAttending(mask, 16)) bc += 1;
      if (isAttending(mask, 32)) ntt += 1;
      if (isAttending(mask, 64)) ncss += 1;
    }

    const hasData =
      Object.keys(records).length > 0 || Object.values(receivedMap).some(Boolean);

    const baptism = officialMembers.filter((m) => {
      if (!m.baptismDate) return false;
      return m.baptismDate >= week.startIso && m.baptismDate <= week.endIso;
    }).length;

    return {
      week,
      hasData,
      cn,
      pa,
      diTg,
      duocTg,
      tongTg: diTg + duocTg,
      tn,
      bc,
      ntt,
      ncss,
      baptism,
      duplicateTgWarnings,
    };
  });
}

export function buildDa02MonthlyRows(params: {
  year: number;
  weeklyRows: Da02WeeklyReportRow[];
  confirmedNtxMonths: Record<string, boolean>;
  officialActiveCount: number;
}): Da02MonthlyReportRow[] {
  const { year, weeklyRows, confirmedNtxMonths, officialActiveCount } = params;
  const rows: Da02MonthlyReportRow[] = [];

  for (let m = 1; m <= 12; m++) {
    const monthKey = `${year}-${String(m).padStart(2, '0')}`;
    const mWeeks = weeklyRows.filter((w) => w.week.month === m);
    const active = mWeeks.filter((w) => w.hasData);
    const requiredWeeks = mWeeks.length;
    const recordedWeeks = active.length;
    const isComplete = requiredWeeks > 0 && recordedWeeks === requiredWeeks;
    const ntxConfirmed = Boolean(confirmedNtxMonths[monthKey]);

    const provisional = {
      pa: avg(active.map((w) => w.pa)),
      diTg: avg(active.map((w) => w.diTg)),
      duocTg: avg(active.map((w) => w.duocTg)),
      tongTg: avg(active.map((w) => w.tongTg)),
      tn: avg(active.map((w) => w.tn)),
      ntt: avg(active.map((w) => w.ntt)),
      cn: avg(active.map((w) => w.cn)),
      ncss: avg(active.map((w) => w.ncss)),
      bc: avg(active.map((w) => w.bc)),
    };

    const bt = mWeeks.reduce((s, w) => s + w.baptism, 0);

    rows.push({
      month: m,
      monthKey,
      requiredWeeks,
      recordedWeeks,
      isComplete,
      ntxConfirmed,
      ntxCount: officialActiveCount,
      pa: isComplete ? provisional.pa : null,
      bt,
      diTg: isComplete ? provisional.diTg : null,
      duocTg: isComplete ? provisional.duocTg : null,
      tongTg: isComplete ? provisional.tongTg : null,
      tn: isComplete ? provisional.tn : null,
      ntt: isComplete ? provisional.ntt : null,
      cn: isComplete ? provisional.cn : null,
      ncss: isComplete ? provisional.ncss : null,
      bc: isComplete ? provisional.bc : null,
      provisional,
    });
  }

  return rows;
}
