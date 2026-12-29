/**
 * Client service for 1-way sync: Điểm Danh PN 2027 Web App -> locked Google Sheet (Apps Script Web App).
 * Uses Content-Type: text/plain;charset=utf-8 to avoid browser CORS preflight issues with script.google.com.
 */

import { AttendanceWeekDoc, Member, getChurchReportMembers, isAttending } from '../types';
import {
  DA02_MOVEMENT_LABELS,
  Da02WorkspaceMeta,
  Da02WorkspaceState,
  formatDa02MemberCode,
} from '../types/da02';
import { buildDa02WeeklyRows, getEffectiveHomeVisit } from '../utils/da02Attendance';

export interface SheetSyncConfig {
  webAppUrl: string;
  secret: string;
  autoSyncOnSave: boolean;
  lastSyncAt?: string;
  lastSyncStatus?: 'ok' | 'error';
  lastSyncMessage?: string;
}

const SYNC_KEY_PREFIX = 'da02_2027_sheet_sync_v1_';

export function loadSheetSyncConfig(workspaceId: string): SheetSyncConfig {
  try {
    const raw = localStorage.getItem(`${SYNC_KEY_PREFIX}${workspaceId}`);
    if (!raw) return { webAppUrl: '', secret: '', autoSyncOnSave: false };
    const parsed = JSON.parse(raw) as Partial<SheetSyncConfig>;
    return {
      webAppUrl: parsed.webAppUrl ?? '',
      secret: parsed.secret ?? '',
      autoSyncOnSave: Boolean(parsed.autoSyncOnSave),
      lastSyncAt: parsed.lastSyncAt,
      lastSyncStatus: parsed.lastSyncStatus,
      lastSyncMessage: parsed.lastSyncMessage,
    };
  } catch {
    return { webAppUrl: '', secret: '', autoSyncOnSave: false };
  }
}

export function saveSheetSyncConfig(workspaceId: string, config: SheetSyncConfig): SheetSyncConfig {
  try {
    localStorage.setItem(`${SYNC_KEY_PREFIX}${workspaceId}`, JSON.stringify(config));
  } catch {
    // ignore quota errors
  }
  return config;
}

interface SyncResponse {
  ok: boolean;
  message?: string;
  error?: string;
  updatedAt?: string;
  spreadsheetName?: string;
}

async function postToAppsScript(url: string, payload: Record<string, unknown>): Promise<SyncResponse> {
  const cleanUrl = url.trim();
  if (!cleanUrl || !/^https:\/\/script\.google\.com\/macros\/s\//.test(cleanUrl)) {
    return {
      ok: false,
      error: 'URL Web App không hợp lệ (phải bắt đầu bằng https://script.google.com/macros/s/).',
    };
  }

  try {
    const res = await fetch(cleanUrl, {
      method: 'POST',
      headers: {
        // text/plain avoids CORS preflight OPTIONS request on Google Apps Script Web Apps
        'Content-Type': 'text/plain;charset=utf-8',
      },
      body: JSON.stringify(payload),
    });

    const text = await res.text();
    try {
      const json = JSON.parse(text) as SyncResponse;
      return json;
    } catch {
      return res.ok
        ? { ok: true, message: 'Đã gửi dữ liệu tới Google Sheet.' }
        : { ok: false, error: `HTTP ${res.status}: ${text.slice(0, 120)}` };
    }
  } catch (err) {
    return {
      ok: false,
      error: err instanceof Error ? err.message : 'Không kết nối được tới Google Apps Script.',
    };
  }
}

export async function pingSheetSync(config: SheetSyncConfig, workspace: Da02WorkspaceMeta): Promise<SyncResponse> {
  return postToAppsScript(config.webAppUrl, {
    action: 'ping',
    secret: config.secret.trim(),
    workspace: {
      id: workspace.id,
      code: workspace.code,
      name: workspace.name,
      idPrefix: workspace.idPrefix,
      region: workspace.region,
    },
  });
}

export async function syncDataToSheet(params: {
  config: SheetSyncConfig;
  workspace: Da02WorkspaceMeta;
  state: Da02WorkspaceState;
  members: Member[];
  attendance: Record<string, AttendanceWeekDoc>;
  mode: 'week' | 'all';
  weekKey?: string;
  year?: number;
}): Promise<SyncResponse> {
  const { config, workspace, state, members, attendance, mode, weekKey, year = 2027 } = params;
  const officialMembers = getChurchReportMembers(members).filter((m) => m.isActive);

  const weeklyRows = buildDa02WeeklyRows({
    year,
    members,
    attendance,
    homeVisitReceived: state.homeVisitReceived,
  });

  const targetWeeks =
    mode === 'week' && weekKey
      ? weeklyRows.filter((w) => w.week.weekKey === weekKey || w.week.isoWeekKey === weekKey)
      : weeklyRows.filter((w) => w.hasData);

  const rows: Record<string, unknown>[] = [];
  targetWeeks.forEach((w) => {
    const doc = attendance[w.week.isoWeekKey] ?? attendance[w.week.weekKey];
    const records = doc?.records ?? {};
    const receivedMap = state.homeVisitReceived[w.week.weekKey] ?? state.homeVisitReceived[w.week.isoWeekKey] ?? {};

    officialMembers.forEach((m, idx) => {
      const mask = records[m.id] ?? 0;
      const didGo = isAttending(mask, 4);
      const wasReceived = Boolean(receivedMap[m.id]);
      const eff = getEffectiveHomeVisit(didGo, wasReceived); // Priority rule: ĐI TG wins
      const memberCode = state.memberMeta[m.id]?.memberCode || formatDa02MemberCode(workspace.idPrefix, idx + 1);

      rows.push({
        weekKey: w.week.weekKey,
        memberCode,
        fullName: m.fullName,
        cn: isAttending(mask, 1) ? 1 : 0,
        pa: isAttending(mask, 2) ? 1 : 0,
        diTg: eff === 'go' ? 1 : 0,
        duocTg: eff === 'received' ? 1 : 0,
        tn: isAttending(mask, 8) ? 1 : 0,
        bc: isAttending(mask, 16) ? 1 : 0,
        ntt: isAttending(mask, 32) ? 1 : 0,
        ncss: isAttending(mask, 64) ? 1 : 0,
      });
    });
  });

  const weeklySummaries = targetWeeks.map((w) => ({
    weekKey: w.week.weekKey,
    month: w.week.month,
    weekInMonth: w.week.weekInMonth,
    startIso: w.week.startIso,
    endIso: w.week.endIso,
    cn: w.cn,
    pa: w.pa,
    diTg: w.diTg,
    duocTg: w.duocTg,
    tongTg: w.tongTg,
    tn: w.tn,
    bc: w.bc,
    ntt: w.ntt,
    ncss: w.ncss,
    baptism: w.baptism,
  }));

  const movements = state.movements.map((mv) => ({
    eventCode: mv.eventCode,
    memberCode: mv.memberCode,
    memberName: mv.memberName,
    effectiveDate: mv.effectiveDate,
    type: mv.type,
    typeLabel: DA02_MOVEMENT_LABELS[mv.type]?.label ?? mv.type,
    status: mv.status === 'approved' ? 'HỢP LỆ' : mv.status === 'rejected' ? 'TỪ CHỐI' : 'CHỜ DUYỆT',
    fromWorkspaceName: mv.fromWorkspaceName ?? '',
    toWorkspaceName: mv.toWorkspaceName ?? '',
    note: mv.note ?? '',
  }));

  const events = state.events.map((ev) => ({
    id: ev.id,
    weekKey: ev.weekKey,
    startDate: ev.startDate,
    endDate: ev.endDate,
    eventType: ev.eventType,
    title: ev.title,
    location: ev.location,
    owner: ev.owner,
    priority: ev.priority,
    status: ev.status,
    note: ev.note ?? '',
  }));

  return postToAppsScript(config.webAppUrl, {
    action: mode === 'week' ? 'sync_week' : 'sync_all',
    secret: config.secret.trim(),
    workspace: {
      id: workspace.id,
      code: workspace.code,
      name: workspace.name,
      idPrefix: workspace.idPrefix,
      region: workspace.region,
    },
    weekKey: weekKey ?? '',
    rows,
    weeklySummaries,
    movements,
    events,
  });
}
