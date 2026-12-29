/**
 * Client service for safe 1-way sync into unlocked ranges of
 * `Bản sao của DA02_PN16_TAN_PHU_2027`:
 *   - TẠO MÃ ĐỊNH DANH : B7:D520, G7:I520
 *   - ĐẶT TÊN TỔ NHỎ   : B2:C21
 *   - DANH SÁCH CHÍNH  : A7:D500, P7:AMI500 (auto skips E:J, K:L, AC:AD & any formula cell)
 */

import { AttendanceWeekDoc, Member, getMemberKind } from '../types';
import { Da02WorkspaceMeta, Da02WorkspaceState, formatDa02MemberCode } from '../types/da02';

export interface SheetSyncTargets {
  ids: boolean;    // TẠO MÃ ĐỊNH DANH (B7:D520, G7:I520)
  groups: boolean; // ĐẶT TÊN TỔ NHỎ (B2:C21)
  main: boolean;   // DANH SÁCH CHÍNH (A7:D500, P7:AMI500)
}

export interface SheetSyncReport {
  ok: boolean;
  message?: string;
  error?: string;
  updatedAt?: string;
  spreadsheetName?: string;
  foundTabs?: string[];
  counts?: {
    idsUpdated?: number;
    groupsUpdated?: number;
    mainUpdated?: number;
  };
  updatedRanges?: string[];
  skippedProtected?: string[];
  skippedFormulas?: number;
  warnings?: string[];
}

export interface SheetSyncConfig {
  webAppUrl: string;
  secret: string;
  autoSyncOnSave: boolean;
  lastSyncAt?: string;
  lastSyncStatus?: 'ok' | 'error';
  lastSyncMessage?: string;
  lastReport?: SheetSyncReport;
}

const SYNC_KEY_PREFIX = 'da02_2027_sheet_sync_v1_';

export const UNLOCKED_SHEET_MAP = [
  {
    id: 'ids' as const,
    sheetName: 'TẠO MÃ ĐỊNH DANH',
    unlockedRanges: ['B7:D520', 'G7:I520'],
    protectedNote: 'Giữ nguyên mã cột A, công thức cột K và các cột liên kết',
    fields: 'Họ tên, Phái, Năm sinh, Trạng thái hồ sơ, Địa chỉ, Số ĐTDĐ',
  },
  {
    id: 'groups' as const,
    sheetName: 'ĐẶT TÊN TỔ NHỎ',
    unlockedRanges: ['B2:C21'],
    protectedNote: 'Giữ nguyên STT cột A và cột tên đầy đủ D',
    fields: 'Tên các tổ nhỏ & người phụ trách (tối đa 20 tổ)',
  },
  {
    id: 'main' as const,
    sheetName: 'DANH SÁCH CHÍNH',
    unlockedRanges: ['A7:D500', 'P7:AMI500'],
    protectedNote: 'Tự né cột công thức E:J, cột khóa K:L, AC:AD & mọi ô có công thức',
    fields: 'Mã gia đình, Tổ nhỏ, Tư gia & điểm danh tuần (bọc try/catch từng cột)',
  },
];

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
      lastReport: parsed.lastReport,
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

async function postToAppsScript(url: string, payload: Record<string, unknown>): Promise<SheetSyncReport> {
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
        // text/plain avoids CORS preflight OPTIONS on Google Apps Script Web Apps
        'Content-Type': 'text/plain;charset=utf-8',
      },
      body: JSON.stringify(payload),
    });

    const text = await res.text();
    try {
      return JSON.parse(text) as SheetSyncReport;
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

export async function pingSheetSync(
  config: SheetSyncConfig,
  workspace: Da02WorkspaceMeta
): Promise<SheetSyncReport> {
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

export async function syncUnlockedRangesToSheet(params: {
  config: SheetSyncConfig;
  workspace: Da02WorkspaceMeta;
  state: Da02WorkspaceState;
  members: Member[];
  attendance: Record<string, AttendanceWeekDoc>;
  targets: SheetSyncTargets;
}): Promise<SheetSyncReport> {
  const { config, workspace, state, members, targets } = params;

  const groupIndexByName = new Map<string, number>();
  state.smallGroups.forEach((g) => {
    groupIndexByName.set(g.name.toLowerCase(), g.index);
    groupIndexByName.set(`${g.index}. ${g.name}`.toLowerCase(), g.index);
  });

  const payloadMembers = members.map((m, idx) => {
    const meta = state.memberMeta[m.id];
    const isSecondary = getMemberKind(m) === 'secondary';
    const memberCode = meta?.memberCode || formatDa02MemberCode(workspace.idPrefix, idx + 1);
    const groupName = meta?.smallGroupName || m.group || '';
    const gIdx = groupIndexByName.get(groupName.toLowerCase()) ?? '';

    return {
      memberCode,
      fullName: m.fullName,
      gender: meta?.gender ?? '',
      birthYear: meta?.birthYear ?? '',
      status: meta?.status ?? (isSecondary ? 'Đang ở DS phụ' : 'Đang ở DS chính'),
      address: meta?.address ?? '',
      phone: m.phone ?? '',
      familyCode: meta?.familyCode ?? '',
      smallGroupName: groupName,
      smallGroupIndex: gIdx,
      homeCareStatus: meta?.homeCareStatus ?? '',
    };
  });

  const smallGroups = state.smallGroups.slice(0, 20).map((g) => ({
    index: g.index,
    name: g.name,
    leader: g.leader,
  }));

  const action =
    targets.ids && targets.groups && targets.main
      ? 'sync_unlocked_all'
      : targets.ids && !targets.groups && !targets.main
      ? 'sync_ids'
      : !targets.ids && targets.groups && !targets.main
      ? 'sync_groups'
      : !targets.ids && !targets.groups && targets.main
      ? 'sync_main'
      : 'sync_unlocked_all';

  return postToAppsScript(config.webAppUrl, {
    action,
    targets,
    secret: config.secret.trim(),
    workspace: {
      id: workspace.id,
      code: workspace.code,
      name: workspace.name,
      idPrefix: workspace.idPrefix,
      region: workspace.region,
    },
    members: payloadMembers,
    smallGroups,
  });
}
