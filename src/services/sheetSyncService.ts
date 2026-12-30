/**
 * Client service for ultra-fast, safe sync into unlocked ranges of
 * `Bản sao của DA02_PN16_TAN_PHU_2027` ("chạm đâu ghi đó"):
 *   - TẠO MÃ ĐỊNH DANH : B7:D520, G7:I520
 *   - ĐẶT TÊN TỔ NHỎ   : B2:C21
 *   - DANH SÁCH CHÍNH  : A7:D500, P7:AMI500 (auto skips E:J, K:L, AC:AD & any formula cell)
 *
 * Architecture:
 *   - `upsertCells` (debounced 1.2s queue) for instant cell-level writes on attendance taps & member edits
 *   - `syncWeek` for syncing ONLY the currently selected week on `DANH SÁCH CHÍNH`
 *   - `getData` / `doGet` for lightweight directory & row/week column mapping (reads only up to `getLastRow()`)
 */

import { AttendanceWeekDoc, Member, getMemberKind, isAttending } from '../types';
import { Da02MemberMeta, Da02SmallGroupDef, Da02WorkspaceMeta, Da02WorkspaceState } from '../types/da02';
import { Da02WeekInfo, getDa02CalendarWeeks } from '../utils/calendar2027';
import { getEffectiveHomeVisit } from '../utils/da02Attendance';
import { getWeekInfoFromKey } from '../utils/dates';

export interface SheetCellUpsert {
  sheet: 'TẠO MÃ ĐỊNH DANH' | 'ĐẶT TÊN TỔ NHỎ' | 'DANH SÁCH CHÍNH';
  a1?: string;
  row?: number;
  col?: number;
  colLetter?: string;
  maDinhDanh?: string;
  memberCode?: string;
  fullName?: string;
  weekLabel?: string;
  dateRange?: string;
  startCol?: number;
  meetingOffset?: number;
  value: string | number;
}

export interface SheetWeekColumnInfo {
  label: string;
  startCol: number;
  colLetter: string;
}

export interface SheetPulledMember {
  row: number;
  sheetRow?: number;
  idSheetRow?: number;
  maDinhDanh?: string;
  memberCode: string;
  hoTen?: string;
  fullName: string;
  toNho?: string;
  smallGroupName: string;
  smallGroupIndex: string | number;
  familyCode: string;
  homeCareStatus: string;
  gender?: string;
  birthYear?: string | number;
  status?: string;
  isStudent?: boolean;
  ageGroup?: string;
  baptismYear?: string;
  note?: string;
  phone?: string;
  address?: string;
}

export interface SheetDirectorySnapshot {
  ok: boolean;
  action?: string;
  sourceTab?: string;
  duplicatesSkipped?: number;
  spreadsheetName?: string;
  mainIdColLetter?: string;
  totalCount?: number;
  smallGroups?: Array<{ row: number; index: number; name: string; leader: string; fullName: string }>;
  idDirectory?: Array<{
    row: number;
    sheetRow?: number;
    maDinhDanh?: string;
    memberCode: string;
    hoTen?: string;
    fullName: string;
    gender: string;
    birthYear: string | number;
    status: string;
    address: string;
    phone: string;
  }>;
  members?: SheetPulledMember[];
  weekColumns?: SheetWeekColumnInfo[];
  timestamp?: string;
  error?: string;
}

export interface SheetSyncReport {
  ok: boolean;
  action?: string;
  message?: string;
  error?: string;
  updatedAt?: string;
  spreadsheetName?: string;
  foundTabs?: string[];
  weekStartCol?: number;
  weekColLetter?: string;
  counts?: {
    idsUpdated?: number;
    groupsUpdated?: number;
    mainUpdated?: number;
    cellsWritten?: number;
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

export interface SheetQueueStatus {
  pendingCount: number;
  flushing: boolean;
  lastMessage?: string;
  lastError?: string;
  lastSyncedAt?: string;
}

const SYNC_KEY_PREFIX = 'da02_2027_sheet_sync_v1_';
const CACHE_KEY_PREFIX = 'da02_2027_sheet_cache_v1_';
const QUEUE_DEBOUNCE_MS = 1200;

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
    fields: 'Mã gia đình, Tổ nhỏ, Tư gia & điểm danh đúng 1 tuần (upsertCells / syncWeek)',
  },
];

export function loadSheetSyncConfig(workspaceId: string): SheetSyncConfig {
  try {
    const raw = localStorage.getItem(`${SYNC_KEY_PREFIX}${workspaceId}`);
    if (!raw) return { webAppUrl: '', secret: '', autoSyncOnSave: true };
    const parsed = JSON.parse(raw) as Partial<SheetSyncConfig>;
    return {
      webAppUrl: parsed.webAppUrl ?? '',
      secret: parsed.secret ?? '',
      autoSyncOnSave: parsed.autoSyncOnSave !== undefined ? Boolean(parsed.autoSyncOnSave) : true,
      lastSyncAt: parsed.lastSyncAt,
      lastSyncStatus: parsed.lastSyncStatus,
      lastSyncMessage: parsed.lastSyncMessage,
      lastReport: parsed.lastReport,
    };
  } catch {
    return { webAppUrl: '', secret: '', autoSyncOnSave: true };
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

function normalizeNameKey(name: string): string {
  return name.trim().replace(/\s+/g, ' ').toLowerCase();
}

function normalizeCodeKey(code?: string): string {
  return String(code || '').trim().replace(/\s+/g, '').toUpperCase();
}

interface CachedSheetIndex {
  /** Maps normalized fullName -> real maDinhDanh ONLY when the name is unique on the Sheet */
  codeByUniqueName: Record<string, string>;
  weekStartColByLabel: Record<string, number>;
  weekColumns: SheetWeekColumnInfo[];
  updatedAt: string;
}

const memoryIndexCache = new Map<string, CachedSheetIndex>();

function loadCachedSheetIndex(workspaceId: string): CachedSheetIndex | null {
  const mem = memoryIndexCache.get(workspaceId);
  if (mem) return mem;
  try {
    const raw = localStorage.getItem(`${CACHE_KEY_PREFIX}${workspaceId}`);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<CachedSheetIndex>;
    const normalized: CachedSheetIndex = {
      codeByUniqueName: parsed.codeByUniqueName ?? {},
      weekStartColByLabel: parsed.weekStartColByLabel ?? {},
      weekColumns: parsed.weekColumns ?? [],
      updatedAt: parsed.updatedAt ?? '',
    };
    memoryIndexCache.set(workspaceId, normalized);
    return normalized;
  } catch {
    return null;
  }
}

function saveCachedSheetIndex(workspaceId: string, snapshot: SheetDirectorySnapshot): CachedSheetIndex {
  const codeByUniqueName: Record<string, string> = {};
  const duplicateNames = new Set<string>();
  const weekStartColByLabel: Record<string, number> = {};

  const recordNameCode = (rawName: string, rawCode: string) => {
    const n = normalizeNameKey(rawName);
    const c = normalizeCodeKey(rawCode);
    if (!n || !c) return;
    if (duplicateNames.has(n)) return;
    if (codeByUniqueName[n] && codeByUniqueName[n] !== c) {
      delete codeByUniqueName[n];
      duplicateNames.add(n);
      return;
    }
    codeByUniqueName[n] = c;
  };

  (snapshot.members ?? []).forEach((m) => {
    recordNameCode(m.fullName, m.maDinhDanh || m.memberCode);
  });

  (snapshot.idDirectory ?? []).forEach((d) => {
    recordNameCode(d.fullName, d.maDinhDanh || d.memberCode);
  });

  const weekColumns = snapshot.weekColumns ?? [];
  weekColumns.forEach((w) => {
    weekStartColByLabel[w.label.trim().toUpperCase()] = w.startCol;
  });

  const index: CachedSheetIndex = {
    codeByUniqueName,
    weekStartColByLabel,
    weekColumns,
    updatedAt: snapshot.timestamp || new Date().toISOString(),
  };

  memoryIndexCache.set(workspaceId, index);
  try {
    localStorage.setItem(`${CACHE_KEY_PREFIX}${workspaceId}`, JSON.stringify(index));
  } catch {
    // ignore quota errors
  }
  return index;
}

/**
 * Resolves a member's real `maDinhDanh` from explicit metadata or unique Sheet directory match.
 * NEVER fabricates a fake code from array index (`idx + 1`).
 */
export function resolveRealMaDinhDanh(
  workspaceId: string,
  fullName: string,
  explicitCode?: string
): string | undefined {
  const direct = normalizeCodeKey(explicitCode);
  if (direct) return direct;
  const index = loadCachedSheetIndex(workspaceId);
  if (!index) return undefined;
  const fromUnique = index.codeByUniqueName[normalizeNameKey(fullName)];
  return fromUnique || undefined;
}

async function postToAppsScript<T = SheetSyncReport>(
  url: string,
  payload: Record<string, unknown>
): Promise<T> {
  const cleanUrl = url.trim();
  if (!cleanUrl || !/^https:\/\/script\.google\.com\/macros\/s\//.test(cleanUrl)) {
    return {
      ok: false,
      error: 'URL Web App không hợp lệ (phải bắt đầu bằng https://script.google.com/macros/s/).',
    } as T;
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
      return JSON.parse(text) as T;
    } catch {
      return (res.ok
        ? { ok: true, message: 'Đã gửi dữ liệu tới Google Sheet.' }
        : { ok: false, error: `HTTP ${res.status}: ${text.slice(0, 120)}` }) as T;
    }
  } catch (err) {
    return {
      ok: false,
      error: err instanceof Error ? err.message : 'Không kết nối được tới Google Apps Script.',
    } as T;
  }
}

export async function pingSheetSync(
  config: SheetSyncConfig,
  workspace: Da02WorkspaceMeta
): Promise<SheetSyncReport> {
  return postToAppsScript<SheetSyncReport>(config.webAppUrl, {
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

/**
 * Fetches lightweight directory & week column map from Apps Script (`action: "getData"`, reads only to `getLastRow()`).
 * Caches row & column indices locally so subsequent `upsertCells` writes hit exact `(row, col)` directly.
 */
export async function fetchSheetDirectory(
  config: SheetSyncConfig,
  workspaceId: string
): Promise<SheetDirectorySnapshot> {
  const res = await postToAppsScript<SheetDirectorySnapshot>(config.webAppUrl, {
    action: 'getData',
    secret: config.secret.trim(),
  });
  if (res.ok) {
    saveCachedSheetIndex(workspaceId, res);
  }
  return res;
}

/**
 * Pulls 100% of members from `DANH SÁCH CHÍNH` (row 7..lastRow via `getDisplayValues()`)
 * along with small group definitions from `ĐẶT TÊN TỔ NHỎ` via `action: "pullMembers"`.
 */
export async function pullMembersFromSheet(
  config: SheetSyncConfig,
  workspaceId: string
): Promise<SheetDirectorySnapshot> {
  const res = await postToAppsScript<SheetDirectorySnapshot>(config.webAppUrl, {
    action: 'pullMembers',
    secret: config.secret.trim(),
  });
  if (res.ok) {
    saveCachedSheetIndex(workspaceId, res);
  }
  return res;
}

/**
 * Sends a batch of cell upserts directly via `action: "upsertCells"`.
 */
export async function upsertSheetCells(
  config: SheetSyncConfig,
  cells: SheetCellUpsert[]
): Promise<SheetSyncReport> {
  if (cells.length === 0) {
    return { ok: true, action: 'upsertCells', counts: { cellsWritten: 0 }, message: 'Không có ô nào thay đổi.' };
  }
  return postToAppsScript<SheetSyncReport>(config.webAppUrl, {
    action: 'upsertCells',
    secret: config.secret.trim(),
    cells,
  });
}

/**
 * Resolves any app weekKey (`2027-W01` or `2027-01-W1`) to its DA02 calendar week info.
 */
export function resolveDa02WeekForKey(weekKey: string): Da02WeekInfo | null {
  const yearMatch = weekKey.match(/^(\d{4})/);
  const year = yearMatch ? Number(yearMatch[1]) : 2027;
  const candidateYears = year === 2027 ? [2027] : [year, 2027];

  for (const y of candidateYears) {
    const weeks = getDa02CalendarWeeks(y);
    const exact = weeks.find((w) => w.weekKey === weekKey || w.isoWeekKey === weekKey);
    if (exact) return exact;
  }

  // Fallback via Monday/Sunday date from ISO week key
  if (/^\d{4}-W\d{2}$/.test(weekKey)) {
    const info = getWeekInfoFromKey(weekKey);
    const weeks = getDa02CalendarWeeks(info.year);
    const byDate = weeks.find((w) => w.isoWeekKey === weekKey);
    if (byDate) return byDate;
    if (weeks.length > 0) return weeks[0];
  }

  return null;
}

function extractDateRangeFromLabel(label: string): string {
  const m = label.match(/\(([^)]+)\)/);
  return m ? m[1].trim() : '';
}

function findCachedStartCol(index: CachedSheetIndex | null, weekLabel: string, dateRange: string): number | undefined {
  if (!index) return undefined;
  const upper = weekLabel.trim().toUpperCase();
  if (index.weekStartColByLabel[upper]) return index.weekStartColByLabel[upper];
  if (dateRange) {
    const hit = index.weekColumns.find((w) => w.label.includes(dateRange));
    if (hit) return hit.startCol;
  }
  return undefined;
}

/**
 * Maps an attendance bitmask bit to its column offset(s) inside a 15-column week block on `DANH SÁCH CHÍNH`:
 *  - bit 1  (Cầu nguyện)  -> +0 (CN)
 *  - bit 2  (Phúc Âm)     -> +1 (P.Â)
 *  - bit 4  (Đi tư gia)   -> +2 (ĐI)
 *  - bit 8  (Tổ nhỏ)      -> +4 (TỔ)
 *  - bit 16 (Bàn-Chúa)    -> +5 (BC)
 *  - bit 32 (Nói tiên tri)-> +6 (NTT)
 *  - bit 64 (Đọc NCSS)    -> +7..+12 (T2..T7 so BYROW TRUNG BÌNH calculates 1/0 accurately)
 */
export function getMeetingOffsetsForBit(bit: number): number[] {
  switch (bit) {
    case 1:
      return [0];
    case 2:
      return [1];
    case 4:
      return [2];
    case 8:
      return [4];
    case 16:
      return [5];
    case 32:
      return [6];
    case 64:
      return [7, 8, 9, 10, 11, 12];
    default:
      return [];
  }
}

/**
 * Builds targeted `upsertCells` payloads for a single attendance toggle or bulk change.
 * NEVER sends a fixed `row` from the App — always sends `maDinhDanh` (and `fullName`)
 * so `SyncToSheet.gs` dynamically resolves `maDinhDanh -> rowThựcTế` on the live Sheet.
 */
export function buildAttendanceCellUpserts(params: {
  workspaceId: string;
  weekKey: string;
  member: Member;
  memberCode?: string;
  bit?: number;
  present?: boolean;
  homeVisitReceived?: boolean;
}): SheetCellUpsert[] {
  const { workspaceId, weekKey, member, memberCode, bit, present, homeVisitReceived } = params;
  const week = resolveDa02WeekForKey(weekKey);
  if (!week) return [];

  const dateRange = extractDateRangeFromLabel(week.label);
  const index = loadCachedSheetIndex(workspaceId);
  const maDinhDanh = resolveRealMaDinhDanh(workspaceId, member.fullName, memberCode);
  const cachedStartCol = findCachedStartCol(index, week.label, dateRange);

  const cells: SheetCellUpsert[] = [];

  if (bit !== undefined && present !== undefined) {
    const offsets = getMeetingOffsetsForBit(bit);
    const val: 1 | '' = present ? 1 : '';
    for (const offset of offsets) {
      cells.push({
        sheet: 'DANH SÁCH CHÍNH',
        maDinhDanh,
        memberCode: maDinhDanh,
        fullName: member.fullName,
        weekLabel: week.label,
        dateRange,
        startCol: cachedStartCol,
        meetingOffset: offset,
        value: val,
      });
    }
  }

  if (homeVisitReceived !== undefined) {
    const offset = 3; // ĐƯỢC TG
    const val: 1 | '' = homeVisitReceived ? 1 : '';
    cells.push({
      sheet: 'DANH SÁCH CHÍNH',
      maDinhDanh,
      memberCode: maDinhDanh,
      fullName: member.fullName,
      weekLabel: week.label,
      dateRange,
      startCol: cachedStartCol,
      meetingOffset: offset,
      value: val,
    });
  }

  return cells;
}

/**
 * Builds targeted `upsertCells` payloads when a member's profile is edited on UI.
 * NEVER sends a fixed `row` — always identifies the member by `maDinhDanh` (and `fullName`).
 * Only touches unlocked columns:
 *  - `TẠO MÃ ĐỊNH DANH`: B (fullName), C (gender), D (birthYear), G (status), H (address), I (phone)
 *  - `DANH SÁCH CHÍNH`: A (familyCode), B (smallGroupName), C (homeCareStatus), D (smallGroupIndex)
 */
export function buildMemberEditCellUpserts(params: {
  workspaceId: string;
  member: Member;
  meta?: Da02MemberMeta;
  smallGroups?: Da02SmallGroupDef[];
}): SheetCellUpsert[] {
  const { workspaceId, member, meta, smallGroups = [] } = params;
  const maDinhDanh = resolveRealMaDinhDanh(workspaceId, member.fullName, meta?.memberCode);

  const isSecondary = getMemberKind(member) === 'secondary';
  const statusVal = meta?.status ?? (isSecondary ? 'Đang ở DS phụ' : 'Đang ở DS chính');
  const groupName = meta?.smallGroupName || member.group || '';
  const matchedGroup = smallGroups.find(
    (g) =>
      g.name.toLowerCase() === groupName.toLowerCase() ||
      `${g.index}. ${g.name}`.toLowerCase() === groupName.toLowerCase()
  );

  const cells: SheetCellUpsert[] = [];

  const pushIdCell = (col: number, value: string | number | undefined) => {
    if (value === undefined) return;
    cells.push({
      sheet: 'TẠO MÃ ĐỊNH DANH',
      maDinhDanh,
      memberCode: maDinhDanh,
      fullName: member.fullName,
      col,
      value,
    });
  };

  pushIdCell(2, member.fullName); // B
  if (meta?.gender) pushIdCell(3, meta.gender); // C
  if (meta?.birthYear) pushIdCell(4, meta.birthYear); // D
  pushIdCell(7, statusVal); // G
  if (meta?.address !== undefined) pushIdCell(8, meta.address); // H
  if (member.phone !== undefined) pushIdCell(9, member.phone); // I

  const pushMainCell = (col: number, value: string | number | undefined) => {
    if (value === undefined) return;
    cells.push({
      sheet: 'DANH SÁCH CHÍNH',
      maDinhDanh,
      memberCode: maDinhDanh,
      fullName: member.fullName,
      col,
      value,
    });
  };

  if (meta?.familyCode !== undefined) pushMainCell(1, meta.familyCode); // A
  if (groupName) pushMainCell(2, groupName); // B
  if (meta?.homeCareStatus !== undefined) pushMainCell(3, meta.homeCareStatus); // C
  if (matchedGroup) pushMainCell(4, matchedGroup.index); // D

  return cells;
}

/**
 * Syncs ONLY the selected week's attendance columns on `DANH SÁCH CHÍNH` via `action: "syncWeek"`.
 * Strictly sends real `maDinhDanh` (NEVER fabricates fake codes from `idx + 1`!).
 */
export async function syncWeekToSheet(params: {
  config: SheetSyncConfig;
  workspace: Da02WorkspaceMeta;
  state: Da02WorkspaceState;
  members: Member[];
  attendance: Record<string, AttendanceWeekDoc>;
  weekKey: string;
  meetingOffset?: number;
}): Promise<SheetSyncReport> {
  const { config, workspace, state, members, attendance, weekKey, meetingOffset } = params;
  const week = resolveDa02WeekForKey(weekKey);
  if (!week) {
    return {
      ok: false,
      error: `Không xác định được tuần "${weekKey}" trong lịch DA02 2027.`,
    };
  }

  const dateRange = extractDateRangeFromLabel(week.label);
  const index = loadCachedSheetIndex(workspace.id);
  const cachedStartCol = findCachedStartCol(index, week.label, dateRange);

  const doc = attendance[week.isoWeekKey] ?? attendance[week.weekKey] ?? attendance[weekKey];
  const records = doc?.records ?? {};
  const receivedMap =
    state.homeVisitReceived[week.weekKey] ??
    state.homeVisitReceived[week.isoWeekKey] ??
    state.homeVisitReceived[weekKey] ??
    {};

  const rows = members.map((m) => {
    const meta = state.memberMeta[m.id];
    const maDinhDanh = resolveRealMaDinhDanh(workspace.id, m.fullName, meta?.memberCode);
    const mask = records[m.id] ?? 0;
    const didGo = isAttending(mask, 4);
    const wasReceived = Boolean(receivedMap[m.id]);
    const effHome = getEffectiveHomeVisit(didGo, wasReceived);

    return {
      maDinhDanh: maDinhDanh ?? '',
      memberCode: maDinhDanh ?? '',
      fullName: m.fullName,
      cn: isAttending(mask, 1) ? 1 : '',
      pa: isAttending(mask, 2) ? 1 : '',
      diTg: effHome === 'go' ? 1 : '',
      duocTg: effHome === 'received' ? 1 : '',
      tn: isAttending(mask, 8) ? 1 : '',
      bc: isAttending(mask, 16) ? 1 : '',
      ntt: isAttending(mask, 32) ? 1 : '',
      ncss: isAttending(mask, 64) ? 1 : '',
    };
  });

  return postToAppsScript<SheetSyncReport>(config.webAppUrl, {
    action: 'syncWeek',
    secret: config.secret.trim(),
    weekKey: week.weekKey,
    weekLabel: week.label,
    dateRange,
    startCol: cachedStartCol,
    meetingOffset,
    includeNcss: true,
    rows,
  });
}

// ============================================================================
// Debounced cell-upsert queue ("chạm đâu ghi đó", batches taps within 1.2s)
// ============================================================================

interface WorkspaceQueue {
  cellsByKey: Map<string, SheetCellUpsert>;
  timer: ReturnType<typeof setTimeout> | null;
  status: SheetQueueStatus;
}

const queues = new Map<string, WorkspaceQueue>();
const statusListeners = new Map<string, Set<(status: SheetQueueStatus) => void>>();

function getOrCreateQueue(workspaceId: string): WorkspaceQueue {
  let q = queues.get(workspaceId);
  if (!q) {
    q = {
      cellsByKey: new Map(),
      timer: null,
      status: { pendingCount: 0, flushing: false },
    };
    queues.set(workspaceId, q);
  }
  return q;
}

function emitQueueStatus(workspaceId: string) {
  const q = queues.get(workspaceId);
  if (!q) return;
  const snapshot: SheetQueueStatus = { ...q.status };
  statusListeners.get(workspaceId)?.forEach((fn) => fn(snapshot));
}

export function subscribeSheetQueueStatus(
  workspaceId: string,
  listener: (status: SheetQueueStatus) => void
): () => void {
  let set = statusListeners.get(workspaceId);
  if (!set) {
    set = new Set();
    statusListeners.set(workspaceId, set);
  }
  set.add(listener);
  const q = queues.get(workspaceId);
  if (q) listener({ ...q.status });
  return () => {
    set?.delete(listener);
  };
}

function buildCellDedupKey(cell: SheetCellUpsert): string {
  return [
    cell.sheet,
    cell.a1 ?? '',
    cell.row ?? '',
    cell.col ?? '',
    cell.colLetter ?? '',
    cell.maDinhDanh ?? '',
    cell.memberCode ?? '',
    cell.fullName ?? '',
    cell.weekLabel ?? '',
    cell.meetingOffset ?? '',
  ].join('|');
}

export async function flushSheetUpsertQueue(workspaceId: string): Promise<SheetSyncReport | null> {
  const q = queues.get(workspaceId);
  if (!q || q.cellsByKey.size === 0) return null;

  if (q.timer) {
    clearTimeout(q.timer);
    q.timer = null;
  }

  const config = loadSheetSyncConfig(workspaceId);
  if (!config.webAppUrl.trim() || !config.secret.trim()) {
    q.cellsByKey.clear();
    q.status = { pendingCount: 0, flushing: false };
    emitQueueStatus(workspaceId);
    return null;
  }

  const batch = Array.from(q.cellsByKey.values());
  q.cellsByKey.clear();
  q.status = { ...q.status, pendingCount: 0, flushing: true, lastError: undefined };
  emitQueueStatus(workspaceId);

  const res = await upsertSheetCells(config, batch);
  const now = new Date().toISOString();

  saveSheetSyncConfig(workspaceId, {
    ...config,
    lastSyncAt: now,
    lastSyncStatus: res.ok ? 'ok' : 'error',
    lastSyncMessage: res.ok ? (res.message || `Đã ghi ${batch.length} ô lên Sheet`) : (res.error || 'Lỗi ghi ô'),
    lastReport: res,
  });

  q.status = {
    pendingCount: q.cellsByKey.size,
    flushing: false,
    lastMessage: res.ok ? (res.message || `Đã ghi ${batch.length} ô`) : undefined,
    lastError: res.ok ? undefined : (res.error || 'Lỗi ghi ô'),
    lastSyncedAt: res.ok ? now : q.status.lastSyncedAt,
  };
  emitQueueStatus(workspaceId);

  return res;
}

/**
 * Enqueues one or more cell updates to be flushed via `action: "upsertCells"` after a short debounce (1.2s).
 * No-ops silently if the workspace has not configured a Sheet Web App URL + secret or disabled `autoSyncOnSave`.
 */
export function enqueueSheetCellUpserts(workspaceId: string, cells: SheetCellUpsert[]): void {
  if (!workspaceId || cells.length === 0) return;
  const config = loadSheetSyncConfig(workspaceId);
  if (!config.webAppUrl.trim() || !config.secret.trim() || !config.autoSyncOnSave) {
    return;
  }

  const q = getOrCreateQueue(workspaceId);
  for (const cell of cells) {
    q.cellsByKey.set(buildCellDedupKey(cell), cell);
  }
  q.status = { ...q.status, pendingCount: q.cellsByKey.size };
  emitQueueStatus(workspaceId);

  if (q.timer) {
    clearTimeout(q.timer);
  }
  q.timer = setTimeout(() => {
    void flushSheetUpsertQueue(workspaceId);
  }, QUEUE_DEBOUNCE_MS);
}
