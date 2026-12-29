/**
 * DA02 2027 Local/Workspace Store (supports dynamic workspaces, auto-increment ID codes,
 * small group definitions, cross-workspace transfers, events 2027, and NTX confirmations).
 * Designed to persist immediately in localStorage and stay synced with the active workspace.
 */

import {
  DA02_MOVEMENT_LABELS,
  Da02EventItem,
  Da02MemberMeta,
  Da02RosterMovement,
  Da02SmallGroupDef,
  Da02WorkspaceMeta,
  Da02WorkspaceState,
  DEFAULT_DA02_WORKSPACES,
  formatDa02MemberCode,
} from '../types/da02';
import { getDa02WeekByDate } from '../utils/calendar2027';

const CUSTOM_WORKSPACES_KEY = 'da02_2027_custom_workspaces_v1';
const STATE_KEY_PREFIX = 'da02_2027_state_v1_';

export const DEFAULT_TAN_PHU_SMALL_GROUPS: Da02SmallGroupDef[] = [
  { index: 1, name: 'Nhà bác Định', leader: 'Bác Định' },
  { index: 2, name: 'Nhà anh Nguyên', leader: 'Anh Nguyên' },
  { index: 3, name: 'Nhà bác Rin', leader: 'Bác Rin' },
];

export function loadAllDa02Workspaces(): Da02WorkspaceMeta[] {
  try {
    const raw = localStorage.getItem(CUSTOM_WORKSPACES_KEY);
    const custom: Da02WorkspaceMeta[] = raw ? JSON.parse(raw) : [];
    const ids = new Set(DEFAULT_DA02_WORKSPACES.map((w) => w.id));
    return [...DEFAULT_DA02_WORKSPACES, ...custom.filter((w) => w && w.id && !ids.has(w.id))];
  } catch {
    return [...DEFAULT_DA02_WORKSPACES];
  }
}

export function addCustomDa02Workspace(input: {
  code: string;
  shortName: string;
  idPrefix: string;
  region?: string;
}): Da02WorkspaceMeta {
  const cleanCode = input.code.trim().toUpperCase() || 'PN99';
  const cleanShort = input.shortName.trim() || 'Phòng nhóm mới';
  const cleanPrefix = (input.idPrefix || cleanCode).trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  const slugBase = cleanShort
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^a-zA-Z0-9]+/g, '');
  const slug = `PN${slugBase || cleanCode}`;
  const id = `custom-${slug.toLowerCase()}-${Date.now().toString(36)}`;
  const badgeText = cleanShort
    .split(/\s+/)
    .map((p) => p[0])
    .join('')
    .toUpperCase()
    .slice(0, 3) || 'PN';

  const meta: Da02WorkspaceMeta = {
    id,
    slug,
    code: cleanCode,
    name: `${cleanCode} – ${cleanShort}`,
    shortName: cleanShort,
    badgeText,
    idPrefix: cleanPrefix || 'PNX',
    region: (input.region || 'TÂY').trim().toUpperCase(),
    isCustom: true,
  };

  try {
    const raw = localStorage.getItem(CUSTOM_WORKSPACES_KEY);
    const custom: Da02WorkspaceMeta[] = raw ? JSON.parse(raw) : [];
    localStorage.setItem(CUSTOM_WORKSPACES_KEY, JSON.stringify([...custom, meta]));
  } catch {
    // ignore storage errors
  }

  return meta;
}

export function findDa02Workspace(idOrSlug: string | null | undefined): Da02WorkspaceMeta {
  const all = loadAllDa02Workspaces();
  if (!idOrSlug) return all[0];
  const norm = idOrSlug.trim().toLowerCase();
  return (
    all.find(
      (w) =>
        w.id.toLowerCase() === norm ||
        w.slug.toLowerCase() === norm ||
        w.code.toLowerCase() === norm
    ) ?? all[0]
  );
}

export function createDefaultDa02State(workspaceId: string): Da02WorkspaceState {
  const isTanPhu = workspaceId === 'tan-phu';
  return {
    workspaceId,
    baselineYear: 2027,
    baselineDate: '2026-12-31',
    baselineOfficialCount: isTanPhu ? 193 : null,
    nextCodeSeq: isTanPhu ? 194 : 1,
    smallGroups: isTanPhu ? [...DEFAULT_TAN_PHU_SMALL_GROUPS] : [],
    memberMeta: {},
    movements: [],
    events: [],
    confirmedNtxMonths: {},
    homeVisitReceived: {},
    updatedAt: new Date().toISOString(),
  };
}

export function loadDa02State(workspaceId: string): Da02WorkspaceState {
  try {
    const raw = localStorage.getItem(`${STATE_KEY_PREFIX}${workspaceId}`);
    if (!raw) return createDefaultDa02State(workspaceId);
    const parsed = JSON.parse(raw) as Partial<Da02WorkspaceState>;
    return {
      ...createDefaultDa02State(workspaceId),
      ...parsed,
      workspaceId,
      smallGroups: Array.isArray(parsed.smallGroups) ? parsed.smallGroups : [],
      memberMeta: parsed.memberMeta && typeof parsed.memberMeta === 'object' ? parsed.memberMeta : {},
      movements: Array.isArray(parsed.movements) ? parsed.movements : [],
      events: Array.isArray(parsed.events) ? parsed.events : [],
      confirmedNtxMonths:
        parsed.confirmedNtxMonths && typeof parsed.confirmedNtxMonths === 'object'
          ? parsed.confirmedNtxMonths
          : {},
      homeVisitReceived:
        parsed.homeVisitReceived && typeof parsed.homeVisitReceived === 'object'
          ? parsed.homeVisitReceived
          : {},
    };
  } catch {
    return createDefaultDa02State(workspaceId);
  }
}

export function saveDa02State(state: Da02WorkspaceState): Da02WorkspaceState {
  const next: Da02WorkspaceState = {
    ...state,
    updatedAt: new Date().toISOString(),
  };
  try {
    localStorage.setItem(`${STATE_KEY_PREFIX}${state.workspaceId}`, JSON.stringify(next));
  } catch {
    // ignore quota errors
  }
  return next;
}

export function getOrAssignMemberCode(
  state: Da02WorkspaceState,
  memberId: string,
  idPrefix: string
): { code: string; state: Da02WorkspaceState } {
  const existing = state.memberMeta[memberId]?.memberCode;
  if (existing) return { code: existing, state };

  const code = formatDa02MemberCode(idPrefix, state.nextCodeSeq);
  const nextState: Da02WorkspaceState = {
    ...state,
    nextCodeSeq: state.nextCodeSeq + 1,
    memberMeta: {
      ...state.memberMeta,
      [memberId]: {
        ...(state.memberMeta[memberId] ?? {}),
        memberCode: code,
      },
    },
  };
  return { code, state: nextState };
}

export function approveDa02MovementWithCrossWorkspaceMirror(
  workspaceId: string,
  movementId: string
): { updatedSource: Da02WorkspaceState; mirroredTo?: string } {
  const source = loadDa02State(workspaceId);
  const idx = source.movements.findIndex((m) => m.id === movementId);
  if (idx === -1) return { updatedSource: source };

  const mv = source.movements[idx];
  const approvedAt = new Date().toISOString();
  const updatedMv: Da02RosterMovement = {
    ...mv,
    status: 'approved',
    approvedAt,
  };

  const nextMovements = [...source.movements];
  nextMovements[idx] = updatedMv;
  const updatedSource = saveDa02State({
    ...source,
    movements: nextMovements,
  });

  // Cross-workspace transfer mirroring (Chuyển PN đi -> auto create Chuyển PN đến in target WS)
  if (mv.type === 'transfer_out' && mv.toWorkspaceId && mv.toWorkspaceId !== workspaceId) {
    const target = loadDa02State(mv.toWorkspaceId);
    const alreadyExists = target.movements.some((t) => t.linkedTransferId === mv.id);
    if (!alreadyExists) {
      const fromMeta = findDa02Workspace(workspaceId);
      const toMeta = findDa02Workspace(mv.toWorkspaceId);
      const newCode = formatDa02MemberCode(toMeta.idPrefix, target.nextCodeSeq);
      const mirrorMv: Da02RosterMovement = {
        id: `cpn_in_${Date.now().toString(36)}`,
        eventCode: `CPN-${new Date().getFullYear()}-${String(target.movements.length + 1).padStart(3, '0')}`,
        workspaceId: target.workspaceId,
        memberCode: newCode,
        memberName: mv.memberName,
        effectiveDate: mv.effectiveDate,
        type: 'transfer_in',
        status: 'approved',
        fromWorkspaceId: fromMeta.id,
        fromWorkspaceName: fromMeta.name,
        toWorkspaceId: toMeta.id,
        toWorkspaceName: toMeta.name,
        note: `Tự động đồng bộ từ ${fromMeta.name} (${mv.memberCode})${mv.note ? ` · ${mv.note}` : ''}`,
        linkedTransferId: mv.id,
        createdAt: approvedAt,
        approvedAt,
      };
      saveDa02State({
        ...target,
        nextCodeSeq: target.nextCodeSeq + 1,
        movements: [mirrorMv, ...target.movements],
      });
      return { updatedSource, mirroredTo: toMeta.name };
    }
  }

  return { updatedSource };
}

export function computeMovementSummaryForMonth(movements: Da02RosterMovement[], monthKey: string) {
  const inMonth = movements.filter(
    (m) => m.effectiveDate && m.effectiveDate.startsWith(monthKey)
  );
  const approved = inMonth.filter((m) => m.status === 'approved');
  const pending = inMonth.filter((m) => m.status === 'pending');

  const count = (t: Da02RosterMovement['type']) => approved.filter((m) => m.type === t).length;
  const baptismIn = count('baptism_in');
  const externalIn = count('external_in');
  const transferIn = count('transfer_in');
  const deceased = count('deceased');
  const leftChurch = count('left_church');
  const transferOut = count('transfer_out');
  const totalIn = baptismIn + externalIn + transferIn;
  const totalOut = deceased + leftChurch + transferOut;

  return {
    baptismIn,
    externalIn,
    transferIn,
    deceased,
    leftChurch,
    transferOut,
    totalIn,
    totalOut,
    netDelta: approved.reduce((sum, m) => sum + (DA02_MOVEMENT_LABELS[m.type]?.delta ?? 0), 0),
    pendingCount: pending.length,
    approvedCount: approved.length,
  };
}

export function buildDa02EventItem(
  workspaceId: string,
  input: Omit<Da02EventItem, 'id' | 'workspaceId' | 'weekKey' | 'createdAt'>
): Da02EventItem {
  const week = getDa02WeekByDate(input.startDate, 2027);
  return {
    ...input,
    id: `ev_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
    workspaceId,
    weekKey: week?.weekKey ?? '',
    createdAt: new Date().toISOString(),
  };
}
