/**
 * DA02 2027 Data Schema — modeled directly from DA02_PN16_TAN_PHU_2027.xlsx (V1.33).
 * Supports multi-workspace (PN16 Tân Phú, PN02 Phú Thạnh, PN03 Tân Vĩnh Lộc, and dynamic custom workspaces).
 */

export type Da02AgeGroup =
  | 'Ấu nhi'
  | 'Thiếu nhi'
  | 'Thiếu niên'
  | 'Thanh niên'
  | 'Tráng niên'
  | 'Trung niên'
  | 'Lão niên';

export type Da02HomeCareStatus = 'ĐI TƯ GIA' | 'CHƯA TƯ GIA' | 'STOP' | 'PN KHÁC';

export type Da02MemberStatus =
  | 'Đang ở DS chính'
  | 'Đang ở DS phụ'
  | 'Chuyển đi'
  | 'Ngưng sinh hoạt'
  | 'Qua đời'
  | 'Không sử dụng';

export type Da02MovementType =
  | 'baptism_in'     // Báp-têm vào DS (+1)
  | 'external_in'    // Ngoài HT / chuyển HT đến (+1)
  | 'transfer_in'    // Chuyển PN đến (+1)
  | 'deceased'       // Qua đời (-1)
  | 'left_church'    // Rời HT / chuyển HT đi (-1)
  | 'transfer_out';  // Chuyển PN đi (-1)

export const DA02_MOVEMENT_LABELS: Record<Da02MovementType, { label: string; delta: 1 | -1; color: string }> = {
  baptism_in: { label: 'Báp-têm vào DS', delta: 1, color: 'text-emerald-700 bg-emerald-50 border-emerald-200 dark:bg-emerald-950/40 dark:text-emerald-300 dark:border-emerald-800' },
  external_in: { label: 'Ngoài HT / chuyển HT đến', delta: 1, color: 'text-blue-700 bg-blue-50 border-blue-200 dark:bg-blue-950/40 dark:text-blue-300 dark:border-blue-800' },
  transfer_in: { label: 'Chuyển PN đến', delta: 1, color: 'text-indigo-700 bg-indigo-50 border-indigo-200 dark:bg-indigo-950/40 dark:text-indigo-300 dark:border-indigo-800' },
  deceased: { label: 'Qua đời', delta: -1, color: 'text-slate-700 bg-slate-100 border-slate-300 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700' },
  left_church: { label: 'Rời HT / chuyển HT đi', delta: -1, color: 'text-amber-700 bg-amber-50 border-amber-200 dark:bg-amber-950/40 dark:text-amber-300 dark:border-amber-800' },
  transfer_out: { label: 'Chuyển PN đi', delta: -1, color: 'text-rose-700 bg-rose-50 border-rose-200 dark:bg-rose-950/40 dark:text-rose-300 dark:border-rose-800' },
};

export interface Da02WorkspaceMeta {
  id: string;           // e.g. 'tan-phu', 'pn-2', 'pn-3', or custom slug
  slug: string;         // URL ?ws= slug, e.g. 'PNTanPhu', 'PNPhuThanh', 'PNTanVinhLoc'
  code: string;         // e.g. 'PN16', 'PN02', 'PN03'
  name: string;         // e.g. 'PN16 – Tân Phú'
  shortName: string;    // e.g. 'Tân Phú'
  badgeText: string;    // e.g. 'TP', 'PT', 'TVL'
  idPrefix: string;     // e.g. 'PNP', 'PNPT', 'PNTVL'
  region: string;       // e.g. 'TÂY'
  isCustom?: boolean;
}

export const DEFAULT_DA02_WORKSPACES: Da02WorkspaceMeta[] = [
  {
    id: 'tan-phu',
    slug: 'PNTanPhu',
    code: 'PN16',
    name: 'PN16 – Tân Phú',
    shortName: 'Tân Phú',
    badgeText: 'TP',
    idPrefix: 'PNP',
    region: 'TÂY',
  },
  {
    id: 'pn-2',
    slug: 'PNPhuThanh',
    code: 'PN02',
    name: 'PN02 – Phú Thạnh',
    shortName: 'Phú Thạnh',
    badgeText: 'PT',
    idPrefix: 'PNPT',
    region: 'TÂY',
  },
  {
    id: 'pn-3',
    slug: 'PNTanVinhLoc',
    code: 'PN03',
    name: 'PN03 – Tân Vĩnh Lộc',
    shortName: 'Tân Vĩnh Lộc',
    badgeText: 'TVL',
    idPrefix: 'PNTVL',
    region: 'TÂY',
  },
];

export interface Da02SmallGroupDef {
  index: number;
  name: string;
  leader: string;
}

export interface Da02RosterMovement {
  id: string;
  eventCode: string;           // e.g. 'BD-2027-001', 'BT-2027-001', 'CPN-2027-001'
  workspaceId: string;
  memberId?: string;
  memberCode: string;          // e.g. 'PNP-0001'
  memberName: string;
  effectiveDate: string;       // YYYY-MM-DD
  type: Da02MovementType;
  status: 'pending' | 'approved' | 'rejected';
  fromWorkspaceId?: string;
  fromWorkspaceName?: string;
  toWorkspaceId?: string;
  toWorkspaceName?: string;
  verificationCode?: string;
  churchEventCode?: string;
  note?: string;
  linkedTransferId?: string;   // mirrors the paired record in target workspace
  createdBy?: string;
  createdAt: string;
  approvedAt?: string;
}

export type Da02EventPriority = 'Cao' | 'Trung bình' | 'Thấp';
export type Da02EventStatus = 'Dự kiến' | 'Đang chuẩn bị' | 'Xác nhận' | 'Hoãn' | 'Hủy' | 'Hoàn thành';

export interface Da02EventItem {
  id: string;
  workspaceId: string;
  organizer: string;
  startDate: string;           // YYYY-MM-DD
  endDate: string;             // YYYY-MM-DD
  weekKey: string;             // e.g. '2027-01-W1'
  eventType: string;           // e.g. 'Hội nghị', 'Phúc Âm', 'Thăm viếng', 'Sinh hoạt'
  title: string;
  location: string;
  owner: string;
  priority: Da02EventPriority;
  status: Da02EventStatus;
  prepTask?: string;
  prepDueDate?: string;
  note?: string;
  createdAt: string;
}

export interface Da02MemberMeta {
  memberCode: string;          // e.g. 'PNP-0001'
  gender?: 'Nam' | 'Nữ';
  birthYear?: number;
  address?: string;
  isStudent?: boolean;
  baptismYear?: number;
  smallGroupName?: string;     // e.g. '1. Nhà bác Định'
  familyCode?: string;
  isHeadOfHousehold?: boolean;
  homeCareStatus?: Da02HomeCareStatus | string; // 'ĐI TƯ GIA' | 'CHƯA TƯ GIA' | 'STOP' | 'PN KHÁC' | caregiver name
  status?: Da02MemberStatus;
}

export interface Da02WorkspaceState {
  workspaceId: string;
  baselineYear: number;        // e.g. 2027
  baselineDate: string;        // '2026-12-31'
  baselineOfficialCount: number | null; // Mốc chuẩn 31/12/2026 do Admin nhập
  nextCodeSeq: number;         // Auto-increment sequence for PNP-xxxx
  smallGroups: Da02SmallGroupDef[];
  memberMeta: Record<string, Da02MemberMeta>; // keyed by Member.id
  movements: Da02RosterMovement[];
  events: Da02EventItem[];
  /** Confirmed regular meeting (Nhóm TX) months, keyed by "YYYY-MM" */
  confirmedNtxMonths: Record<string, boolean>;
  /** Tracks "Được tư gia" (ĐƯỢC TG) per weekKey -> memberId -> boolean */
  homeVisitReceived: Record<string, Record<string, boolean>>;
  updatedAt: string;
}

export function getAgeGroup2027(birthYear?: number, refYear = 2027): Da02AgeGroup | '' {
  if (!birthYear || birthYear < 1900 || birthYear > refYear) return '';
  const age = refYear - birthYear;
  if (age <= 5) return 'Ấu nhi';
  if (age <= 10) return 'Thiếu nhi';
  if (age <= 17) return 'Thiếu niên';
  if (age <= 35) return 'Thanh niên';
  if (age <= 50) return 'Tráng niên';
  if (age <= 65) return 'Trung niên';
  return 'Lão niên';
}

export function formatDa02MemberCode(prefix: string, seq: number): string {
  const cleanPrefix = (prefix || 'PNP').toUpperCase().replace(/[^A-Z0-9]/g, '');
  return `${cleanPrefix}-${String(Math.max(1, seq)).padStart(4, '0')}`;
}

/**
 * Resolves a member's displayable Mã định danh (e.g. `PNP-0001`).
 * Priority:
 *  1. `meta?.memberCode` (local DA02 metadata)
 *  2. `[PNP-0001]` tag persisted in Firestore `member.note` (works across all devices)
 *  3. Decoding `sheet_<prefix>_<num>` from `member.id`
 */
export function getDisplayMemberCode(
  memberId: string,
  meta?: Da02MemberMeta,
  note?: string
): string {
  const direct = (meta?.memberCode || '').trim();
  if (direct) return direct;
  if (note) {
    const tag = note.match(/\[([A-Z]{2,8}-\d{3,6})\]/i);
    if (tag) return tag[1].toUpperCase();
  }
  const m = String(memberId || '').match(/^sheet_([a-z0-9]+)_(\d+)$/i);
  if (m) {
    return `${m[1].toUpperCase()}-${m[2]}`;
  }
  return '';
}

/**
 * Strips the persisted `[PNP-0001]` sync tag from `member.note` for clean display
 * (since the ID code is already shown as its own monospace badge).
 */
export function stripMemberCodeTag(note?: string): string {
  if (!note) return '';
  return note
    .replace(/\s*·?\s*\[[A-Z]{2,8}-\d{3,6}\]\s*·?\s*/gi, ' · ')
    .replace(/^\s*·\s*|\s*·\s*$/g, '')
    .trim();
}
