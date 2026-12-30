import React, { useMemo, useRef, useState } from 'react';
import {
  X,
  Calendar,
  ArrowLeftRight,
  BarChart3,
  FileSpreadsheet,
  Upload,
  Download,
  CheckCircle2,
  Plus,
  Building2,
  Users,
  AlertCircle,
  Clock,
  Sparkles,
  RefreshCw,
  Link2,
  ShieldCheck,
} from 'lucide-react';
import { AttendanceWeekDoc, Member, MemberCategory, getChurchReportMembers, getMemberKind, isAttending } from '../types';
import {
  DA02_MOVEMENT_LABELS,
  Da02EventPriority,
  Da02EventStatus,
  Da02MovementType,
  Da02RosterMovement,
  Da02WorkspaceMeta,
  Da02WorkspaceState,
  formatDa02MemberCode,
  getAgeGroup2027,
  getDisplayMemberCode,
} from '../types/da02';
import { getDa02CalendarWeeks } from '../utils/calendar2027';
import { buildDa02MonthlyRows, buildDa02WeeklyRows, getEffectiveHomeVisit } from '../utils/da02Attendance';
import {
  addCustomDa02Workspace,
  approveDa02MovementWithCrossWorkspaceMirror,
  buildDa02EventItem,
  computeMovementSummaryForMonth,
  saveDa02State,
} from '../services/da02Store';
import { exportDa02Workbook2027, importDa02Workbook2027 } from '../utils/da02Excel';
import {
  SheetQueueStatus,
  SheetSyncConfig,
  UNLOCKED_SHEET_MAP,
  buildAttendanceCellUpserts,
  enqueueSheetCellUpserts,
  loadSheetSyncConfig,
  pingSheetSync,
  pullMembersFromSheet,
  resolveDa02WeekForKey,
  saveSheetSyncConfig,
  subscribeSheetQueueStatus,
  syncWeekToSheet,
} from '../services/sheetSyncService';

export type Da02HubTab = 'calendar' | 'movements' | 'stats' | 'reports' | 'groups' | 'sheet_sync' | 'workspaces';

interface Da02HubModalProps {
  isOpen: boolean;
  initialTab?: Da02HubTab;
  onClose: () => void;
  workspace: Da02WorkspaceMeta;
  allWorkspaces: Da02WorkspaceMeta[];
  onWorkspacesChange: (list: Da02WorkspaceMeta[]) => void;
  da02State: Da02WorkspaceState;
  onDa02StateChange: (next: Da02WorkspaceState) => void;
  members: Member[];
  attendance: Record<string, AttendanceWeekDoc>;
  currentWeekKey?: string;
  isAdmin: boolean;
  onImportMembers?: (members: Member[]) => void;
  onPullMembersFromSheet?: (
    members: Member[],
    options?: { replace?: boolean }
  ) => Promise<{ saved: number; deactivated: number; deleted?: number }>;
}

const HUB_TABS: { id: Da02HubTab; label: string; icon: React.ComponentType<{ className?: string }> }[] = [
  { id: 'calendar', label: 'Tư gia & 52 tuần', icon: Calendar },
  { id: 'groups', label: 'Mã & Tổ nhỏ', icon: Users },
  { id: 'movements', label: 'Biến động & Chuyển PN', icon: ArrowLeftRight },
  { id: 'stats', label: 'Thống kê 2027', icon: BarChart3 },
  { id: 'reports', label: 'Tổng tháng & Sự kiện', icon: FileSpreadsheet },
  { id: 'sheet_sync', label: 'Đồng bộ Sheet', icon: RefreshCw },
  { id: 'workspaces', label: 'Đa phòng nhóm', icon: Building2 },
];

export const Da02HubModal: React.FC<Da02HubModalProps> = ({
  isOpen,
  initialTab = 'stats',
  onClose,
  workspace,
  allWorkspaces,
  onWorkspacesChange,
  da02State,
  onDa02StateChange,
  members,
  attendance,
  currentWeekKey,
  isAdmin,
  onImportMembers,
  onPullMembersFromSheet,
}) => {
  const [activeTab, setActiveTab] = useState<Da02HubTab>(initialTab);
  const [selectedMonth, setSelectedMonth] = useState<number>(1);
  const [selectedWeekKey, setSelectedWeekKey] = useState<string>(() => {
    const resolved = currentWeekKey ? resolveDa02WeekForKey(currentWeekKey) : null;
    return resolved?.weekKey ?? '2027-01-W1';
  });
  const [toast, setToast] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const fileRef = useRef<HTMLInputElement>(null);

  // Small group form
  const [newGroupName, setNewGroupName] = useState('');
  const [newGroupLeader, setNewGroupLeader] = useState('');

  // Movement form
  const [mvMemberId, setMvMemberId] = useState('');
  const [mvCustomName, setMvCustomName] = useState('');
  const [mvType, setMvType] = useState<Da02MovementType>('transfer_out');
  const [mvDate, setMvDate] = useState('2027-01-01');
  const [mvToWs, setMvToWs] = useState(() => allWorkspaces.find((w) => w.id !== workspace.id)?.id ?? '');
  const [mvNote, setMvNote] = useState('');

  // Event form
  const [evTitle, setEvTitle] = useState('');
  const [evType, setEvType] = useState('Sinh hoạt');
  const [evStart, setEvStart] = useState('2027-01-10');
  const [evEnd, setEvEnd] = useState('2027-01-10');
  const [evLoc, setEvLoc] = useState('');
  const [evOwner, setEvOwner] = useState('');
  const [evPriority, setEvPriority] = useState<Da02EventPriority>('Trung bình');
  const [evStatus, setEvStatus] = useState<Da02EventStatus>('Dự kiến');

  // New workspace form
  const [wsCode, setWsCode] = useState('');
  const [wsName, setWsName] = useState('');
  const [wsPrefix, setWsPrefix] = useState('');
  const [wsRegion, setWsRegion] = useState('TÂY');

  // Baseline edit
  const [baselineInput, setBaselineInput] = useState(
    da02State.baselineOfficialCount !== null ? String(da02State.baselineOfficialCount) : ''
  );

  const [syncConfig, setSyncConfig] = useState<SheetSyncConfig>(() =>
    loadSheetSyncConfig(workspace.id)
  );
  const [syncBusy, setSyncBusy] = useState(false);
  const [queueStatus, setQueueStatus] = useState<SheetQueueStatus>({ pendingCount: 0, flushing: false });

  React.useEffect(() => {
    setSyncConfig(loadSheetSyncConfig(workspace.id));
    return subscribeSheetQueueStatus(workspace.id, (status) => {
      setQueueStatus(status);
      if (status.lastSyncedAt || status.lastError) {
        setSyncConfig(loadSheetSyncConfig(workspace.id));
      }
    });
  }, [workspace.id]);

  React.useEffect(() => {
    if (currentWeekKey) {
      const resolved = resolveDa02WeekForKey(currentWeekKey);
      if (resolved) setSelectedWeekKey(resolved.weekKey);
    }
  }, [currentWeekKey]);

  React.useEffect(() => {
    if (isOpen) setActiveTab(initialTab);
  }, [isOpen, initialTab]);

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast(null), 3500);
  };

  const updateSyncConfig = (patch: Partial<SheetSyncConfig>) => {
    const next = saveSheetSyncConfig(workspace.id, { ...syncConfig, ...patch });
    setSyncConfig(next);
    return next;
  };

  const handleTestSheetSync = async () => {
    setSyncBusy(true);
    try {
      const res = await pingSheetSync(syncConfig, workspace);
      const now = new Date().toISOString();
      updateSyncConfig({
        lastSyncAt: now,
        lastSyncStatus: res.ok ? 'ok' : 'error',
        lastSyncMessage: res.ok ? (res.message || 'Kết nối thành công') : (res.error || 'Lỗi kết nối'),
        lastReport: res,
      });
      showToast(res.ok ? (res.message || 'Kết nối Google Sheet thành công!') : `Lỗi: ${res.error}`);
    } finally {
      setSyncBusy(false);
    }
  };

  const mapSheetAgeToCategory = (ageGroup?: string, note?: string): MemberCategory => {
    const ag = (ageGroup || '').trim().toLowerCase();
    const nt = (note || '').trim().toLowerCase();
    if (ag.includes('sv') || nt.includes('sinh viên') || nt.includes('sinh vien')) return 'SV1';
    if (ag.includes('th.niên') || ag.includes('thiếu niên') || ag.includes('thieu nien')) return 'Thiếu niên';
    if (ag.includes('trung') || ag.includes('lão') || ag.includes('lao')) return 'Trung lão';
    if (ag.includes('tráng') || ag.includes('trang')) return 'Gia đình trẻ';
    if (ag.includes('thanh')) return 'TN đi làm';
    return 'Mới';
  };

  const normalizeVnKey = (s: string) =>
    s.normalize('NFC').trim().replace(/\s+/g, ' ').toLowerCase();

  const handlePullMembersFromSheet = async (replaceMode = false) => {
    if (replaceMode) {
      const ok = window.confirm(
        'Xóa sạch dữ liệu thành viên cũ/trùng không có Mã định danh trên App và thay thế hoàn toàn bằng danh sách từ tab TẠO MÃ ĐỊNH DANH trên Google Sheet?'
      );
      if (!ok) return;
    }
    setSyncBusy(true);
    try {
      const snap = await pullMembersFromSheet(syncConfig, workspace.id);
      const now = new Date().toISOString();
      if (!snap.ok) {
        updateSyncConfig({
          lastSyncAt: now,
          lastSyncStatus: 'error',
          lastSyncMessage: snap.error || 'Không kéo được danh sách từ Sheet',
        });
        showToast(`Lỗi: ${snap.error || 'Không kéo được danh sách từ Sheet'}`);
        return;
      }

      const pulled = snap.members ?? [];

      // Build existing member lookup by maDinhDanh and unique NFC-normalized fullName
      const existingByCode = new Map<string, Member>();
      const existingByUniqueName = new Map<string, Member>();
      const dupExistingNames = new Set<string>();

      members.forEach((m) => {
        const metaCode = getDisplayMemberCode(m.id, da02State.memberMeta[m.id], m.note)
          .trim()
          .replace(/\s+/g, '')
          .toUpperCase();
        if (metaCode && !existingByCode.has(metaCode)) {
          existingByCode.set(metaCode, m);
        }
        const n = normalizeVnKey(m.fullName);
        if (n) {
          if (existingByUniqueName.has(n) || dupExistingNames.has(n)) {
            existingByUniqueName.delete(n);
            dupExistingNames.add(n);
          } else {
            existingByUniqueName.set(n, m);
          }
        }
      });

      const claimedExistingIds = new Set<string>();
      const seenPulledCodes = new Set<string>();
      const nextMembers: Member[] = [];
      const nextMeta = replaceMode ? {} as typeof da02State.memberMeta : { ...da02State.memberMeta };
      let addedCount = 0;
      let updatedCount = 0;
      let officialCount = 0;
      let secondaryCountPulled = 0;
      let clientDupSkipped = 0;

      for (let i = 0; i < pulled.length; i++) {
        const item = pulled[i];
        const code = (item.maDinhDanh || item.memberCode || '').trim().replace(/\s+/g, '').toUpperCase();
        const fullName = (item.hoTen || item.fullName || '').normalize('NFC').trim();
        if (!code && !fullName) continue;

        if (code) {
          if (seenPulledCodes.has(code)) {
            clientDupSkipped++;
            continue; // Strict deduplication by maDinhDanh
          }
          seenPulledCodes.add(code);
        }

        const nameKey = normalizeVnKey(fullName);
        let matched: Member | undefined;

        if (!replaceMode) {
          if (code && existingByCode.has(code)) {
            matched = existingByCode.get(code);
          } else if (nameKey && existingByUniqueName.has(nameKey)) {
            const candidate = existingByUniqueName.get(nameKey);
            if (candidate && !claimedExistingIds.has(candidate.id)) {
              matched = candidate;
            }
          }
        } else if (code && existingByCode.has(code)) {
          // Even in Replace mode, preserve existing member doc ID if it already matched by exact maDinhDanh (keeps attendance history!)
          matched = existingByCode.get(code);
        }

        const safeCodeSlug = code ? code.toLowerCase().replace(/[^a-z0-9]/g, '_') : `row_${item.sheetRow || item.row || i + 7}`;
        const memberId = matched ? matched.id : `sheet_${safeCodeSlug}`;
        if (matched) {
          claimedExistingIds.add(matched.id);
          updatedCount++;
        } else {
          addedCount++;
        }

        const statusRaw = (item.status || '').trim();
        const statusLower = statusRaw.toLowerCase();
        const isSecondary = statusLower.includes('ds phụ') || statusLower.includes('ds phu');
        const isInactiveStatus =
          statusLower.includes('chuyển đi') ||
          statusLower.includes('chuyen di') ||
          statusLower.includes('ngưng') ||
          statusLower.includes('ngung') ||
          statusLower.includes('qua đời') ||
          statusLower.includes('qua doi') ||
          statusLower.includes('không sử dụng') ||
          statusLower.includes('khong su dung');

        if (!isInactiveStatus) {
          if (isSecondary) secondaryCountPulled++;
          else officialCount++;
        }

        const groupLabel = (item.toNho || item.smallGroupName || '').trim() || matched?.group || 'Chưa phân tổ';
        const baptismYear = (item.baptismYear || '').trim();
        const baptismDate =
          matched?.baptismDate ||
          (/^\d{4}$/.test(baptismYear) ? `${baptismYear}-01-01` : '');
        const birthYearNum = item.birthYear ? Number(String(item.birthYear).trim()) : undefined;
        const genderNorm =
          item.gender?.trim() === 'Nam'
            ? 'Nam'
            : item.gender?.trim() === 'Nữ'
            ? 'Nữ'
            : nextMeta[memberId]?.gender;

        const rawNoteStr = (item.note || '').trim() || matched?.note || '';
        const hasCodeTag = /\[[A-Z]{2,8}-\d{3,6}\]/i.test(rawNoteStr);
        const noteStr = code && !hasCodeTag
          ? rawNoteStr
            ? `[${code}] · ${rawNoteStr}`
            : `[${code}]`
          : rawNoteStr;
        const isDorm = Boolean(
          item.isStudent ||
          noteStr.toLowerCase().includes('nhà sinh viên') ||
          noteStr.toLowerCase().includes('nha sinh vien') ||
          matched?.inStudentDorm
        );

        const memberObj: Member = {
          ...(matched ?? {}),
          id: memberId,
          fullName: fullName || matched?.fullName || code,
          group: groupLabel,
          category: isSecondary
            ? 'Thành viên phụ'
            : matched?.category && matched.category !== 'Thành viên phụ'
            ? matched.category
            : mapSheetAgeToCategory(item.ageGroup, noteStr),
          baptismDate,
          phone: (item.phone || '').trim() || matched?.phone || '',
          note: noteStr,
          isActive: !isInactiveStatus,
          inStudentDorm: isDorm,
          memberKind: isSecondary ? 'secondary' : 'official',
          isStarUnlisted: isSecondary,
          excludeFromChurchReport: isSecondary,
        };
        nextMembers.push(memberObj);

        if (code) {
          const normalizedStatus =
            statusRaw === 'Đang ở DS chính' ||
            statusRaw === 'Đang ở DS phụ' ||
            statusRaw === 'Chuyển đi' ||
            statusRaw === 'Ngưng sinh hoạt' ||
            statusRaw === 'Qua đời' ||
            statusRaw === 'Không sử dụng'
              ? statusRaw
              : isSecondary
              ? 'Đang ở DS phụ'
              : 'Đang ở DS chính';

          nextMeta[memberId] = {
            ...(nextMeta[memberId] ?? { memberCode: code }),
            memberCode: code,
            gender: genderNorm,
            birthYear: birthYearNum && !Number.isNaN(birthYearNum) ? birthYearNum : nextMeta[memberId]?.birthYear,
            address: (item.address || '').trim() || nextMeta[memberId]?.address,
            isStudent: Boolean(item.isStudent),
            smallGroupName: groupLabel,
            familyCode: (item.familyCode || '').trim() || nextMeta[memberId]?.familyCode,
            homeCareStatus: (item.homeCareStatus || '').trim() || nextMeta[memberId]?.homeCareStatus,
            status: normalizedStatus,
          };
        }
      }

      // Sync smallGroups from ĐẶT TÊN TỔ NHỎ if present
      const nextSmallGroups =
        snap.smallGroups && snap.smallGroups.length > 0
          ? snap.smallGroups.map((g) => ({
              index: g.index,
              name: g.name,
              leader: g.leader,
            }))
          : da02State.smallGroups;

      const savedDa02 = saveDa02State({
        ...da02State,
        smallGroups: nextSmallGroups,
        memberMeta: nextMeta,
      });
      onDa02StateChange(savedDa02);

      let deactivatedCount = 0;
      let deletedCount = 0;
      if (onPullMembersFromSheet && nextMembers.length > 0) {
        const res = await onPullMembersFromSheet(nextMembers, { replace: replaceMode });
        deactivatedCount = res.deactivated;
        deletedCount = res.deleted ?? 0;
      }

      const totalDupSkipped = (snap.duplicatesSkipped ?? 0) + clientDupSkipped;
      const sourceLabel = snap.sourceTab || 'TẠO MÃ ĐỊNH DANH';
      const msg = `Đã kéo về ${nextMembers.length} thành viên sạch từ tab "${sourceLabel}" (DS chính: ${officialCount} · DS phụ: ${secondaryCountPulled} · thêm mới ${addedCount}, cập nhật ${updatedCount}${totalDupSkipped > 0 ? `, lọc ${totalDupSkipped} mã trùng` : ''}${deletedCount > 0 ? `, đã xóa sạch ${deletedCount} hồ sơ cũ/trùng` : ''}${deactivatedCount > 0 ? `, tạm ẩn ${deactivatedCount} hồ sơ cũ/trùng` : ''}).`;
      updateSyncConfig({
        lastSyncAt: now,
        lastSyncStatus: 'ok',
        lastSyncMessage: msg,
      });
      showToast(
        deletedCount > 0
          ? `Đã thay thế sạch: ${nextMembers.length} thành viên (xóa ${deletedCount} cũ/trùng)`
          : `Đã kéo về ${nextMembers.length} thành viên từ Sheet (${officialCount} DS chính · ${secondaryCountPulled} DS phụ)`
      );
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : 'Lỗi khi kéo danh sách từ Sheet';
      updateSyncConfig({
        lastSyncAt: new Date().toISOString(),
        lastSyncStatus: 'error',
        lastSyncMessage: errMsg,
      });
      showToast(`Lỗi: ${errMsg}`);
    } finally {
      setSyncBusy(false);
    }
  };

  const handleSyncCurrentWeek = async () => {
    setSyncBusy(true);
    try {
      const res = await syncWeekToSheet({
        config: syncConfig,
        workspace,
        state: da02State,
        members,
        attendance,
        weekKey: selectedWeekKey,
      });
      const now = new Date().toISOString();
      updateSyncConfig({
        lastSyncAt: now,
        lastSyncStatus: res.ok ? 'ok' : 'error',
        lastSyncMessage: res.ok ? (res.message || 'Đồng bộ tuần thành công') : (res.error || 'Lỗi đồng bộ tuần'),
        lastReport: res,
      });
      showToast(res.ok ? (res.message || 'Đã đồng bộ tuần hiện tại thành công!') : `Lỗi: ${res.error}`);
    } finally {
      setSyncBusy(false);
    }
  };

  const weeks2027 = useMemo(() => getDa02CalendarWeeks(2027), []);
  const isSheetInactive = (m: Member) => {
    const st = da02State.memberMeta[m.id]?.status;
    return (
      !m.isActive ||
      st === 'Không sử dụng' ||
      st === 'Chuyển đi' ||
      st === 'Ngưng sinh hoạt' ||
      st === 'Qua đời'
    );
  };

  const officialMembers = useMemo(
    () =>
      getChurchReportMembers(members).filter(
        (m) => !isSheetInactive(m) && da02State.memberMeta[m.id]?.status !== 'Đang ở DS phụ'
      ),
    [members, da02State.memberMeta]
  );
  const secondaryCount = useMemo(
    () =>
      members.filter(
        (m) =>
          !isSheetInactive(m) &&
          (getMemberKind(m) === 'secondary' || da02State.memberMeta[m.id]?.status === 'Đang ở DS phụ')
      ).length,
    [members, da02State.memberMeta]
  );
  const activeTotalCount = officialMembers.length + secondaryCount;

  const weeklyRows = useMemo(
    () =>
      buildDa02WeeklyRows({
        year: 2027,
        members,
        attendance,
        homeVisitReceived: da02State.homeVisitReceived,
      }),
    [members, attendance, da02State.homeVisitReceived]
  );

  const monthlyRows = useMemo(
    () =>
      buildDa02MonthlyRows({
        year: 2027,
        weeklyRows,
        confirmedNtxMonths: da02State.confirmedNtxMonths,
        officialActiveCount: officialMembers.length,
      }),
    [weeklyRows, da02State.confirmedNtxMonths, officialMembers.length]
  );

  if (!isOpen) return null;

  const commitState = (next: Da02WorkspaceState) => {
    const saved = saveDa02State(next);
    onDa02StateChange(saved);
  };

  const selectedMonthKey = `2027-${String(selectedMonth).padStart(2, '0')}`;
  const selectedMonthRow = monthlyRows.find((r) => r.month === selectedMonth);
  const monthMoveSummary = computeMovementSummaryForMonth(da02State.movements, selectedMonthKey);

  const handleToggleHomeReceived = (memberId: string) => {
    const weekMap = { ...(da02State.homeVisitReceived[selectedWeekKey] ?? {}) };
    const nextVal = !weekMap[memberId];
    weekMap[memberId] = nextVal;
    commitState({
      ...da02State,
      homeVisitReceived: {
        ...da02State.homeVisitReceived,
        [selectedWeekKey]: weekMap,
      },
    });
    const member = members.find((m) => m.id === memberId);
    if (member) {
      const cells = buildAttendanceCellUpserts({
        workspaceId: workspace.id,
        weekKey: selectedWeekKey,
        member,
        memberCode: da02State.memberMeta[memberId]?.memberCode,
        homeVisitReceived: nextVal,
      });
      enqueueSheetCellUpserts(workspace.id, cells);
    }
  };

  const handleToggleNtxConfirm = (monthKey: string) => {
    commitState({
      ...da02State,
      confirmedNtxMonths: {
        ...da02State.confirmedNtxMonths,
        [monthKey]: !da02State.confirmedNtxMonths[monthKey],
      },
    });
  };

  const handleAddSmallGroup = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newGroupName.trim()) return;
    const nextIndex = da02State.smallGroups.length + 1;
    const trimmedName = newGroupName.trim();
    const trimmedLeader = newGroupLeader.trim();
    commitState({
      ...da02State,
      smallGroups: [
        ...da02State.smallGroups,
        { index: nextIndex, name: trimmedName, leader: trimmedLeader },
      ],
    });
    if (nextIndex <= 20) {
      const row = nextIndex + 1; // B2:C21
      enqueueSheetCellUpserts(workspace.id, [
        { sheet: 'ĐẶT TÊN TỔ NHỎ', row, col: 2, value: trimmedName },
        { sheet: 'ĐẶT TÊN TỔ NHỎ', row, col: 3, value: trimmedLeader },
      ]);
    }
    setNewGroupName('');
    setNewGroupLeader('');
    showToast(`Đã thêm Tổ nhỏ #${nextIndex}`);
  };

  const handleAddMovement = (e: React.FormEvent) => {
    e.preventDefault();
    const chosen = members.find((m) => m.id === mvMemberId);
    const memberName = chosen?.fullName || mvCustomName.trim();
    if (!memberName) return;
    const targetWs = allWorkspaces.find((w) => w.id === mvToWs);
    const code =
      (chosen && da02State.memberMeta[chosen.id]?.memberCode) ||
      formatDa02MemberCode(workspace.idPrefix, da02State.nextCodeSeq);
    const prefix = mvType === 'baptism_in' ? 'BT' : mvType.startsWith('transfer') ? 'CPN' : 'BD';
    const mv: Da02RosterMovement = {
      id: `mv_${Date.now().toString(36)}`,
      eventCode: `${prefix}-2027-${String(da02State.movements.length + 1).padStart(3, '0')}`,
      workspaceId: workspace.id,
      memberId: chosen?.id,
      memberCode: code,
      memberName,
      effectiveDate: mvDate,
      type: mvType,
      status: 'pending',
      fromWorkspaceId: mvType === 'transfer_out' ? workspace.id : undefined,
      fromWorkspaceName: mvType === 'transfer_out' ? workspace.name : undefined,
      toWorkspaceId: mvType === 'transfer_out' ? targetWs?.id : mvType === 'transfer_in' ? workspace.id : undefined,
      toWorkspaceName: mvType === 'transfer_out' ? targetWs?.name : mvType === 'transfer_in' ? workspace.name : undefined,
      note: mvNote.trim(),
      createdAt: new Date().toISOString(),
    };
    commitState({
      ...da02State,
      nextCodeSeq: chosen ? da02State.nextCodeSeq : da02State.nextCodeSeq + 1,
      movements: [mv, ...da02State.movements],
    });
    setMvMemberId('');
    setMvCustomName('');
    setMvNote('');
    showToast(`Đã tạo khai báo ${mv.eventCode} (chờ Admin duyệt)`);
  };

  const handleApproveMovement = (mvId: string) => {
    const res = approveDa02MovementWithCrossWorkspaceMirror(workspace.id, mvId);
    onDa02StateChange(res.updatedSource);
    showToast(
      res.mirroredTo
        ? `Đã duyệt & tự động ghi nhận chuyển đến ${res.mirroredTo}`
        : 'Đã duyệt biến động hợp lệ'
    );
  };

  const handleAddEvent = (e: React.FormEvent) => {
    e.preventDefault();
    if (!evTitle.trim()) return;
    const item = buildDa02EventItem(workspace.id, {
      organizer: workspace.name,
      startDate: evStart,
      endDate: evEnd || evStart,
      eventType: evType,
      title: evTitle.trim(),
      location: evLoc.trim(),
      owner: evOwner.trim(),
      priority: evPriority,
      status: evStatus,
    });
    commitState({
      ...da02State,
      events: [item, ...da02State.events],
    });
    setEvTitle('');
    setEvLoc('');
    setEvOwner('');
    showToast(`Đã thêm sự kiện (${item.weekKey || '2027'})`);
  };

  const handleCreateWorkspace = (e: React.FormEvent) => {
    e.preventDefault();
    if (!wsName.trim() || !wsCode.trim()) return;
    const created = addCustomDa02Workspace({
      code: wsCode,
      shortName: wsName,
      idPrefix: wsPrefix || wsCode,
      region: wsRegion,
    });
    onWorkspacesChange([...allWorkspaces, created]);
    setWsCode('');
    setWsName('');
    setWsPrefix('');
    showToast(`Đã tạo phòng nhóm ${created.name} (tiền tố ${created.idPrefix}-)`);
  };

  const handleExportExcel = async () => {
    setBusy(true);
    try {
      await exportDa02Workbook2027({
        workspace,
        state: da02State,
        members,
        attendance,
        year: 2027,
      });
      showToast(`Đã xuất file DA02_${workspace.code}_${workspace.slug}_2027.xlsx`);
    } catch (err) {
      showToast(`Lỗi xuất Excel: ${err instanceof Error ? err.message : 'không xác định'}`);
    } finally {
      setBusy(false);
    }
  };

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    try {
      const res = await importDa02Workbook2027(file, workspace);
      commitState({
        ...da02State,
        memberMeta: { ...da02State.memberMeta, ...res.memberMeta },
        smallGroups: res.smallGroups.length > 0 ? res.smallGroups : da02State.smallGroups,
        nextCodeSeq: Math.max(da02State.nextCodeSeq, res.nextCodeSeq),
      });
      if (onImportMembers && res.members.length > 0) {
        onImportMembers(res.members);
      }
      showToast(`Đã nhập ${res.members.length} hồ sơ (${res.officialCount} DS chính, ${res.secondaryCount} DS phụ)`);
    } catch (err) {
      showToast(`Lỗi nhập Excel: ${err instanceof Error ? err.message : 'không xác định'}`);
    } finally {
      setBusy(false);
      if (fileRef.current) fileRef.current.value = '';
    }
  };

  const selectedWeekInfo = weeks2027.find((w) => w.weekKey === selectedWeekKey) ?? weeks2027[0];
  const selectedWeekAttDoc = selectedWeekInfo
    ? attendance[selectedWeekInfo.isoWeekKey] ?? attendance[selectedWeekInfo.weekKey]
    : undefined;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-2 sm:p-4">
      <div className="relative flex flex-col w-full max-w-6xl max-h-[92vh] bg-white dark:bg-slate-900 rounded-xl shadow-2xl border border-slate-200 dark:border-slate-800 overflow-hidden">
        {/* Header */}
        <div className="flex items-center justify-between px-4 sm:px-5 py-3 border-b border-slate-200 dark:border-slate-800 bg-slate-50/80 dark:bg-slate-900">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex items-center justify-center w-8 h-8 rounded-lg bg-blue-600 text-white font-bold text-xs shrink-0">
              {workspace.badgeText}
            </div>
            <div className="min-w-0">
              <h2 className="text-sm sm:text-base font-semibold text-slate-900 dark:text-slate-100 truncate flex items-center gap-2">
                <span>DA02 2027 · {workspace.name}</span>
                <span className="hidden sm:inline-flex items-center gap-1 px-1.5 py-0.5 text-[11px] font-medium rounded-full bg-blue-50 text-blue-700 border border-blue-200 dark:bg-blue-950/60 dark:text-blue-300 dark:border-blue-800">
                  <Sparkles className="w-3 h-3" /> {workspace.idPrefix}-xxxx · KV {workspace.region}
                </span>
              </h2>
              <p className="text-[11px] text-slate-500 dark:text-slate-400 truncate">
                Chuẩn DA02_PN16_TAN_PHU_2027.xlsx · Lịch 52 tuần T2–CN (tháng theo CN)
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleExportExcel}
              disabled={busy}
              className="hidden sm:inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-50"
            >
              <Download className="w-3.5 h-3.5" /> Xuất DA02
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-200/70 dark:hover:bg-slate-800"
              aria-label="Đóng"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* GitHub Underline Tabs */}
        <div className="sticky top-0 z-10 flex items-center gap-1 px-3 sm:px-5 border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-x-auto no-scrollbar">
          {HUB_TABS.map((t) => {
            const Icon = t.icon;
            const active = activeTab === t.id;
            return (
              <button
                key={t.id}
                type="button"
                onClick={() => setActiveTab(t.id)}
                className={`relative flex items-center gap-1.5 px-2.5 py-2.5 text-xs font-medium whitespace-nowrap border-b-2 transition-colors ${
                  active
                    ? 'border-orange-500 text-slate-900 dark:text-slate-100'
                    : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
                }`}
              >
                <Icon className="w-3.5 h-3.5" />
                <span>{t.label}</span>
              </button>
            );
          })}
        </div>

        {toast && (
          <div className="mx-4 mt-3 px-3 py-2 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 dark:bg-emerald-950/60 dark:border-emerald-800 dark:text-emerald-200 text-xs flex items-center gap-2">
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            <span>{toast}</span>
          </div>
        )}

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-4">
          {activeTab === 'calendar' && (
            <div className="space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2 p-3 rounded-lg bg-blue-50/70 dark:bg-blue-950/30 border border-blue-200 dark:border-blue-900">
                <div className="text-xs text-blue-900 dark:text-blue-200">
                  <strong>Quy tắc ưu tiên Tư gia DA02:</strong> Tách riêng <strong>Đi tư gia (ĐI TG)</strong> và <strong>Được tư gia (ĐƯỢC TG)</strong>. Nếu cả 2 cùng được chọn trong tuần, hệ thống tự ưu tiên tính <strong>ĐI TG</strong> (không cộng trùng).
                </div>
                <select
                  value={selectedWeekKey}
                  onChange={(e) => setSelectedWeekKey(e.target.value)}
                  className="px-2.5 py-1.5 text-xs rounded-lg border border-blue-300 dark:border-blue-800 bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100"
                >
                  {weeks2027.map((w) => (
                    <option key={w.weekKey} value={w.weekKey}>
                      {w.weekKey} · {w.shortRange}
                    </option>
                  ))}
                </select>
              </div>

              <div className="border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
                <div className="px-3 py-2 bg-slate-50 dark:bg-slate-800/60 border-b border-slate-200 dark:border-slate-800 text-xs font-semibold flex items-center justify-between">
                  <span>Điểm danh &quot;Được tư gia&quot; — {selectedWeekInfo?.label}</span>
                  <span className="text-slate-500">{officialMembers.length} ACE chính thức</span>
                </div>
                <div className="max-h-96 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
                  {officialMembers.slice(0, 60).map((m) => {
                    const didGo = isAttending(selectedWeekAttDoc?.records[m.id], 4);
                    const wasReceived = Boolean(da02State.homeVisitReceived[selectedWeekKey]?.[m.id]);
                    const eff = getEffectiveHomeVisit(didGo, wasReceived);
                    return (
                      <div key={m.id} className="flex items-center justify-between px-3 py-2 text-xs hover:bg-slate-50 dark:hover:bg-slate-800/40">
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="font-mono text-[11px] text-slate-400">
                            {da02State.memberMeta[m.id]?.memberCode || '—'}
                          </span>
                          <span className="font-medium text-slate-800 dark:text-slate-200 truncate">{m.fullName}</span>
                          {didGo && (
                            <span className="px-1.5 py-0.5 text-[10px] rounded bg-emerald-100 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                              ĐI TG
                            </span>
                          )}
                          {didGo && wasReceived && (
                            <span className="px-1.5 py-0.5 text-[10px] rounded bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
                              Ưu tiên ĐI
                            </span>
                          )}
                        </div>
                        <button
                          type="button"
                          onClick={() => handleToggleHomeReceived(m.id)}
                          className={`px-2 py-1 rounded border text-[11px] font-medium ${
                            wasReceived
                              ? 'bg-indigo-600 text-white border-indigo-600'
                              : 'bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 border-slate-300 dark:border-slate-700'
                          }`}
                        >
                          {eff === 'received' ? '✓ ĐƯỢC TG' : wasReceived ? 'ĐƯỢC TG (bị ưu tiên ĐI)' : 'Đánh dấu ĐƯỢC TG'}
                        </button>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          )}

          {activeTab === 'groups' && (
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              <div className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 space-y-3">
                <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                  ĐẶT TÊN TỔ NHỎ — {workspace.name}
                </h3>
                <form onSubmit={handleAddSmallGroup} className="flex flex-wrap gap-2">
                  <input
                    value={newGroupName}
                    onChange={(e) => setNewGroupName(e.target.value)}
                    placeholder="Tên tổ (VD: Nhà bác Định)"
                    className="flex-1 min-w-[140px] px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                  />
                  <input
                    value={newGroupLeader}
                    onChange={(e) => setNewGroupLeader(e.target.value)}
                    placeholder="Phụ trách"
                    className="w-36 px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                  />
                  <button
                    type="submit"
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium hover:bg-blue-700"
                  >
                    <Plus className="w-3.5 h-3.5" /> Thêm
                  </button>
                </form>
                <div className="divide-y divide-slate-100 dark:divide-slate-800">
                  {da02State.smallGroups.length === 0 ? (
                    <p className="text-xs text-slate-500 py-3">Chưa khai báo tổ nhỏ nào.</p>
                  ) : (
                    da02State.smallGroups.map((g) => (
                      <div key={g.index} className="flex items-center justify-between py-2 text-xs">
                        <span className="font-medium text-slate-800 dark:text-slate-200">
                          {g.index}. {g.name}
                        </span>
                        <span className="text-slate-500">{g.leader || 'Chưa ghi phụ trách'}</span>
                      </div>
                    ))
                  )}
                </div>
              </div>

              <div className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 space-y-2">
                <div className="flex items-center justify-between">
                  <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    Mã định danh tự tăng ({workspace.idPrefix}-xxxx)
                  </h3>
                  <span className="text-[11px] font-mono px-2 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300">
                    Kế tiếp: {formatDa02MemberCode(workspace.idPrefix, da02State.nextCodeSeq)}
                  </span>
                </div>
                <p className="text-[11px] text-slate-500">
                  Ghi chú: Danh sách = Danh sách chính + Danh sách phụ + Báp-têm tháng trước - Rời đi tháng trước.
                </p>
                <div className="max-h-72 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800 text-xs">
                  {members.slice(0, 50).map((m, idx) => {
                    const meta = da02State.memberMeta[m.id];
                    const code = meta?.memberCode || formatDa02MemberCode(workspace.idPrefix, idx + 1);
                    const ageGroup = getAgeGroup2027(meta?.birthYear, 2027);
                    return (
                      <div key={m.id} className="flex items-center justify-between py-1.5 gap-2">
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="font-mono text-[11px] text-blue-600 dark:text-blue-400 shrink-0">{code}</span>
                          <span className="truncate text-slate-800 dark:text-slate-200">{m.fullName}</span>
                        </div>
                        <span className="text-[11px] text-slate-500 shrink-0">
                          {ageGroup || (getMemberKind(m) === 'secondary' ? 'DS phụ' : 'DS chính')}
                        </span>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          )}

          {activeTab === 'movements' && (
            <div className="space-y-4">
              <form onSubmit={handleAddMovement} className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 bg-slate-50/50 dark:bg-slate-800/30 space-y-3">
                <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                  KHAI BÁO BIẾN ĐỘNG &amp; CHUYỂN PHÒNG NHÓM
                </h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">
                  <select
                    value={mvType}
                    onChange={(e) => setMvType(e.target.value as Da02MovementType)}
                    className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                  >
                    {Object.entries(DA02_MOVEMENT_LABELS).map(([k, v]) => (
                      <option key={k} value={k}>
                        {v.label} ({v.delta > 0 ? '+1' : '-1'})
                      </option>
                    ))}
                  </select>
                  <select
                    value={mvMemberId}
                    onChange={(e) => setMvMemberId(e.target.value)}
                    className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                  >
                    <option value="">-- Chọn ACE có sẵn (hoặc nhập tên) --</option>
                    {members.map((m) => (
                      <option key={m.id} value={m.id}>{m.fullName}</option>
                    ))}
                  </select>
                  {!mvMemberId && (
                    <input
                      value={mvCustomName}
                      onChange={(e) => setMvCustomName(e.target.value)}
                      placeholder="Họ và tên (nếu người mới)"
                      className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                    />
                  )}
                  <input
                    type="date"
                    value={mvDate}
                    onChange={(e) => setMvDate(e.target.value)}
                    className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                  />
                  {mvType === 'transfer_out' && (
                    <select
                      value={mvToWs}
                      onChange={(e) => setMvToWs(e.target.value)}
                      className="px-2.5 py-1.5 text-xs rounded-lg border border-indigo-300 dark:border-indigo-700 bg-white dark:bg-slate-800"
                    >
                      {allWorkspaces.filter((w) => w.id !== workspace.id).map((w) => (
                        <option key={w.id} value={w.id}>Chuyển đến: {w.name}</option>
                      ))}
                    </select>
                  )}
                  <input
                    value={mvNote}
                    onChange={(e) => setMvNote(e.target.value)}
                    placeholder="Ghi chú / chứng cứ"
                    className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                  />
                  <button
                    type="submit"
                    className="inline-flex items-center justify-center gap-1 px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium hover:bg-blue-700"
                  >
                    <Plus className="w-3.5 h-3.5" /> Ghi nhận khai báo
                  </button>
                </div>
              </form>

              <div className="border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
                <div className="px-3 py-2 bg-slate-50 dark:bg-slate-800/60 border-b border-slate-200 dark:border-slate-800 text-xs font-semibold">
                  Sổ biến động &amp; Lịch sử chuyển PN ({da02State.movements.length})
                </div>
                {da02State.movements.length === 0 ? (
                  <p className="p-4 text-xs text-slate-500">Chưa có biến động nào được khai báo.</p>
                ) : (
                  <div className="divide-y divide-slate-100 dark:divide-slate-800">
                    {da02State.movements.map((mv) => {
                      const info = DA02_MOVEMENT_LABELS[mv.type];
                      return (
                        <div key={mv.id} className="flex flex-wrap items-center justify-between gap-2 px-3 py-2.5 text-xs">
                          <div className="space-y-0.5">
                            <div className="flex items-center gap-2 flex-wrap">
                              <span className="font-mono text-[11px] text-slate-500">{mv.eventCode}</span>
                              <span className="font-semibold text-slate-900 dark:text-slate-100">{mv.memberName}</span>
                              <span className={`px-1.5 py-0.5 rounded border text-[10px] font-medium ${info.color}`}>
                                {info.label}
                              </span>
                            </div>
                            <p className="text-[11px] text-slate-500">
                              Ngày hiệu lực: {mv.effectiveDate}
                              {mv.toWorkspaceName ? ` · Đến: ${mv.toWorkspaceName}` : ''}
                              {mv.fromWorkspaceName ? ` · Từ: ${mv.fromWorkspaceName}` : ''}
                              {mv.note ? ` · ${mv.note}` : ''}
                            </p>
                          </div>
                          <div className="flex items-center gap-2">
                            {mv.status === 'approved' ? (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700 text-[11px] font-medium">
                                <CheckCircle2 className="w-3 h-3" /> HỢP LỆ
                              </span>
                            ) : (
                              <>
                                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 text-[11px] font-medium">
                                  <Clock className="w-3 h-3" /> Chờ duyệt
                                </span>
                                {isAdmin && (
                                  <button
                                    type="button"
                                    onClick={() => handleApproveMovement(mv.id)}
                                    className="px-2 py-1 rounded bg-emerald-600 text-white text-[11px] font-medium hover:bg-emerald-700"
                                  >
                                    Duyệt
                                  </button>
                                )}
                              </>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>
          )}

          {activeTab === 'stats' && (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    THỐNG KÊ 2027 — {workspace.name}
                  </h3>
                  <p className="text-[11px] text-slate-500">
                    Hiển thị Số đủ tuần (chính thức) khi đủ tuần hợp lệ; ngược lại hiển thị số Tạm tính (nghiêng). Tích ô NTX để xác nhận Nhóm thường xuyên cuối tháng.
                  </p>
                </div>
              </div>
              <div className="border border-slate-200 dark:border-slate-800 rounded-lg overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="bg-slate-50 dark:bg-slate-800/70 text-slate-700 dark:text-slate-300 border-b border-slate-200 dark:border-slate-800">
                      <th className="text-left px-2.5 py-2 font-semibold sticky left-0 bg-slate-50 dark:bg-slate-800/70">Tháng</th>
                      <th className="px-2 py-2 text-center">Tuần</th>
                      <th className="px-2 py-2 text-center">PA</th>
                      <th className="px-2 py-2 text-center">BT</th>
                      <th className="px-2 py-2 text-center">ĐI TG</th>
                      <th className="px-2 py-2 text-center">ĐƯỢC TG</th>
                      <th className="px-2 py-2 text-center">Tổng TG</th>
                      <th className="px-2 py-2 text-center">TN</th>
                      <th className="px-2 py-2 text-center">BC</th>
                      <th className="px-2 py-2 text-center">NTT</th>
                      <th className="px-2 py-2 text-center">CN</th>
                      <th className="px-2 py-2 text-center">NCSS</th>
                      <th className="px-2 py-2 text-center">XN NTX</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {monthlyRows.map((r) => (
                      <tr key={r.monthKey} className="hover:bg-slate-50 dark:hover:bg-slate-800/30">
                        <td className="px-2.5 py-1.5 font-medium sticky left-0 bg-white dark:bg-slate-900">
                          T{String(r.month).padStart(2, '0')}
                        </td>
                        <td className="px-2 py-1.5 text-center font-mono text-[11px]">
                          <span className={r.isComplete ? 'text-emerald-600 font-semibold' : 'text-amber-600'}>
                            {r.recordedWeeks}/{r.requiredWeeks}
                          </span>
                        </td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.pa ?? r.provisional.pa}</td>
                        <td className="px-2 py-1.5 text-center font-medium text-emerald-700 dark:text-emerald-400">{r.bt}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.diTg ?? r.provisional.diTg}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.duocTg ?? r.provisional.duocTg}</td>
                        <td className={`px-2 py-1.5 text-center font-semibold ${!r.isComplete ? 'italic text-slate-400' : 'text-blue-700 dark:text-blue-400'}`}>{r.tongTg ?? r.provisional.tongTg}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.tn ?? r.provisional.tn}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.bc ?? r.provisional.bc}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.ntt ?? r.provisional.ntt}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.cn ?? r.provisional.cn}</td>
                        <td className={`px-2 py-1.5 text-center ${!r.isComplete ? 'italic text-slate-400' : 'font-medium'}`}>{r.ncss ?? r.provisional.ncss}</td>
                        <td className="px-2 py-1.5 text-center">
                          <input
                            type="checkbox"
                            checked={r.ntxConfirmed}
                            onChange={() => handleToggleNtxConfirm(r.monthKey)}
                            className="w-3.5 h-3.5 rounded accent-emerald-600 cursor-pointer"
                            title={`Xác nhận Nhóm TX ${r.monthKey}`}
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {activeTab === 'reports' && (
            <div className="space-y-4">
              {/* Top actions: Import / Export DA02 */}
              <div className="flex flex-wrap items-center justify-between gap-2 p-3 rounded-lg bg-slate-50 dark:bg-slate-800/40 border border-slate-200 dark:border-slate-800">
                <div className="text-xs">
                  <strong className="text-slate-900 dark:text-slate-100">Nhập / Xuất Excel chuẩn DA02 2027</strong>
                  <p className="text-[11px] text-slate-500">Hỗ trợ nạp trực tiếp file DA02_PN16_TAN_PHU_2027.xlsx (112 DS chính + 81 DS phụ).</p>
                </div>
                <div className="flex items-center gap-2">
                  <input
                    ref={fileRef}
                    type="file"
                    accept=".xlsx"
                    onChange={handleImportExcel}
                    className="hidden"
                  />
                  <button
                    type="button"
                    onClick={() => fileRef.current?.click()}
                    disabled={busy}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 hover:bg-slate-50"
                  >
                    <Upload className="w-3.5 h-3.5" /> Nhập file DA02 (.xlsx)
                  </button>
                  <button
                    type="button"
                    onClick={handleExportExcel}
                    disabled={busy}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 text-white hover:bg-emerald-700"
                  >
                    <Download className="w-3.5 h-3.5" /> Xuất DA02 2027
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                {/* Opening Baseline Reconciliation */}
                <div className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 space-y-2.5">
                  <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    ĐỐI CHIẾU DS ĐẦU NĂM (Mốc 31/12/2026)
                  </h3>
                  <div className="grid grid-cols-3 gap-2 text-center">
                    <div className="p-2 rounded bg-slate-50 dark:bg-slate-800/60">
                      <div className="text-base font-bold text-blue-600">{officialMembers.length}</div>
                      <div className="text-[10px] text-slate-500">DS chính</div>
                    </div>
                    <div className="p-2 rounded bg-slate-50 dark:bg-slate-800/60">
                      <div className="text-base font-bold text-indigo-600">{secondaryCount}</div>
                      <div className="text-[10px] text-slate-500">DS phụ</div>
                    </div>
                    <div className="p-2 rounded bg-slate-50 dark:bg-slate-800/60">
                      <div className="text-base font-bold text-slate-900 dark:text-slate-100">{activeTotalCount}</div>
                      <div className="text-[10px] text-slate-500">Tổng hiện hành</div>
                    </div>
                  </div>
                  <div className="flex items-center gap-2 pt-1">
                    <input
                      type="number"
                      value={baselineInput}
                      onChange={(e) => setBaselineInput(e.target.value)}
                      placeholder="Số chuẩn 31/12/2026"
                      className="flex-1 px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const num = baselineInput.trim() === '' ? null : Number(baselineInput);
                        commitState({ ...da02State, baselineOfficialCount: num });
                        showToast('Đã cập nhật mốc chuẩn 31/12/2026');
                      }}
                      className="px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium"
                    >
                      Lưu mốc
                    </button>
                  </div>
                  {da02State.baselineOfficialCount !== null && (
                    <div className="flex items-center gap-1.5 text-[11px]">
                      {activeTotalCount - da02State.baselineOfficialCount === 0 ? (
                        <span className="text-emerald-600 flex items-center gap-1">
                          <CheckCircle2 className="w-3.5 h-3.5" /> Khớp mốc chuẩn ({da02State.baselineOfficialCount})
                        </span>
                      ) : (
                        <span className="text-amber-600 flex items-center gap-1">
                          <AlertCircle className="w-3.5 h-3.5" /> Chênh lệch: {activeTotalCount - da02State.baselineOfficialCount} hồ sơ
                        </span>
                      )}
                    </div>
                  )}
                </div>

                {/* Monthly Summary TỔNG THÁNG */}
                <div className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 space-y-2.5">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">TỔNG THÁNG {selectedMonth}/2027</h3>
                    <select
                      value={selectedMonth}
                      onChange={(e) => setSelectedMonth(Number(e.target.value))}
                      className="px-2 py-1 text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800"
                    >
                      {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                        <option key={m} value={m}>Tháng {m}</option>
                      ))}
                    </select>
                  </div>
                  <div className="text-xs space-y-1">
                    <div className="flex justify-between"><span>Tăng (BT + HT đến + PN đến):</span><strong className="text-emerald-600">+{monthMoveSummary.totalIn}</strong></div>
                    <div className="flex justify-between"><span>Giảm (Qua đời + Rời HT + PN đi):</span><strong className="text-rose-600">-{monthMoveSummary.totalOut}</strong></div>
                    <div className="flex justify-between"><span>Chờ duyệt:</span><strong className="text-amber-600">{monthMoveSummary.pendingCount}</strong></div>
                    <div className="flex justify-between"><span>Trạng thái tuần:</span><strong>{selectedMonthRow?.isComplete ? 'Đủ tuần' : `Chưa đủ (${selectedMonthRow?.recordedWeeks ?? 0}/${selectedMonthRow?.requiredWeeks ?? 0})`}</strong></div>
                    <div className="flex justify-between"><span>Xác nhận Nhóm TX:</span><strong>{selectedMonthRow?.ntxConfirmed ? 'Đã XN' : 'Chưa XN'}</strong></div>
                  </div>
                </div>
              </div>

              {/* Events 2027 */}
              <div className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 space-y-3">
                <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">LỊCH SỰ KIỆN 2027</h3>
                <form onSubmit={handleAddEvent} className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">
                  <input value={evTitle} onChange={(e) => setEvTitle(e.target.value)} placeholder="Tên sự kiện" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  <input value={evType} onChange={(e) => setEvType(e.target.value)} placeholder="Loại sự kiện" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  <input type="date" value={evStart} onChange={(e) => setEvStart(e.target.value)} className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  <input type="date" value={evEnd} onChange={(e) => setEvEnd(e.target.value)} className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  <input value={evLoc} onChange={(e) => setEvLoc(e.target.value)} placeholder="Địa điểm" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  <input value={evOwner} onChange={(e) => setEvOwner(e.target.value)} placeholder="Phụ trách" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  <select value={evPriority} onChange={(e) => setEvPriority(e.target.value as Da02EventPriority)} className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800">
                    <option value="Cao">Ưu tiên: Cao</option>
                    <option value="Trung bình">Ưu tiên: Trung bình</option>
                    <option value="Thấp">Ưu tiên: Thấp</option>
                  </select>
                  <select value={evStatus} onChange={(e) => setEvStatus(e.target.value as Da02EventStatus)} className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800">
                    <option value="Dự kiến">Dự kiến</option>
                    <option value="Đang chuẩn bị">Đang chuẩn bị</option>
                    <option value="Xác nhận">Xác nhận</option>
                    <option value="Hoãn">Hoãn</option>
                    <option value="Hủy">Hủy</option>
                    <option value="Hoàn thành">Hoàn thành</option>
                  </select>
                  <button type="submit" className="inline-flex items-center justify-center gap-1 px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium hover:bg-blue-700 sm:col-span-2 lg:col-span-4">
                    <Plus className="w-3.5 h-3.5" /> Thêm sự kiện 2027
                  </button>
                </form>
                <div className="divide-y divide-slate-100 dark:divide-slate-800">
                  {da02State.events.length === 0 ? (
                    <p className="text-xs text-slate-500 py-2">Chưa có sự kiện nào trong năm 2027.</p>
                  ) : (
                    da02State.events.map((ev) => (
                      <div key={ev.id} className="flex flex-wrap items-center justify-between gap-2 py-2 text-xs">
                        <div>
                          <span className="font-semibold text-slate-900 dark:text-slate-100">{ev.title}</span>
                          <span className="ml-2 text-[11px] font-mono text-blue-600">{ev.weekKey}</span>
                          <p className="text-[11px] text-slate-500">
                            {ev.startDate} → {ev.endDate} · {ev.eventType} {ev.location ? `· ${ev.location}` : ''} {ev.owner ? `· PT: ${ev.owner}` : ''}
                          </p>
                        </div>
                        <span className="px-2 py-0.5 rounded-full text-[11px] bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300">
                          {ev.status}
                        </span>
                      </div>
                    ))
                  )}
                </div>
              </div>
            </div>
          )}

          {activeTab === 'sheet_sync' && (
            <div className="space-y-4">
              {/* Banner */}
              <div className="p-3.5 rounded-xl bg-emerald-50/80 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900 flex items-start gap-2.5">
                <ShieldCheck className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0 mt-0.5" />
                <div className="text-xs text-emerald-950 dark:text-emerald-200 space-y-1">
                  <p className="font-semibold">
                    Chế độ siêu nhanh — Chạm đâu ghi đó (<code>upsertCells</code>) &amp; Đồng bộ 1 tuần (<code>syncWeek</code>)
                  </p>
                  <p className="text-[11px] leading-relaxed text-emerald-900/90 dark:text-emerald-200/90">
                    Bỏ quét toàn bộ 500 dòng × hàng trăm cột. Chỉ ghi vào 3 vùng mở khóa của <strong>{workspace.name}</strong>, tự động né mọi ô công thức (<code>getFormulas() !== &quot;&quot;</code>), cột khóa <code>E:J</code>, <code>K:L</code>, <code>AC:AD</code> và bọc <code>try/catch</code> từng ô/cột.
                  </p>
                </div>
              </div>

              {/* Visual Safe Write Map (3 unlocked-range reference cards) */}
              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    1. Bản đồ 3 vùng được phép ghi trên Bản sao Sheet
                  </h3>
                  <span className="text-[11px] text-emerald-700 dark:text-emerald-400 font-medium">
                    Tuyệt đối né công thức &amp; cột khóa
                  </span>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
                  {UNLOCKED_SHEET_MAP.map((item) => (
                    <div
                      key={item.id}
                      className="text-left rounded-xl p-3 border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col gap-2"
                    >
                      <div className="flex items-start justify-between gap-2">
                        <span className="text-xs font-bold text-slate-900 dark:text-slate-100">
                          {item.sheetName}
                        </span>
                        <span className="px-1.5 py-0.5 rounded bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300 text-[10px] font-medium">
                          Mở khóa
                        </span>
                      </div>
                      <div className="flex flex-wrap gap-1">
                        {item.unlockedRanges.map((rng) => (
                          <span
                            key={rng}
                            className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 dark:bg-emerald-950/70 dark:text-emerald-300 font-mono text-[10px] font-semibold"
                          >
                            {rng}
                          </span>
                        ))}
                      </div>
                      <p className="text-[11px] text-slate-600 dark:text-slate-400 leading-snug">
                        {item.fields}
                      </p>
                      <p className="text-[10px] text-amber-700 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/40 rounded-md px-2 py-1 mt-auto">
                        🛡 {item.protectedNote}
                      </p>
                    </div>
                  ))}
                </div>
              </div>

              {/* Connection Settings & Single-Week Sync */}
              <div className="border border-slate-200 dark:border-slate-800 rounded-xl p-4 space-y-3 bg-white dark:bg-slate-900">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100 flex items-center gap-1.5">
                    <Link2 className="w-3.5 h-3.5 text-slate-500" />
                    2. Kết nối Apps Script — {workspace.code} · {workspace.shortName}
                  </h3>
                  <div className="flex items-center gap-2">
                    {(queueStatus.flushing || queueStatus.pendingCount > 0) && (
                      <span className="text-[10px] px-2 py-0.5 rounded-full bg-blue-100 text-blue-800 dark:bg-blue-950/60 dark:text-blue-300 font-medium">
                        {queueStatus.flushing
                          ? 'Đang ghi upsertCells...'
                          : `Hàng đợi: ${queueStatus.pendingCount} ô`}
                      </span>
                    )}
                    {!isAdmin && (
                      <span className="text-[10px] px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
                        Chỉ Admin chỉnh cấu hình
                      </span>
                    )}
                  </div>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-3 gap-2.5">
                  <div className="lg:col-span-2">
                    <label className="block text-[11px] font-medium text-slate-600 dark:text-slate-400 mb-1">
                      Google Apps Script Web App URL
                    </label>
                    <input
                      type="url"
                      value={syncConfig.webAppUrl}
                      onChange={(e) => updateSyncConfig({ webAppUrl: e.target.value })}
                      disabled={!isAdmin}
                      placeholder="https://script.google.com/macros/s/.../exec"
                      className="w-full px-3 py-2 text-xs font-mono rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 disabled:opacity-60"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 dark:text-slate-400 mb-1">
                      Mã bảo mật (SYNC_SECRET)
                    </label>
                    <input
                      type="password"
                      value={syncConfig.secret}
                      onChange={(e) => updateSyncConfig({ secret: e.target.value })}
                      disabled={!isAdmin}
                      placeholder="Khớp với SyncToSheet.gs"
                      className="w-full px-3 py-2 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 disabled:opacity-60"
                    />
                  </div>
                </div>

                {/* Auto upsertCells toggle */}
                <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={syncConfig.autoSyncOnSave}
                    onChange={(e) => updateSyncConfig({ autoSyncOnSave: e.target.checked })}
                    disabled={!isAdmin}
                    className="w-4 h-4 rounded accent-blue-600"
                  />
                  <span>
                    Tự động ghi tức thì (<code>upsertCells</code>) khi bấm điểm danh hoặc sửa thành viên (gom hàng đợi sau 1.2 giây)
                  </span>
                </label>

                {/* Week selector + action buttons */}
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <select
                    value={selectedWeekKey}
                    onChange={(e) => setSelectedWeekKey(e.target.value)}
                    aria-label="Chọn tuần cần đồng bộ"
                    className="px-2.5 py-2 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100"
                  >
                    {weeks2027.map((w) => (
                      <option key={w.weekKey} value={w.weekKey}>
                        Th.{String(w.month).padStart(2, '0')} · {w.label}
                      </option>
                    ))}
                  </select>

                  <button
                    type="button"
                    onClick={() => void handleSyncCurrentWeek()}
                    disabled={syncBusy || !syncConfig.webAppUrl}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg text-xs font-semibold bg-blue-600 text-white hover:bg-blue-700 disabled:opacity-50 shadow-xs"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${syncBusy ? 'animate-spin' : ''}`} />
                    Đồng bộ Tuần hiện tại
                  </button>

                  <button
                    type="button"
                    onClick={() => void handlePullMembersFromSheet(false)}
                    disabled={syncBusy || !syncConfig.webAppUrl || !isAdmin}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs font-semibold bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-50 shadow-xs"
                  >
                    <Download className="w-3.5 h-3.5" />
                    {syncBusy ? 'Đang kéo danh sách...' : 'Tải / Đồng bộ danh sách từ Sheet về App'}
                  </button>

                  <button
                    type="button"
                    onClick={() => void handlePullMembersFromSheet(true)}
                    disabled={syncBusy || !syncConfig.webAppUrl || !isAdmin}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold bg-rose-50 text-rose-700 border border-rose-300 hover:bg-rose-100 dark:bg-rose-950/40 dark:text-rose-300 dark:border-rose-800 disabled:opacity-50"
                    title="Xóa sạch hồ sơ cũ/trùng không có Mã định danh và thay thế hoàn toàn bằng danh sách từ tab TẠO MÃ ĐỊNH DANH"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    Xóa cũ &amp; Thay thế từ Sheet
                  </button>

                  <button
                    type="button"
                    onClick={() => void handleTestSheetSync()}
                    disabled={syncBusy || !syncConfig.webAppUrl}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-700/60 disabled:opacity-50"
                  >
                    <Link2 className="w-3.5 h-3.5" />
                    {syncBusy ? 'Đang kiểm tra...' : 'Kiểm tra kết nối'}
                  </button>
                </div>
              </div>

              {/* Detailed Sync Report */}
              {syncConfig.lastSyncMessage && (
                <div
                  className={`rounded-xl border p-3.5 space-y-2.5 text-xs ${
                    syncConfig.lastSyncStatus === 'ok'
                      ? 'bg-emerald-50/70 border-emerald-200 text-emerald-900 dark:bg-emerald-950/30 dark:border-emerald-900 dark:text-emerald-200'
                      : 'bg-rose-50/70 border-rose-200 text-rose-900 dark:bg-rose-950/30 dark:border-rose-900 dark:text-rose-200'
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 font-semibold">
                    <span>{syncConfig.lastSyncMessage}</span>
                    {syncConfig.lastSyncAt && (
                      <span className="text-[10px] font-normal opacity-75">
                        {new Date(syncConfig.lastSyncAt).toLocaleString('vi-VN')}
                      </span>
                    )}
                  </div>

                  {syncConfig.lastReport?.updatedRanges && syncConfig.lastReport.updatedRanges.length > 0 && (
                    <div className="space-y-1">
                      <div className="text-[11px] font-semibold opacity-80">Vùng / ô đã ghi thành công:</div>
                      <div className="flex flex-wrap gap-1">
                        {syncConfig.lastReport.updatedRanges.slice(0, 24).map((rng) => (
                          <span key={rng} className="px-1.5 py-0.5 rounded bg-white/80 dark:bg-slate-900/60 border border-emerald-300 dark:border-emerald-800 font-mono text-[10px]">
                            {rng}
                          </span>
                        ))}
                        {syncConfig.lastReport.updatedRanges.length > 24 && (
                          <span className="px-1.5 py-0.5 rounded bg-white/60 dark:bg-slate-900/40 text-[10px]">
                            +{syncConfig.lastReport.updatedRanges.length - 24} ô khác
                          </span>
                        )}
                      </div>
                    </div>
                  )}

                  {syncConfig.lastReport?.skippedProtected && syncConfig.lastReport.skippedProtected.length > 0 && (
                    <div className="space-y-1 pt-1">
                      <div className="text-[11px] font-semibold text-amber-800 dark:text-amber-300">
                        Ô / cột bị khóa bảo vệ đã tự động bỏ qua (try/catch):
                      </div>
                      <ul className="list-disc list-inside text-[10px] space-y-0.5 text-amber-900 dark:text-amber-200 font-mono">
                        {syncConfig.lastReport.skippedProtected.map((s) => (
                          <li key={s}>{s}</li>
                        ))}
                      </ul>
                    </div>
                  )}

                  {syncConfig.lastReport?.warnings && syncConfig.lastReport.warnings.length > 0 && (
                    <div className="space-y-1 pt-1">
                      <div className="text-[11px] font-semibold text-amber-800 dark:text-amber-300">
                        Cảnh báo bỏ qua để tránh lệch dòng ({syncConfig.lastReport.warnings.length}):
                      </div>
                      <ul className="list-disc list-inside text-[10px] space-y-0.5 text-amber-900 dark:text-amber-200">
                        {syncConfig.lastReport.warnings.slice(0, 15).map((w, idx) => (
                          <li key={`${idx}-${w}`}>{w}</li>
                        ))}
                        {syncConfig.lastReport.warnings.length > 15 && (
                          <li>+{syncConfig.lastReport.warnings.length - 15} cảnh báo khác</li>
                        )}
                      </ul>
                    </div>
                  )}
                </div>
              )}

              {/* Compact Setup Guide */}
              <div className="border border-slate-200 dark:border-slate-800 rounded-xl p-3.5 text-xs space-y-1.5 text-slate-600 dark:text-slate-400">
                <h4 className="font-semibold text-slate-900 dark:text-slate-100">
                  Cài đặt / Cập nhật nhanh (<code>google-apps-script/SyncToSheet.gs</code>)
                </h4>
                <ol className="list-decimal list-inside space-y-1 text-[11px]">
                  <li>Mở file <strong>Bản sao của DA02_PN16_TAN_PHU_2027</strong> → <strong>Tiện ích mở rộng → Apps Script</strong>.</li>
                  <li>Dán toàn bộ nội dung mới của file <code>google-apps-script/SyncToSheet.gs</code> và giữ nguyên mã <code>SYNC_SECRET</code>.</li>
                  <li>Bấm <strong>Triển khai → Quản lý các bản triển khai → Chỉnh sửa → Phiên bản mới → Triển khai</strong>.</li>
                  <li>Bấm <strong>Tải danh mục Sheet</strong> 1 lần để App nhớ vị trí dòng/tuần → sau đó chạm điểm danh sẽ tự ghi tức thì, hoặc bấm <strong>Đồng bộ Tuần hiện tại</strong>.</li>
                </ol>
              </div>
            </div>
          )}

          {activeTab === 'workspaces' && (
            <div className="space-y-4">
              <div className="border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
                {allWorkspaces.map((w) => (
                  <div key={w.id} className="flex items-center justify-between px-3.5 py-2.5 text-xs">
                    <div className="flex items-center gap-2.5">
                      <span className="inline-flex items-center justify-center w-7 h-7 rounded-md bg-blue-100 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300 font-bold text-[11px]">
                        {w.badgeText}
                      </span>
                      <div>
                        <div className="font-semibold text-slate-900 dark:text-slate-100">{w.name}</div>
                        <div className="text-[11px] text-slate-500 font-mono">
                          ?ws={w.slug} · Tiền tố: {w.idPrefix}- · KV {w.region}
                        </div>
                      </div>
                    </div>
                    {w.id === workspace.id && (
                      <span className="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700 text-[11px] font-medium">
                        Đang mở
                      </span>
                    )}
                  </div>
                ))}
              </div>

              {isAdmin && (
                <form onSubmit={handleCreateWorkspace} className="border border-slate-200 dark:border-slate-800 rounded-lg p-3.5 bg-slate-50/50 dark:bg-slate-800/30 space-y-2.5">
                  <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    + Tạo phòng nhóm mới (Admin)
                  </h3>
                  <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                    <input value={wsCode} onChange={(e) => setWsCode(e.target.value)} placeholder="Mã PN (VD: PN04)" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                    <input value={wsName} onChange={(e) => setWsName(e.target.value)} placeholder="Tên PN (VD: Bình Tân)" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                    <input value={wsPrefix} onChange={(e) => setWsPrefix(e.target.value)} placeholder="Tiền tố mã (VD: PNBT)" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                    <input value={wsRegion} onChange={(e) => setWsRegion(e.target.value)} placeholder="Khu vực (VD: TÂY)" className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800" />
                  </div>
                  <button type="submit" className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium hover:bg-blue-700">
                    <Plus className="w-3.5 h-3.5" /> Thêm phòng nhóm mới
                  </button>
                </form>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
