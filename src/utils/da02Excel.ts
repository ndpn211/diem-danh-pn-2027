/**
 * ExcelJS import & export strictly compatible with DA02_PN16_TAN_PHU_2027.xlsx (V1.33).
 */

import ExcelJS from 'exceljs';
import { AttendanceWeekDoc, Member, MemberCategory, getMemberKind } from '../types';
import {
  Da02MemberMeta,
  Da02RosterMovement,
  Da02SmallGroupDef,
  Da02WorkspaceMeta,
  Da02WorkspaceState,
  DA02_MOVEMENT_LABELS,
  formatDa02MemberCode,
  getAgeGroup2027,
} from '../types/da02';
import {
  Da02MonthlyReportRow,
  Da02WeeklyReportRow,
  buildDa02MonthlyRows,
  buildDa02WeeklyRows,
} from './da02Attendance';

function triggerDownload(buffer: ExcelJS.Buffer, filename: string) {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function styleHeaderRow(row: ExcelJS.Row, bg = 'FF1E3A8A') {
  row.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });
  row.height = 28;
}

export async function exportDa02Workbook2027(params: {
  workspace: Da02WorkspaceMeta;
  state: Da02WorkspaceState;
  members: Member[];
  attendance: Record<string, AttendanceWeekDoc>;
  year?: number;
}) {
  const { workspace, state, members, attendance, year = 2027 } = params;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Điểm Danh PN 2027';
  wb.created = new Date();

  const officialMembers = members.filter((m) => getMemberKind(m) === 'official');
  const secondaryMembers = members.filter((m) => getMemberKind(m) === 'secondary');

  // Helper to resolve code without mutating
  const codeMap = new Map<string, string>();
  let seq = 1;
  for (const m of members) {
    const existing = state.memberMeta[m.id]?.memberCode;
    if (existing) {
      codeMap.set(m.id, existing);
    } else {
      codeMap.set(m.id, formatDa02MemberCode(workspace.idPrefix, seq++));
    }
  }

  const weeklyRows: Da02WeeklyReportRow[] = buildDa02WeeklyRows({
    year,
    members,
    attendance,
    homeVisitReceived: state.homeVisitReceived,
  });
  const monthlyRows: Da02MonthlyReportRow[] = buildDa02MonthlyRows({
    year,
    weeklyRows,
    confirmedNtxMonths: state.confirmedNtxMonths,
    officialActiveCount: officialMembers.filter((m) => m.isActive).length,
  });

  // 1. KHOI_TAO_PN_2027
  const wsInit = wb.addWorksheet('KHOI_TAO_PN_2027');
  wsInit.columns = [{ width: 28 }, { width: 26 }, { width: 28 }, { width: 26 }];
  wsInit.addRow([`KHỞI TẠO FILE ĐIỂM DANH ${year} — ${workspace.code} ${workspace.shortName.toUpperCase()}`]);
  wsInit.mergeCells('A1:D1');
  wsInit.getCell('A1').font = { bold: true, size: 13, color: { argb: 'FF0F172A' } };
  wsInit.addRow(['Xuất tự động từ web app Điểm Danh PN 2027 (đa phòng nhóm).']);
  wsInit.addRow([]);
  wsInit.addRow(['Mã PN', workspace.code, 'Tên PN', workspace.shortName.toUpperCase()]);
  wsInit.addRow(['Tiền tố mã', workspace.idPrefix, 'Khu vực', workspace.region]);
  wsInit.addRow(['Mốc DS đầu năm (31/12/2026)', state.baselineOfficialCount ?? 'CHƯA NHẬN', 'Tổng DS hiện hành', members.length]);
  wsInit.addRow(['DS chính', officialMembers.length, 'DS phụ', secondaryMembers.length]);

  // 2. ĐẶT TÊN TỔ NHỎ
  const wsGroups = wb.addWorksheet('ĐẶT TÊN TỔ NHỎ');
  wsGroups.columns = [{ width: 10 }, { width: 28 }, { width: 24 }, { width: 32 }];
  const grpHeader = wsGroups.addRow(['Tổ nhỏ', 'TÊN CÁC TỔ NHỎ', 'PHỤ TRÁCH', 'Tên đầy đủ']);
  styleHeaderRow(grpHeader, 'FF0F766E');
  state.smallGroups.forEach((g) => {
    wsGroups.addRow([g.index, g.name, g.leader, `${g.index}. ${g.name}`]);
  });

  // 3. TẠO MÃ ĐỊNH DANH
  const wsIds = wb.addWorksheet('TẠO MÃ ĐỊNH DANH');
  wsIds.columns = [
    { width: 14 }, { width: 28 }, { width: 9 }, { width: 11 }, { width: 16 },
    { width: 16 }, { width: 20 }, { width: 30 }, { width: 15 }, { width: 28 },
    { width: 14 }, { width: 12 }, { width: 12 }, { width: 20 }, { width: 18 }, { width: 12 },
  ];
  const idHeader = wsIds.addRow([
    'Mã định danh', 'Họ và tên', 'Phái', 'Năm sinh', 'PN cấp mã', 'PN hiện tại',
    'Trạng thái hồ sơ', 'Địa chỉ', 'Số ĐTDĐ', 'Ghi chú', 'Kiểm tra',
    'Sinh viên', 'Năm BT', 'Tên tổ nhỏ', 'Mã gia đình', 'Chủ gia đình',
  ]);
  styleHeaderRow(idHeader);
  members.forEach((m) => {
    const meta = state.memberMeta[m.id];
    const isSecondary = getMemberKind(m) === 'secondary';
    wsIds.addRow([
      codeMap.get(m.id) ?? '',
      m.fullName,
      meta?.gender ?? '',
      meta?.birthYear ?? '',
      workspace.shortName.toUpperCase(),
      workspace.shortName.toUpperCase(),
      meta?.status ?? (isSecondary ? 'Đang ở DS phụ' : 'Đang ở DS chính'),
      meta?.address ?? '',
      m.phone ?? '',
      m.note ?? '',
      'OK',
      meta?.isStudent ? true : false,
      meta?.baptismYear ?? (m.baptismDate ? Number(m.baptismDate.slice(0, 4)) : ''),
      meta?.smallGroupName ?? m.group ?? '',
      meta?.familyCode ?? '',
      meta?.isHeadOfHousehold ? true : false,
    ]);
  });

  // 4. DS_EXPORT_2027
  const wsExport = wb.addWorksheet('DS_EXPORT_2027');
  wsExport.columns = [
    { width: 14 }, { width: 28 }, { width: 9 }, { width: 11 }, { width: 16 },
    { width: 16 }, { width: 20 }, { width: 12 }, { width: 14 },
  ];
  const exHeader = wsExport.addRow([
    'MÃ CỤC BỘ', 'HỌ VÀ TÊN', 'PHÁI', 'NĂM SINH', 'PN CẤP MÃ', 'PN HIỆN TẠI',
    'TRẠNG THÁI', 'MÃ PN NGUỒN', 'PHÂN LOẠI',
  ]);
  styleHeaderRow(exHeader, 'FF334155');
  members.forEach((m) => {
    const meta = state.memberMeta[m.id];
    const isSecondary = getMemberKind(m) === 'secondary';
    wsExport.addRow([
      codeMap.get(m.id) ?? '',
      m.fullName,
      meta?.gender ?? '',
      meta?.birthYear ?? '',
      workspace.shortName.toUpperCase(),
      workspace.shortName.toUpperCase(),
      meta?.status ?? (isSecondary ? 'Đang ở DS phụ' : 'Đang ở DS chính'),
      workspace.code,
      isSecondary ? 'DS phụ' : 'DS chính',
    ]);
  });

  // 5. EXPORT_MASTER_2027
  const wsMaster = wb.addWorksheet('EXPORT_MASTER_2027');
  wsMaster.columns = [
    { width: 10 }, { width: 14 }, { width: 28 }, { width: 11 }, { width: 9 }, { width: 12 }, { width: 14 }, { width: 16 },
  ];
  const mHeader = wsMaster.addRow([
    'MÃ PN', 'MÃ CỤC BỘ', 'HỌ VÀ TÊN', 'NĂM SINH', 'PHÁI', 'PHÂN LOẠI', 'ĐỘ TUỔI', 'TRẠNG THÁI',
  ]);
  styleHeaderRow(mHeader, 'FF1D4ED8');
  members.forEach((m) => {
    const meta = state.memberMeta[m.id];
    const isSecondary = getMemberKind(m) === 'secondary';
    wsMaster.addRow([
      workspace.code,
      codeMap.get(m.id) ?? '',
      m.fullName,
      meta?.birthYear ?? '',
      meta?.gender ?? '',
      isSecondary ? 'DS phụ' : 'DS chính',
      getAgeGroup2027(meta?.birthYear, year),
      state.baselineOfficialCount ? 'SẴN SÀNG' : 'CHỜ MỐC DS',
    ]);
  });

  // 6. BC TUẦN TEST 2027 (52 weeks)
  const wsWeek = wb.addWorksheet('BC TUẦN TEST 2027');
  wsWeek.columns = [
    { width: 11 }, { width: 8 }, { width: 7 }, { width: 14 }, { width: 13 }, { width: 13 },
    { width: 11 }, { width: 11 }, { width: 7 }, { width: 7 }, { width: 8 }, { width: 9 },
    { width: 9 }, { width: 7 }, { width: 7 }, { width: 7 }, { width: 8 }, { width: 7 },
  ];
  const wHeader = wsWeek.addRow([
    'THÁNG', 'THÁNG SỐ', 'TUẦN', 'WEEK_KEY', 'TỪ NGÀY', 'ĐẾN NGÀY', 'LỊCH',
    'CÓ DỮ LIỆU', 'CN', 'PA', 'ĐI TG', 'ĐƯỢC TG', 'TỔNG TG', 'TN', 'BC', 'NTT', 'NCSS', 'BT',
  ]);
  styleHeaderRow(wHeader, 'FF0F766E');
  weeklyRows.forEach((w) => {
    wsWeek.addRow([
      w.week.monthKey, w.week.month, w.week.weekInMonth, w.week.weekKey,
      w.week.startIso, w.week.endIso, 'HỢP LỆ', w.hasData ? 'CÓ' : 'CHƯA',
      w.cn, w.pa, w.diTg, w.duocTg, w.tongTg, w.tn, w.bc, w.ntt, w.ncss, w.baptism,
    ]);
  });

  // 7. BC THÁNG TEST 2027 (12 months)
  const wsMonth = wb.addWorksheet('BC THÁNG TEST 2027');
  wsMonth.columns = [
    { width: 11 }, { width: 10 }, { width: 8 }, { width: 8 }, { width: 8 }, { width: 8 },
    { width: 9 }, { width: 10 }, { width: 8 }, { width: 8 }, { width: 8 }, { width: 8 },
    { width: 8 }, { width: 9 }, { width: 10 }, { width: 10 }, { width: 12 },
  ];
  const moHeader = wsMonth.addRow([
    'THANG', 'MA_PN', 'KV', 'PA', 'BT', 'ĐI TG', 'ĐƯỢC TG', 'TỔNG TG',
    'TN', 'NTT', 'CN', 'NCSS', 'BC', 'NTX', 'TUẦN YÊU CẦU', 'TUẦN ĐÃ GHI', 'XN NHÓM TX',
  ]);
  styleHeaderRow(moHeader, 'FF4338CA');
  monthlyRows.forEach((r) => {
    wsMonth.addRow([
      r.monthKey, workspace.code, workspace.region,
      r.pa ?? r.provisional.pa, r.bt,
      r.diTg ?? r.provisional.diTg, r.duocTg ?? r.provisional.duocTg, r.tongTg ?? r.provisional.tongTg,
      r.tn ?? r.provisional.tn, r.ntt ?? r.provisional.ntt, r.cn ?? r.provisional.cn,
      r.ncss ?? r.provisional.ncss, r.bc ?? r.provisional.bc, r.ntxCount,
      r.requiredWeeks, r.recordedWeeks, r.ntxConfirmed ? 'ĐÃ XN' : 'CHƯA XN',
    ]);
  });

  // 8. KHAI BÁO BIẾN ĐỘNG
  const wsMov = wb.addWorksheet('KHAI BÁO BIẾN ĐỘNG');
  wsMov.columns = [
    { width: 16 }, { width: 14 }, { width: 26 }, { width: 14 }, { width: 22 },
    { width: 14 }, { width: 18 }, { width: 18 }, { width: 28 },
  ];
  const mvHeader = wsMov.addRow([
    'MÃ SỰ KIỆN', 'MÃ NGƯỜI', 'HỌ VÀ TÊN', 'NGÀY HIỆU LỰC', 'LOẠI BIẾN ĐỘNG',
    'TRẠNG THÁI', 'TỪ PHÒNG NHÓM', 'ĐẾN PHÒNG NHÓM', 'GHI CHÚ',
  ]);
  styleHeaderRow(mvHeader, 'FFB45309');
  state.movements.forEach((mv: Da02RosterMovement) => {
    wsMov.addRow([
      mv.eventCode, mv.memberCode, mv.memberName, mv.effectiveDate,
      DA02_MOVEMENT_LABELS[mv.type]?.label ?? mv.type,
      mv.status === 'approved' ? 'HỢP LỆ' : mv.status === 'rejected' ? 'TỪ CHỐI' : 'CHỜ DUYỆT',
      mv.fromWorkspaceName ?? '', mv.toWorkspaceName ?? '', mv.note ?? '',
    ]);
  });

  // 9. SỰ KIỆN 2027
  const wsEv = wb.addWorksheet('SỰ KIỆN 2027');
  wsEv.columns = [
    { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 16 },
    { width: 28 }, { width: 22 }, { width: 18 }, { width: 12 }, { width: 14 }, { width: 26 },
  ];
  const evHeader = wsEv.addRow([
    'ID', 'NGÀY BẮT ĐẦU', 'NGÀY KẾT THÚC', 'WEEK_KEY', 'LOẠI SỰ KIỆN',
    'TÊN SỰ KIỆN', 'ĐỊA ĐIỂM', 'PHỤ TRÁCH', 'ƯU TIÊN', 'TRẠNG THÁI', 'GHI CHÚ',
  ]);
  styleHeaderRow(evHeader, 'FF0E7490');
  state.events.forEach((ev) => {
    wsEv.addRow([
      ev.id, ev.startDate, ev.endDate, ev.weekKey, ev.eventType,
      ev.title, ev.location, ev.owner, ev.priority, ev.status, ev.note ?? '',
    ]);
  });

  const buffer = await wb.xlsx.writeBuffer();
  triggerDownload(buffer, `DA02_${workspace.code}_${workspace.slug}_${year}.xlsx`);
}

export interface ImportedDa02Result {
  members: Member[];
  memberMeta: Record<string, Da02MemberMeta>;
  smallGroups: Da02SmallGroupDef[];
  nextCodeSeq: number;
  officialCount: number;
  secondaryCount: number;
}

function cellToString(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) return String(val.result).trim();
    if ('richText' in val && Array.isArray(val.richText)) return val.richText.map((r) => r.text).join('').trim();
    if ('text' in val && val.text !== undefined) return String(val.text).trim();
    if (val instanceof Date) return val.toISOString().slice(0, 10);
  }
  return String(val).trim();
}

export async function importDa02Workbook2027(
  file: File,
  workspace: Da02WorkspaceMeta
): Promise<ImportedDa02Result> {
  const wb = new ExcelJS.Workbook();
  const data = await file.arrayBuffer();
  await wb.xlsx.load(data);

  const smallGroups: Da02SmallGroupDef[] = [];
  const wsGroups = wb.getWorksheet('ĐẶT TÊN TỔ NHỎ');
  if (wsGroups) {
    wsGroups.eachRow((row, rowNumber) => {
      if (rowNumber <= 1) return;
      const idx = Number(cellToString(row.getCell(1).value));
      const name = cellToString(row.getCell(2).value);
      const leader = cellToString(row.getCell(3).value);
      if (idx > 0 && name) {
        smallGroups.push({ index: idx, name, leader });
      }
    });
  }

  const wsIds = wb.getWorksheet('TẠO MÃ ĐỊNH DANH') ?? wb.getWorksheet('DS_EXPORT_2027');
  const members: Member[] = [];
  const memberMeta: Record<string, Da02MemberMeta> = {};
  let maxSeq = 0;
  let officialCount = 0;
  let secondaryCount = 0;

  if (wsIds) {
    wsIds.eachRow((row, rowNumber) => {
      if (rowNumber <= 6 && wsIds.name === 'TẠO MÃ ĐỊNH DANH') return;
      if (rowNumber <= 4 && wsIds.name === 'DS_EXPORT_2027') return;

      const code = cellToString(row.getCell(1).value);
      const fullName = cellToString(row.getCell(2).value);
      if (!fullName || fullName === 'Họ và tên') return;

      const genderRaw = cellToString(row.getCell(3).value);
      const gender: 'Nam' | 'Nữ' | undefined =
        genderRaw === 'Nam' ? 'Nam' : genderRaw === 'Nữ' ? 'Nữ' : undefined;
      const birthYearNum = Number(cellToString(row.getCell(4).value));
      const birthYear = Number.isFinite(birthYearNum) && birthYearNum > 1900 ? birthYearNum : undefined;
      const statusRaw = cellToString(row.getCell(7).value);
      const address = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? cellToString(row.getCell(8).value) : '';
      const phone = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? cellToString(row.getCell(9).value) : '';
      const note = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? cellToString(row.getCell(10).value) : '';
      const isStudent = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? row.getCell(12).value === true : false;
      const bapYearNum = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? Number(cellToString(row.getCell(13).value)) : 0;
      const baptismYear = Number.isFinite(bapYearNum) && bapYearNum > 1900 ? bapYearNum : undefined;
      const smallGroupName = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? cellToString(row.getCell(14).value) : '';
      const familyCode = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? cellToString(row.getCell(15).value) : '';
      const isHeadOfHousehold = wsIds.name === 'TẠO MÃ ĐỊNH DANH' ? row.getCell(16).value === true : false;

      const seqMatch = code.match(/(\d+)$/);
      if (seqMatch) {
        const num = Number(seqMatch[1]);
        if (num > maxSeq) maxSeq = num;
      }

      const isSecondary = statusRaw.toLowerCase().includes('phụ');
      if (isSecondary) secondaryCount += 1;
      else officialCount += 1;

      const id = code
        ? code.toLowerCase().replace(/[^a-z0-9]+/g, '_')
        : `${workspace.idPrefix.toLowerCase()}_${String(rowNumber).padStart(4, '0')}`;

      let category: MemberCategory = isSecondary ? 'Thành viên phụ' : 'TN đi làm';
      if (isStudent) category = 'SV1';
      else if (birthYear) {
        const age = 2027 - birthYear;
        if (age <= 17 && !isSecondary) category = 'Thiếu niên';
        else if (age >= 51) category = 'Trung lão';
      }

      members.push({
        id,
        fullName,
        group: smallGroupName || 'Chưa phân tổ',
        category,
        baptismDate: baptismYear ? `${baptismYear}-01-01` : '',
        phone: phone === '0' ? '' : phone,
        note: [
          birthYear ? `NS: ${birthYear}` : '',
          gender ?? '',
          note,
        ].filter(Boolean).join(' · '),
        isActive: !statusRaw.includes('Qua đời') && !statusRaw.includes('Chuyển đi'),
        memberKind: isSecondary ? 'secondary' : 'official',
        isStarUnlisted: isSecondary,
        inStudentDorm: isStudent || undefined,
      });

      memberMeta[id] = {
        memberCode: code || formatDa02MemberCode(workspace.idPrefix, maxSeq + 1),
        gender,
        birthYear,
        address,
        isStudent,
        baptismYear,
        smallGroupName,
        familyCode,
        isHeadOfHousehold,
        status: isSecondary ? 'Đang ở DS phụ' : 'Đang ở DS chính',
      };
    });
  }

  return {
    members,
    memberMeta,
    smallGroups,
    nextCodeSeq: maxSeq + 1,
    officialCount,
    secondaryCount,
  };
}
