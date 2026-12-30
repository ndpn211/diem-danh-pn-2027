import React from 'react';
import { isStarAuxiliaryMember, Member } from '../types';
import type { Da02MemberMeta } from '../types/da02';
import { getDisplayMemberCode, stripMemberCodeTag } from '../types/da02';
import { NsvBadge } from './NsvBadge';
import { describeDuplicate, type DuplicateInfo } from '../utils/duplicates';

export interface MemberCardProps {
  member: Member;
  index: number;
  status: 'active' | 'new_transfer' | 'left';
  inDorm: boolean;
  checked: boolean;
  canEdit: boolean;
  isSelectionMode: boolean;
  listScope: 'official' | 'star' | 'dsChinh' | 'dsPhu' | 'baptism2026' | 'all';
  dup?: DuplicateInfo;
  baptismBadge: { label: string; monthLabel?: string; title: string } | null;
  matchedBaptismSheet?: string;
  showMonthBaptismLabel: boolean;
  meta?: Da02MemberMeta;
  onPointerDown: (e: React.PointerEvent<HTMLDivElement>, id: string) => void;
  onPointerMove: (e: React.PointerEvent<HTMLDivElement>) => void;
  onCancelLongPress: () => void;
  onClick: (e: React.MouseEvent<HTMLDivElement>, member: Member) => void;
  onToggleSelect: (id: string) => void;
}

export const MemberCard = React.memo<MemberCardProps>(
  ({
    member: m,
    index: idx,
    status,
    inDorm,
    checked,
    canEdit,
    isSelectionMode,
    listScope,
    dup,
    baptismBadge,
    matchedBaptismSheet,
    showMonthBaptismLabel,
    meta,
    onPointerDown,
    onPointerMove,
    onCancelLongPress,
    onClick,
    onToggleSelect,
  }) => {
    const isSecondary = isStarAuxiliaryMember(m) || meta?.status === 'Đang ở DS phụ';
    const sheetStatus = meta?.status;
    const statusLabel =
      sheetStatus ||
      (status === 'new_transfer'
        ? 'Mới chuyển vào'
        : status === 'left'
        ? 'Rời đi'
        : 'Đang sinh hoạt');
    const statusFrameClass =
      status === 'new_transfer'
        ? 'ring-1 ring-m3-primary/45 hover:ring-m3-primary'
        : 'ring-1 ring-m3-outline-variant/50 hover:ring-m3-primary/50';

    const noteLower = (m.note || '').toLowerCase();
    const birthGenderParts: string[] = [];
    if (meta?.birthYear && !noteLower.includes(String(meta.birthYear))) {
      birthGenderParts.push(String(meta.birthYear));
    }
    if (meta?.gender && !noteLower.includes(meta.gender.toLowerCase())) {
      birthGenderParts.push(meta.gender);
    }
    const extraBirthGender = birthGenderParts.join(' · ');

    const isInactiveSheetStatus =
      sheetStatus === 'Chuyển đi' ||
      sheetStatus === 'Ngưng sinh hoạt' ||
      sheetStatus === 'Qua đời' ||
      sheetStatus === 'Không sử dụng';

    const memberCode = getDisplayMemberCode(m.id, meta, m.note);
    const cleanNote = stripMemberCodeTag(m.note);
    const familyCode = meta?.familyCode?.trim();
    const homeCare = meta?.homeCareStatus?.trim();
    const address = meta?.address?.trim();

    const hasMeta = Boolean(
      baptismBadge ||
        extraBirthGender ||
        m.phone ||
        cleanNote ||
        familyCode ||
        homeCare ||
        address
    );

    return (
      <div
        title={statusLabel}
        onPointerDown={(e) => onPointerDown(e, m.id)}
        onPointerMove={onPointerMove}
        onPointerUp={onCancelLongPress}
        onPointerCancel={onCancelLongPress}
        onPointerLeave={onCancelLongPress}
        onClick={(e) => onClick(e, m)}
        className={`group rounded-xl p-2 sm:p-2.5 flex flex-col h-full gap-1 sm:gap-1.5 m3-transition active:scale-[0.98] min-w-0 overflow-hidden select-none shadow-sm ${
          dup ? 'bg-red-50 dark:bg-red-950/40 border-2 border-red-500' : 'bg-transparent'
        } ${canEdit || dup ? 'cursor-pointer' : ''} ${
          dup ? '' : checked && canEdit ? 'ring-2 ring-m3-primary/60' : statusFrameClass
        }`}
      >
        <div className="flex items-start justify-between gap-1 min-w-0 flex-1">
          <div className="flex items-start gap-1 min-w-0 flex-1">
            {isSelectionMode && canEdit && (
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onToggleSelect(m.id);
                }}
                className="mt-0.5 h-4 w-4 flex items-center justify-center shrink-0"
                aria-label={`Chọn ${m.fullName}`}
              >
                <input
                  type="checkbox"
                  checked={checked}
                  readOnly
                  className="h-3.5 w-3.5 rounded accent-[#4F6D5A] pointer-events-none"
                />
              </button>
            )}
            <div className="min-w-0 flex-1 space-y-0.5">
              <div
                className={`text-[0.8125rem] sm:text-[0.9375rem] font-bold leading-tight line-clamp-2 break-words min-w-0 m3-transition ${
                  status === 'left' || isInactiveSheetStatus
                    ? 'text-m3-error group-hover:opacity-85'
                    : 'text-m3-on-surface group-hover:text-m3-primary'
                }`}
                title={status === 'left' ? `${m.fullName} (Rời đi)` : m.fullName}
              >
                <span
                  className={`text-[0.6875rem] sm:text-xs font-medium mr-1 tabular-nums ${
                    status === 'left' || isInactiveSheetStatus
                      ? 'text-m3-error/75'
                      : 'text-m3-on-variant/75'
                  }`}
                >
                  {idx + 1}.
                </span>
                {m.fullName}
              </div>

              {(memberCode || isSecondary || isInactiveSheetStatus || (sheetStatus === 'Đang ở DS chính' && listScope === 'all')) && (
                <div className="flex items-center gap-1 flex-wrap min-w-0">
                  {memberCode && (
                    <span
                      title={`Mã định danh: ${memberCode}`}
                      className="inline-flex items-center rounded bg-m3-surface-high text-m3-on-variant border border-m3-outline-variant/60 px-1.5 py-[1px] font-mono text-[10px] font-semibold leading-none tracking-tight whitespace-nowrap shrink-0 tabular-nums"
                    >
                      {memberCode}
                    </span>
                  )}
                  {isInactiveSheetStatus ? (
                    <span className="inline-flex items-center rounded-full bg-rose-50 dark:bg-rose-950/40 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-800/70 px-1.5 py-[1px] text-[10px] font-semibold leading-none whitespace-nowrap shrink-0">
                      {sheetStatus}
                    </span>
                  ) : isSecondary ? (
                    <span
                      title="Danh sách phụ — không tính vào mẫu số điểm danh chính thức"
                      className="inline-flex items-center rounded-full bg-indigo-50 dark:bg-indigo-950/40 text-indigo-700 dark:text-indigo-300 border border-indigo-200 dark:border-indigo-800/70 px-1.5 py-[1px] text-[10px] font-semibold leading-none whitespace-nowrap shrink-0"
                    >
                      DS phụ
                    </span>
                  ) : sheetStatus === 'Đang ở DS chính' && listScope === 'all' ? (
                    <span className="inline-flex items-center rounded-full bg-emerald-50 dark:bg-emerald-950/40 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800/70 px-1.5 py-[1px] text-[10px] font-semibold leading-none whitespace-nowrap shrink-0">
                      DS chính
                    </span>
                  ) : null}
                </div>
              )}
            </div>
          </div>
        </div>

        <div className="pt-1.5 border-t border-m3-outline-variant/45 space-y-0.5 text-[0.6875rem] sm:text-xs text-m3-on-variant font-medium leading-tight min-w-0">
          <div
            className="flex items-center gap-1.5 flex-wrap min-w-0"
            title={`${m.group} · ${m.category}`}
          >
            <span className="truncate">
              {m.group} · {m.category}
            </span>
            {inDorm && <NsvBadge />}
            {(listScope === 'all' || listScope === 'star') && isStarAuxiliaryMember(m) && (
              <span
                title="Trẻ em / DS phụ — không tính vào mẫu số điểm danh chính thức"
                className="inline-flex items-center align-middle rounded-full bg-m3-surface-high text-m3-on-variant border border-m3-outline-variant/60 px-1.5 py-[1px] text-[10px] font-semibold leading-none tracking-tight whitespace-nowrap shrink-0"
              >
                Phụ
              </span>
            )}
          </div>
          {dup && (
            <div
              className="min-w-0 text-[0.65rem] font-bold leading-tight text-red-600 dark:text-red-400 break-words"
              title={
                describeDuplicate(dup) +
                (dup.strong ? ' (trùng cả năm sinh + giới tính)' : '')
              }
            >
              ⚠ {describeDuplicate(dup)}
            </div>
          )}

          {hasMeta && (
            <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-m3-on-surface/80 font-normal min-w-0 tabular-nums">
              {baptismBadge && (
                <span
                  className="inline-flex items-center align-middle rounded-full bg-sky-50 dark:bg-sky-950/40 border border-sky-200 dark:border-sky-800/70 px-1.5 py-[1px] text-[10px] font-semibold text-sky-800 dark:text-sky-200 leading-none tracking-tight whitespace-nowrap shrink-0"
                  title={
                    matchedBaptismSheet
                      ? `${baptismBadge.title} (từ ${matchedBaptismSheet})`
                      : baptismBadge.title
                  }
                >
                  {showMonthBaptismLabel && baptismBadge.monthLabel
                    ? baptismBadge.monthLabel
                    : baptismBadge.label}
                </span>
              )}
              {extraBirthGender && (
                <span className="truncate max-w-full" title={extraBirthGender}>
                  {extraBirthGender}
                </span>
              )}
              {m.phone && (
                <span className="truncate max-w-full" title={m.phone}>
                  {m.phone}
                </span>
              )}
              {homeCare && (
                <span
                  className="inline-flex items-center rounded bg-amber-50 dark:bg-amber-950/40 text-amber-800 dark:text-amber-300 border border-amber-200/80 dark:border-amber-800/60 px-1.5 py-[1px] text-[10px] font-medium leading-none whitespace-nowrap max-w-full truncate"
                  title={`Tư gia: ${homeCare}`}
                >
                  TG: {homeCare}
                </span>
              )}
              {familyCode && (
                <span className="text-[10px] text-m3-on-variant font-mono truncate max-w-full" title={`Mã gia đình: ${familyCode}`}>
                  GĐ: {familyCode}
                </span>
              )}
              {address && (
                <span className="text-[10.5px] text-m3-on-variant truncate min-w-0 max-w-full" title={`Địa chỉ: ${address}`}>
                  {address}
                </span>
              )}
              {cleanNote && (
                <span className="font-medium truncate min-w-0 max-w-full" title={cleanNote}>
                  {cleanNote}
                </span>
              )}
            </div>
          )}
        </div>
      </div>
    );
  }
);
MemberCard.displayName = 'MemberCard';
