import { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Lock,
  RefreshCw,
  Unlock,
} from 'lucide-react';
import type {
  Exam,
  ExamRoom,
  ExamSite,
  RoomConfig,
  RoomSplitMethod,
  Student,
  SubjectSiteRoomPlan,
} from '../types/exam';
import {
  assignRoomsForSubjectSite,
  formatDateVN,
  sortStudentsBySbd,
  verifyPlanIntegrity,
} from '../utils/examAlgorithms';
import {
  detectScheduleRoomConflicts,
  formatScheduleSubjectLabel,
  getPlanKey,
  getStudentsForScheduleAndSite,
  normalizeExam,
  normalizeSessionLabel,
  SITE_MAIN,
  SITE_YEN_SON,
} from '../utils/examDefaults';
import { ConfirmDialog } from './ConfirmDialog';

interface RoomsPageProps {
  exam: Exam | null;
  students: Student[];
  onSaveRoomPlan: (
    plan: SubjectSiteRoomPlan,
    legacySync?: { roomConfig: RoomConfig; students: Student[] }
  ) => Promise<void>;
}

const METHOD_LABELS: { value: RoomSplitMethod; label: string }[] = [
  { value: 'by_max_capacity', label: 'Chia theo số thí sinh tối đa / phòng' },
  { value: 'by_count', label: 'Chia tự động theo tổng số phòng thi' },
  { value: 'by_sbd', label: 'Chia theo danh sách số báo danh' },
  { value: 'by_class', label: 'Chia theo lớp học' },
  { value: 'random', label: 'Chia ngẫu nhiên (trộn thí sinh)' },
];

export function RoomsPage({ exam, students, onSaveRoomPlan }: RoomsPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const subjects = normalizedExam?.subjects ?? [];

  const [selectedScheduleId, setSelectedScheduleId] = useState<string>('');
  const [selectedSite, setSelectedSite] = useState<ExamSite>(SITE_MAIN);
  const [includeAllSiteStudents, setIncludeAllSiteStudents] = useState(false);

  const [method, setMethod] = useState<RoomSplitMethod>('by_max_capacity');
  const [roomCount, setRoomCount] = useState(4);
  const [maxPerRoom, setMaxPerRoom] = useState(20);
  const [roomPrefix, setRoomPrefix] = useState('Phòng');
  const [rooms, setRooms] = useState<ExamRoom[]>([]);
  const [assignments, setAssignments] = useState<Record<string, string>>({});
  const [selectedRoomFilter, setSelectedRoomFilter] = useState('ALL');
  const [errorMsg, setErrorMsg] = useState('');
  const [unlockWarningOpen, setUnlockWarningOpen] = useState(false);

  // Sync schedule selection when exam changes
  useEffect(() => {
    if (!normalizedExam || subjects.length === 0) {
      setSelectedScheduleId('');
      return;
    }
    if (!selectedScheduleId || !subjects.some((s) => s.id === selectedScheduleId)) {
      setSelectedScheduleId(subjects[0].id);
    }
  }, [normalizedExam?.id, subjects.length]);

  const selectedSchedule = useMemo(
    () => subjects.find((s) => s.id === selectedScheduleId) ?? subjects[0] ?? null,
    [subjects, selectedScheduleId]
  );

  // Sync site selection when schedule changes
  useEffect(() => {
    if (!selectedSchedule) return;
    const availableSites = selectedSchedule.sites.length > 0 ? selectedSchedule.sites : [SITE_MAIN];
    if (!availableSites.includes(selectedSite)) {
      setSelectedSite(availableSites[0]);
    }
  }, [selectedSchedule?.id]);

  const eligibleStudents = useMemo(() => {
    if (!selectedSchedule) return [];
    return sortStudentsBySbd(
      getStudentsForScheduleAndSite(
        students,
        selectedSchedule,
        selectedSite,
        !includeAllSiteStudents
      )
    );
  }, [students, selectedSchedule, selectedSite, includeAllSiteStudents]);

  const planKey = selectedSchedule ? getPlanKey(selectedSchedule.id, selectedSite) : '';
  const savedPlan = planKey ? normalizedExam?.roomPlans?.[planKey] : undefined;

  // Load saved plan or sensible defaults whenever schedule/site/savedPlan changes
  useEffect(() => {
    if (!selectedSchedule) return;
    if (savedPlan) {
      setMethod(savedPlan.method);
      setRoomCount(savedPlan.roomCount);
      setMaxPerRoom(savedPlan.maxPerRoom);
      setRoomPrefix(savedPlan.roomPrefix);
      setRooms(savedPlan.rooms);
      setAssignments(savedPlan.assignments);
    } else {
      const defMax = 20;
      const count = eligibleStudents.length;
      setMethod('by_max_capacity');
      setMaxPerRoom(defMax);
      setRoomCount(Math.max(1, Math.ceil(count / defMax)));
      setRoomPrefix(selectedSite === SITE_MAIN ? 'Phòng' : 'Phòng YS');
      setRooms([]);
      setAssignments({});
    }
    setErrorMsg('');
    setSelectedRoomFilter('ALL');
  }, [normalizedExam?.id, selectedSchedule?.id, selectedSite, savedPlan]);

  const isLocked = Boolean(savedPlan?.locked);

  const currentPlanObject: SubjectSiteRoomPlan | undefined = useMemo(() => {
    if (!selectedSchedule) return undefined;
    return {
      id: planKey,
      scheduleId: selectedSchedule.id,
      site: selectedSite,
      method,
      roomCount,
      maxPerRoom,
      roomPrefix,
      rooms,
      assignments,
      locked: isLocked,
      lockedAt: savedPlan?.lockedAt,
    };
  }, [
    selectedSchedule,
    planKey,
    selectedSite,
    method,
    roomCount,
    maxPerRoom,
    roomPrefix,
    rooms,
    assignments,
    isLocked,
    savedPlan?.lockedAt,
  ]);

  const integrity = useMemo(
    () => verifyPlanIntegrity(eligibleStudents, currentPlanObject),
    [eligibleStudents, currentPlanObject]
  );

  const roomStats = useMemo(() => {
    const map: Record<string, number> = {};
    for (const r of rooms) map[r.id] = 0;
    for (const s of eligibleStudents) {
      const rId = assignments[s.id];
      if (rId && map[rId] !== undefined) {
        map[rId] += 1;
      }
    }
    return map;
  }, [rooms, eligibleStudents, assignments]);

  const filteredStudents = useMemo(() => {
    if (selectedRoomFilter === 'ALL') return eligibleStudents;
    return eligibleStudents.filter((s) => assignments[s.id] === selectedRoomFilter);
  }, [eligibleStudents, selectedRoomFilter, assignments]);

  const scheduleConflicts = useMemo(
    () => (normalizedExam ? detectScheduleRoomConflicts(normalizedExam) : []),
    [normalizedExam]
  );

  const missingSiteCount = useMemo(
    () => students.filter((s) => !s.site).length,
    [students]
  );

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">Vui lòng chọn kỳ thi trước khi chia phòng thi.</p>
      </div>
    );
  }

  if (students.length === 0) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa có thí sinh để chia phòng</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng tải danh sách học sinh lên trước khi thực hiện chia phòng thi.
        </p>
      </div>
    );
  }

  const buildLegacySyncIfFirstSchedule = (plan: SubjectSiteRoomPlan) => {
    const firstSched = subjects[0];
    if (!firstSched || plan.scheduleId !== firstSched.id) return undefined;
    const roomNameById = new Map(plan.rooms.map((r) => [r.id, r.name]));
    const updatedStudents = students.map((s) => {
      if (s.site !== plan.site) return s;
      const rId = plan.assignments[s.id] || '';
      return {
        ...s,
        roomId: rId,
        roomName: roomNameById.get(rId) || '',
      };
    });
    return {
      roomConfig: {
        method: plan.method,
        roomCount: plan.roomCount,
        maxPerRoom: plan.maxPerRoom,
        roomPrefix: plan.roomPrefix,
        rooms: plan.rooms,
        locked: plan.locked,
        lockedAt: plan.lockedAt,
      },
      students: updatedStudents,
    };
  };

  const handleAutoSplit = async () => {
    if (!selectedSchedule) return;
    setErrorMsg('');
    if (eligibleStudents.length === 0) {
      setErrorMsg(
        `Không có thí sinh nào thuộc ${selectedSite} phù hợp với môn "${selectedSchedule.subjectName}" (Khối ${selectedSchedule.grade}).`
      );
      return;
    }

    try {
      const effectiveRoomCount =
        method === 'by_max_capacity'
          ? Math.max(1, Math.ceil(eligibleStudents.length / Math.max(1, maxPerRoom)))
          : roomCount;

      const plan = assignRoomsForSubjectSite(eligibleStudents, selectedSchedule.id, selectedSite, {
        method,
        roomCount: effectiveRoomCount,
        maxPerRoom,
        roomPrefix: roomPrefix.trim() || (selectedSite === SITE_MAIN ? 'Phòng' : 'Phòng YS'),
        rooms,
      });

      setRooms(plan.rooms);
      setAssignments(plan.assignments);
      setRoomCount(plan.roomCount);

      await onSaveRoomPlan(plan, buildLegacySyncIfFirstSchedule(plan));
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Không thể chia phòng thi.');
    }
  };

  const handleMoveStudentRoom = async (studentId: string, targetRoomId: string) => {
    if (!selectedSchedule || isLocked) return;
    const targetRoom = rooms.find((r) => r.id === targetRoomId);
    if (!targetRoom) return;

    const currentInTarget = eligibleStudents.filter(
      (s) => assignments[s.id] === targetRoomId
    ).length;
    if (currentInTarget >= targetRoom.capacity) {
      setErrorMsg(
        `Phòng "${targetRoom.name}" đã đạt sức chứa tối đa (${targetRoom.capacity} thí sinh).`
      );
      return;
    }

    setErrorMsg('');
    const nextAssignments = {
      ...assignments,
      [studentId]: targetRoomId,
    };
    setAssignments(nextAssignments);

    const nextPlan: SubjectSiteRoomPlan = {
      id: planKey,
      scheduleId: selectedSchedule.id,
      site: selectedSite,
      method,
      roomCount: rooms.length,
      maxPerRoom,
      roomPrefix,
      rooms,
      assignments: nextAssignments,
      locked: false,
    };
    await onSaveRoomPlan(nextPlan, buildLegacySyncIfFirstSchedule(nextPlan));
  };

  const handleUpdateRoomMeta = async (
    roomId: string,
    patch: Partial<Pick<ExamRoom, 'name' | 'capacity' | 'proctor1' | 'proctor2'>>
  ) => {
    if (!selectedSchedule) return;
    const nextRooms = rooms.map((r) => (r.id === roomId ? { ...r, ...patch } : r));
    setRooms(nextRooms);

    const nextPlan: SubjectSiteRoomPlan = {
      id: planKey,
      scheduleId: selectedSchedule.id,
      site: selectedSite,
      method,
      roomCount: nextRooms.length,
      maxPerRoom,
      roomPrefix,
      rooms: nextRooms,
      assignments,
      locked: isLocked,
      lockedAt: savedPlan?.lockedAt,
    };
    await onSaveRoomPlan(nextPlan, buildLegacySyncIfFirstSchedule(nextPlan));
  };

  const handleToggleLock = async (lockState: boolean) => {
    if (!selectedSchedule) return;
    const nextPlan: SubjectSiteRoomPlan = {
      id: planKey,
      scheduleId: selectedSchedule.id,
      site: selectedSite,
      method,
      roomCount: rooms.length,
      maxPerRoom,
      roomPrefix,
      rooms,
      assignments,
      locked: lockState,
      lockedAt: lockState ? new Date().toISOString() : undefined,
    };
    await onSaveRoomPlan(nextPlan, buildLegacySyncIfFirstSchedule(nextPlan));
  };

  return (
    <div className="space-y-6">
      {/* Subject / Schedule & Site Selector */}
      <div className="rounded-lg border border-slate-200 bg-white p-5">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Chia phòng thi theo môn thi, buổi thi và điểm thi
            </h2>
            <p className="mt-0.5 text-sm text-slate-500">
              Kỳ thi: <strong className="text-slate-800">{normalizedExam.name}</strong> · Thí sinh
              giữa hai điểm thi được chia phòng độc lập hoàn toàn.
            </p>
          </div>

          <div className="flex items-center gap-2">
            {isLocked ? (
              <>
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
                  <Lock className="h-3.5 w-3.5" />
                  Đã khóa phòng môn &amp; điểm thi này
                </span>
                <button
                  type="button"
                  onClick={() => setUnlockWarningOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-medium text-amber-800 hover:bg-amber-100 whitespace-nowrap shrink-0"
                >
                  <Unlock className="h-3.5 w-3.5" />
                  Mở khóa để chia lại
                </button>
              </>
            ) : (
              rooms.length > 0 &&
              integrity.isComplete && (
                <button
                  type="button"
                  onClick={() => handleToggleLock(true)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-emerald-700 bg-emerald-700 px-3.5 py-2 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap shrink-0"
                >
                  <Lock className="h-3.5 w-3.5" />
                  Xác nhận &amp; Khóa phòng thi
                </button>
              )
            )}
          </div>
        </div>

        {/* Step-by-step Subject + Site Controls */}
        <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-3">
          <div>
            <label className="block text-xs font-medium text-slate-700">
              1. Chọn môn thi &amp; lịch thi
            </label>
            <select
              value={selectedSchedule?.id || ''}
              onChange={(e) => setSelectedScheduleId(e.target.value)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-blue-800 focus:outline-none"
            >
              {subjects.map((sub, idx) => (
                <option key={sub.id} value={sub.id}>
                  {idx + 1}. {formatScheduleSubjectLabel(sub)} — {formatDateVN(sub.examDate)} (
                  {normalizeSessionLabel(sub.session)}) · Khối {sub.grade}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">2. Chọn điểm thi</label>
            <select
              value={selectedSite}
              onChange={(e) => setSelectedSite(e.target.value as ExamSite)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-blue-800 focus:outline-none"
            >
              {(selectedSchedule?.sites || [SITE_MAIN, SITE_YEN_SON]).map((site) => (
                <option key={site} value={site}>
                  {site} ({students.filter((s) => s.site === site).length} TS)
                </option>
              ))}
            </select>
          </div>

          <div className="flex flex-col justify-end">
            {selectedSchedule && (
              <div className="rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-700">
                <div>
                  Ngày: <strong className="font-mono-num">{formatDateVN(selectedSchedule.examDate)}</strong>{' '}
                  · {normalizeSessionLabel(selectedSchedule.session)} ({selectedSchedule.startTime}) ·{' '}
                  {selectedSchedule.durationMinutes} phút
                </div>
                <label className="mt-1.5 inline-flex items-center gap-1.5 text-[11px] text-slate-600 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={includeAllSiteStudents}
                    onChange={(e) => setIncludeAllSiteStudents(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-slate-300"
                  />
                  Bao gồm tất cả thí sinh tại điểm thi (không lọc theo khối lớp)
                </label>
              </div>
            )}
          </div>
        </div>

        {/* Progress overview across all (subject, site) pairs */}
        <div className="mt-4 flex flex-wrap gap-2 border-t border-slate-100 pt-3">
          {subjects.map((sub) =>
            sub.sites.map((site) => {
              const pKey = getPlanKey(sub.id, site);
              const plan = normalizedExam.roomPlans?.[pKey];
              const isCurrent = sub.id === selectedSchedule?.id && site === selectedSite;
              const shortSite = site === SITE_MAIN ? 'Trường chính - Hợp nhất' : 'Yên Sơn';
              return (
                <button
                  key={pKey}
                  type="button"
                  onClick={() => {
                    setSelectedScheduleId(sub.id);
                    setSelectedSite(site);
                  }}
                  className={`rounded-md border px-2.5 py-1.5 text-left text-[11px] transition-colors ${
                    isCurrent
                      ? 'border-blue-900 bg-blue-50 text-blue-950 font-semibold'
                      : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span>
                    {formatScheduleSubjectLabel(sub)} · {shortSite}
                  </span>{' '}
                  {plan && plan.rooms.length > 0 ? (
                    <span className="font-mono-num text-emerald-700">
                      ({plan.rooms.length}P)
                    </span>
                  ) : (
                    <span className="text-slate-400">(Chưa chia)</span>
                  )}
                </button>
              );
            })
          )}
        </div>

        {missingSiteCount > 0 && (
          <div className="mt-3 flex items-start gap-2 rounded-md border border-amber-300 bg-amber-50 px-3.5 py-2 text-xs text-amber-900">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" />
            <span>
              Có <strong>{missingSiteCount}</strong> thí sinh chưa được gán Điểm thi nên sẽ không
              nằm trong danh sách chia phòng.
            </span>
          </div>
        )}

        {scheduleConflicts.length > 0 && (
          <div className="mt-3 space-y-1 rounded-md border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-900">
            <div className="flex items-center gap-1.5 font-semibold">
              <AlertTriangle className="h-4 w-4 text-amber-700" />
              Cảnh báo trùng lịch / trùng phòng thi:
            </div>
            {scheduleConflicts.map((c, i) => (
              <div key={i}>• {c.message}</div>
            ))}
          </div>
        )}

        {/* Room Split Parameters */}
        <div className="mt-4 grid grid-cols-1 gap-4 border-t border-slate-100 pt-4 sm:grid-cols-2 lg:grid-cols-4">
          <div>
            <label className="block text-xs font-medium text-slate-700">Phương thức chia phòng</label>
            <select
              disabled={isLocked}
              value={method}
              onChange={(e) => setMethod(e.target.value as RoomSplitMethod)}
              className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
            >
              {METHOD_LABELS.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">
              Số thí sinh tối đa / phòng
            </label>
            <input
              type="number"
              min={1}
              max={200}
              disabled={isLocked}
              value={maxPerRoom}
              onChange={(e) => {
                const cap = Math.max(1, Number(e.target.value) || 20);
                setMaxPerRoom(cap);
                if (method === 'by_max_capacity') {
                  setRoomCount(Math.max(1, Math.ceil(eligibleStudents.length / cap)));
                }
              }}
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Tổng số phòng thi</label>
            <input
              type="number"
              min={1}
              max={100}
              disabled={isLocked || method === 'by_max_capacity'}
              value={
                method === 'by_max_capacity'
                  ? Math.max(1, Math.ceil(eligibleStudents.length / Math.max(1, maxPerRoom)))
                  : roomCount
              }
              onChange={(e) => setRoomCount(Math.max(1, Number(e.target.value) || 1))}
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700">Tên / Mã phòng tiền tố</label>
            <input
              type="text"
              disabled={isLocked}
              value={roomPrefix}
              onChange={(e) => setRoomPrefix(e.target.value)}
              placeholder={selectedSite === SITE_MAIN ? 'Ví dụ: Phòng' : 'Ví dụ: Phòng YS'}
              className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-sm disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
            />
          </div>
        </div>

        {errorMsg && (
          <div className="mt-4 flex items-center gap-2 rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-medium text-red-700">
            <AlertCircle className="h-4 w-4 shrink-0" />
            <span>{errorMsg}</span>
          </div>
        )}

        {!isLocked && (
          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-4">
            <div className="text-xs text-slate-600">
              {integrity.isComplete ? (
                <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
                  <CheckCircle2 className="h-4 w-4" />
                  Đã phân bổ đủ {integrity.assignedCount}/{integrity.totalStudents} thí sinh tại{' '}
                  {selectedSite}, không trùng phòng, không vượt sức chứa.
                </span>
              ) : (
                <span>
                  Thí sinh đủ điều kiện tại <strong>{selectedSite}</strong>:{' '}
                  <strong className="font-mono-num text-slate-900">{eligibleStudents.length}</strong>{' '}
                  thí sinh.
                </span>
              )}
            </div>

            <button
              type="button"
              onClick={handleAutoSplit}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-4 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              {rooms.length > 0 ? 'Chia lại phòng tự động' : 'Chia phòng tự động'}
            </button>
          </div>
        )}
      </div>

      {/* Room Cards Summary & Proctor Setup */}
      {rooms.length > 0 && (
        <div className="rounded-lg border border-slate-200 bg-white p-5">
          <h3 className="text-sm font-semibold text-slate-900">
            Thông tin phòng thi và cán bộ coi thi — {selectedSchedule?.subjectName} ({selectedSite})
          </h3>
          <div className="mt-3 overflow-x-auto">
            <table className="w-full text-left text-xs">
              <thead className="border-b border-slate-200 bg-slate-50 font-medium text-slate-600">
                <tr>
                  <th className="px-3 py-2">Tên / Mã phòng</th>
                  <th className="px-3 py-2 text-center">Sĩ số / Tối đa</th>
                  <th className="px-3 py-2">Cán bộ coi thi thứ nhất</th>
                  <th className="px-3 py-2">Cán bộ coi thi thứ hai</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {rooms.map((room) => {
                  const count = roomStats[room.id] || 0;
                  return (
                    <tr key={room.id}>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          disabled={isLocked}
                          value={room.name}
                          onChange={(e) => handleUpdateRoomMeta(room.id, { name: e.target.value })}
                          className="w-40 rounded border border-slate-300 px-2 py-1 text-xs font-medium disabled:bg-slate-100"
                        />
                      </td>
                      <td className="px-3 py-2 text-center font-mono-num">
                        <span
                          className={
                            count > room.capacity
                              ? 'font-semibold text-red-700'
                              : 'font-semibold text-slate-900'
                          }
                        >
                          {count}
                        </span>{' '}
                        / {room.capacity}
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          value={room.proctor1}
                          onChange={(e) =>
                            handleUpdateRoomMeta(room.id, { proctor1: e.target.value })
                          }
                          placeholder="Họ tên CBCT 1"
                          className="w-full min-w-[160px] rounded border border-slate-300 px-2 py-1 text-xs"
                        />
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          value={room.proctor2}
                          onChange={(e) =>
                            handleUpdateRoomMeta(room.id, { proctor2: e.target.value })
                          }
                          placeholder="Họ tên CBCT 2"
                          className="w-full min-w-[160px] rounded border border-slate-300 px-2 py-1 text-xs"
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Assigned Students Table */}
      {rooms.length > 0 && (
        <div className="rounded-lg border border-slate-200 bg-white">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-5 py-3">
            <h3 className="text-sm font-semibold text-slate-900">
              Danh sách thí sinh theo phòng ({filteredStudents.length} thí sinh · {selectedSite})
            </h3>
            <select
              value={selectedRoomFilter}
              onChange={(e) => setSelectedRoomFilter(e.target.value)}
              className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL">Tất cả các phòng ({eligibleStudents.length})</option>
              {rooms.map((r) => (
                <option key={r.id} value={r.id}>
                  {r.name} ({roomStats[r.id] || 0}/{r.capacity})
                </option>
              ))}
            </select>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                <tr>
                  <th className="px-4 py-2.5 text-center">STT</th>
                  <th className="px-4 py-2.5">Số báo danh</th>
                  <th className="px-4 py-2.5">Họ và tên</th>
                  <th className="px-4 py-2.5">Ngày sinh</th>
                  <th className="px-4 py-2.5">Lớp</th>
                  <th className="px-4 py-2.5">Điểm thi</th>
                  <th className="px-4 py-2.5">Phòng thi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredStudents.map((stu, idx) => {
                  const assignedRoomId = assignments[stu.id] || '';
                  const assignedRoomName =
                    rooms.find((r) => r.id === assignedRoomId)?.name || 'Chưa xếp';
                  return (
                    <tr key={stu.id} className="hover:bg-slate-50/70">
                      <td className="px-4 py-2 text-center font-mono-num text-xs text-slate-500">
                        {idx + 1}
                      </td>
                      <td className="px-4 py-2 font-mono-num text-xs font-semibold text-blue-900">
                        {stu.sbd || '—'}
                      </td>
                      <td className="px-4 py-2 font-medium text-slate-900">{stu.fullName}</td>
                      <td className="px-4 py-2 font-mono-num text-xs text-slate-700">
                        {stu.dob || '—'}
                      </td>
                      <td className="px-4 py-2 text-xs text-slate-700">{stu.className || '—'}</td>
                      <td className="px-4 py-2 text-xs text-slate-600">{stu.site}</td>
                      <td className="px-4 py-2">
                        {isLocked ? (
                          <span className="text-xs font-medium text-slate-900">
                            {assignedRoomName}
                          </span>
                        ) : (
                          <select
                            value={assignedRoomId}
                            onChange={(e) => handleMoveStudentRoom(stu.id, e.target.value)}
                            className="rounded border border-slate-300 bg-white px-2 py-1 text-xs font-medium text-slate-800"
                          >
                            <option value="">-- Chưa xếp --</option>
                            {rooms.map((r) => (
                              <option key={r.id} value={r.id}>
                                {r.name} ({roomStats[r.id] || 0}/{r.capacity})
                              </option>
                            ))}
                          </select>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      <ConfirmDialog
        open={unlockWarningOpen}
        title="Mở khóa kết quả chia phòng thi"
        description={`Kết quả chia phòng môn "${selectedSchedule?.subjectName}" tại ${selectedSite} đã được khóa. Mở khóa cho phép bạn chuyển phòng thí sinh hoặc chia lại phòng. Bạn có chắc chắn muốn mở khóa?`}
        confirmLabel="Mở khóa"
        onCancel={() => setUnlockWarningOpen(false)}
        onConfirm={async () => {
          setUnlockWarningOpen(false);
          await handleToggleLock(false);
        }}
      />
    </div>
  );
}
