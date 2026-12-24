import type {
  EducationLevel,
  Exam,
  ExamScheduleItem,
  ExamSession,
  ExamSite,
  ExamSiteMode,
  SbdConfig,
  Student,
  SubjectSiteRoomPlan,
} from '../types/exam';

export const SITE_MAIN = 'ĐIỂM TRƯỜNG CHÍNH - HỢP NHẤT' as const;
export const SITE_YEN_SON = 'PHÂN HIỆU YÊN SƠN' as const;
export const LEGACY_SITE_MAIN = 'ĐIỂM TRƯỜNG CHÍNH' as const;
export const ALL_SITES: ExamSite[] = [SITE_MAIN, SITE_YEN_SON];

export function normalizeSiteValue(raw?: string): ExamSite | '' {
  if (!raw) return '';
  if (raw === LEGACY_SITE_MAIN || raw === SITE_MAIN) return SITE_MAIN;
  if (raw === SITE_YEN_SON) return SITE_YEN_SON;
  return raw as ExamSite;
}

export const PRIMARY_SUBJECTS: string[] = [
  'Toán',
  'Tiếng Việt',
  'Tiếng Anh',
  'Tin học',
  'Khoa học',
  'Lịch sử và Địa lí',
  'Công nghệ',
  'Các môn học khác',
];

export const SECONDARY_SUBJECTS: string[] = [
  'Toán',
  'Ngữ văn',
  'Tiếng Anh',
  'Khoa học tự nhiên',
  'Lịch sử và Địa lí',
  'Giáo dục công dân',
  'Tin học',
  'Công nghệ',
  'Giáo dục thể chất',
  'Nghệ thuật',
  'Giáo dục địa phương',
  'Các môn học khác',
];

export function getPresetSubjectsForLevel(level: EducationLevel): string[] {
  if (level === 'Tiểu học') return PRIMARY_SUBJECTS;
  if (level === 'THCS') return SECONDARY_SUBJECTS;
  const merged = new Set([...PRIMARY_SUBJECTS, ...SECONDARY_SUBJECTS]);
  return Array.from(merged);
}

export function normalizeSessionLabel(session: string): 'Buổi sáng' | 'Buổi chiều' | 'Buổi tối' {
  const lower = (session || '').toLowerCase();
  if (lower.includes('chiều')) return 'Buổi chiều';
  if (lower.includes('tối')) return 'Buổi tối';
  return 'Buổi sáng';
}

export function getSitesForMode(mode: ExamSiteMode | undefined): ExamSite[] {
  if (mode === 'MAIN_ONLY') return [SITE_MAIN];
  if (mode === 'YEN_SON_ONLY') return [SITE_YEN_SON];
  return [SITE_MAIN, SITE_YEN_SON];
}

export function parseSiteValue(raw: string): ExamSite | 'INVALID' | '' {
  const trimmed = (raw || '').trim();
  if (!trimmed) return '';
  const norm = trimmed
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[-–—]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (
    norm === 'diem truong chinh hop nhat' ||
    norm === 'truong chinh hop nhat' ||
    norm === 'diem truong chinh' ||
    norm === 'truong chinh' ||
    norm === 'diem chinh' ||
    norm === 'co so chinh'
  ) {
    return SITE_MAIN;
  }
  if (
    norm === 'phan hieu yen son' ||
    norm === 'diem yen son' ||
    norm === 'yen son' ||
    norm === 'phan hieu'
  ) {
    return SITE_YEN_SON;
  }
  return 'INVALID';
}

export function parseLevelValue(raw: string): 'Tiểu học' | 'THCS' | '' {
  const trimmed = (raw || '').trim();
  if (!trimmed) return '';
  const norm = trimmed
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd');
  if (norm.includes('tieu hoc') || norm === 'th') return 'Tiểu học';
  if (norm.includes('thcs') || norm.includes('trung hoc co so')) return 'THCS';
  return '';
}

export function inferLevelFromClassName(className: string): 'Tiểu học' | 'THCS' | '' {
  const match = (className || '').trim().match(/^(\d+)/);
  if (!match) return '';
  const grade = Number(match[1]);
  if (grade >= 1 && grade <= 5) return 'Tiểu học';
  if (grade >= 6 && grade <= 9) return 'THCS';
  return '';
}

export function defaultSbdForSite(site: ExamSite, legacy?: SbdConfig): SbdConfig {
  if (site === SITE_MAIN) {
    return {
      prefix: legacy?.prefix ?? '',
      startNumber: legacy?.startNumber ?? 1,
      digitCount: legacy?.digitCount ?? 3,
      sortBy: legacy?.sortBy ?? 'name',
      confirmed: legacy?.confirmed ?? false,
      confirmedAt: legacy?.confirmedAt,
    };
  }
  return {
    prefix: '',
    startNumber: 101,
    digitCount: 3,
    sortBy: legacy?.sortBy ?? 'name',
    confirmed: false,
  };
}

export function normalizeExam(raw: Exam): Exam {
  const siteMode: ExamSiteMode = raw.siteMode ?? 'BOTH';
  const defaultSites = getSitesForMode(siteMode);

  const rawSubjects =
    raw.subjects && raw.subjects.length > 0
      ? raw.subjects.map((sub) => {
          const normalizedSites = Array.from(
            new Set(
              (sub.sites || []).map((s) =>
                (s as string) === LEGACY_SITE_MAIN ? SITE_MAIN : s
              )
            )
          ) as ExamSite[];
          return {
            ...sub,
            sites: normalizedSites.length > 0 ? normalizedSites : defaultSites,
          };
        })
      : [
          {
            id: `${raw.id}_sched_1`,
            subjectName: raw.subject || 'Toán',
            level: raw.level || 'THCS',
            grade: raw.grade || 'Tất cả',
            examDate: raw.examDate,
            session: normalizeSessionLabel(raw.session),
            startTime: raw.startTime || '07:30',
            durationMinutes: raw.durationMinutes || 90,
            sites: defaultSites,
            locationNote:
              siteMode === 'BOTH'
                ? 'Cả hai điểm thi'
                : defaultSites[0],
          },
        ];

  const subjects = rawSubjects;

  const rawSbdBySite = raw.sbdBySite as Record<string, SbdConfig> | undefined;
  const legacyMainSbd = rawSbdBySite?.[LEGACY_SITE_MAIN];
  const sbdBySite: Record<ExamSite, SbdConfig> = rawSbdBySite
    ? {
        [SITE_MAIN]:
          rawSbdBySite[SITE_MAIN] ??
          legacyMainSbd ??
          defaultSbdForSite(SITE_MAIN, raw.sbdConfig),
        [SITE_YEN_SON]:
          rawSbdBySite[SITE_YEN_SON] ?? defaultSbdForSite(SITE_YEN_SON, raw.sbdConfig),
      }
    : {
        [SITE_MAIN]: defaultSbdForSite(SITE_MAIN, raw.sbdConfig),
        [SITE_YEN_SON]: defaultSbdForSite(SITE_YEN_SON),
      };

  const roomPlans: Record<string, SubjectSiteRoomPlan> = {};
  for (const [key, plan] of Object.entries(raw.roomPlans ?? {})) {
    const normalizedSite = normalizeSiteValue(plan.site) || SITE_MAIN;
    const normalizedKey =
      (plan.site as string) === LEGACY_SITE_MAIN || key.endsWith(`__${LEGACY_SITE_MAIN}`)
        ? `${plan.scheduleId}__${SITE_MAIN}`
        : key;
    if (!roomPlans[normalizedKey] || (plan.site as string) === SITE_MAIN) {
      roomPlans[normalizedKey] = {
        ...plan,
        id: normalizedKey,
        site: normalizedSite,
      };
    }
  }

  // Legacy migration: if old exam had rooms without roomPlans, map into first schedule & MAIN site
  if (Object.keys(roomPlans).length === 0 && raw.roomConfig?.rooms?.length > 0 && subjects[0]) {
    const planKey = `${subjects[0].id}__${SITE_MAIN}`;
    roomPlans[planKey] = {
      id: planKey,
      scheduleId: subjects[0].id,
      site: SITE_MAIN,
      method: raw.roomConfig.method,
      roomCount: raw.roomConfig.roomCount,
      maxPerRoom: raw.roomConfig.maxPerRoom,
      roomPrefix: raw.roomConfig.roomPrefix,
      rooms: raw.roomConfig.rooms,
      assignments: {},
      locked: raw.roomConfig.locked,
      lockedAt: raw.roomConfig.lockedAt,
    };
  }

  const normalizedLocation =
    raw.location && raw.location.includes(LEGACY_SITE_MAIN) && !raw.location.includes(SITE_MAIN)
      ? raw.location.replace(LEGACY_SITE_MAIN, SITE_MAIN)
      : raw.location;

  return {
    ...raw,
    location: normalizedLocation,
    organizationMode: raw.organizationMode ?? (subjects.length > 1 ? 'school_wide' : 'single'),
    siteMode,
    subjects,
    sbdBySite,
    roomPlans,
  };
}

export function formatScheduleSubjectLabel(sub: Pick<ExamScheduleItem, 'subjectName' | 'level'>): string {
  if (sub.level && sub.level !== 'Cả hai') {
    return `${sub.subjectName} (${sub.level})`;
  }
  return sub.subjectName;
}

export function formatExamSubjectsList(exam: Pick<Exam, 'subjects' | 'subject'>): string {
  const list = exam.subjects ?? [];
  if (list.length === 0) return (exam.subject || '').trim();
  const labels: string[] = [];
  const seen = new Set<string>();
  for (const sub of list) {
    const label = (sub.subjectName || '').trim();
    if (!label) continue;
    const key = label.toLocaleLowerCase('vi');
    if (!seen.has(key)) {
      seen.add(key);
      labels.push(label);
    }
  }
  return labels.join(', ');
}

export function getPlanKey(scheduleId: string, site: ExamSite): string {
  return `${scheduleId}__${site}`;
}

export function getStudentsForScheduleAndSite(
  students: Student[],
  schedule: ExamScheduleItem,
  site: ExamSite,
  filterByGrade = true
): Student[] {
  const siteStudents = students.filter((s) => (s.site || '') === site);
  if (!filterByGrade) return siteStudents;

  const gradeStr = (schedule.grade || '').trim();
  if (
    !gradeStr ||
    gradeStr.toLowerCase().includes('tất cả') ||
    gradeStr.toLowerCase().includes('toàn')
  ) {
    // Still check level if schedule is strictly Tiểu học or THCS and students have level
    if (schedule.level === 'Cả hai') return siteStudents;
    return siteStudents.filter((s) => {
      const stuLevel = s.level || inferLevelFromClassName(s.className);
      return !stuLevel || stuLevel === schedule.level;
    });
  }

  const gradeNumbers = gradeStr.match(/\d+/g);
  if (!gradeNumbers || gradeNumbers.length === 0) {
    return siteStudents;
  }

  const allowedGrades = new Set(gradeNumbers);
  return siteStudents.filter((s) => {
    const clsMatch = (s.className || '').trim().match(/^(\d+)/);
    if (!clsMatch) return true; // Keep if class name has no grade prefix
    return allowedGrades.has(clsMatch[1]);
  });
}

function timeToMinutes(hhmm: string): number {
  const parts = (hhmm || '07:30').split(':');
  const h = Number(parts[0]) || 0;
  const m = Number(parts[1]) || 0;
  return h * 60 + m;
}

export interface ScheduleConflict {
  scheduleA: ExamScheduleItem;
  scheduleB: ExamScheduleItem;
  site: ExamSite;
  overlappingRooms: string[];
  message: string;
}

export function detectScheduleRoomConflicts(exam: Exam): ScheduleConflict[] {
  const normalized = normalizeExam(exam);
  const subjects = normalized.subjects || [];
  const plans = normalized.roomPlans || {};
  const conflicts: ScheduleConflict[] = [];

  for (let i = 0; i < subjects.length; i++) {
    for (let j = i + 1; j < subjects.length; j++) {
      const a = subjects[i];
      const b = subjects[j];
      if (!a.examDate || !b.examDate || a.examDate !== b.examDate) continue;

      const aStart = timeToMinutes(a.startTime);
      const aEnd = aStart + (Number(a.durationMinutes) || 60);
      const bStart = timeToMinutes(b.startTime);
      const bEnd = bStart + (Number(b.durationMinutes) || 60);

      const timeOverlaps = aStart < bEnd && bStart < aEnd;
      if (!timeOverlaps) continue;

      const sharedSites = a.sites.filter((s) => b.sites.includes(s));
      const disjointLevels =
        (a.level === 'Tiểu học' && b.level === 'THCS') ||
        (a.level === 'THCS' && b.level === 'Tiểu học');

      for (const site of sharedSites) {
        const planA = plans[getPlanKey(a.id, site)];
        const planB = plans[getPlanKey(b.id, site)];
        const roomNamesA = new Set((planA?.rooms || []).map((r) => r.name.trim().toLowerCase()));
        const overlappingRooms = (planB?.rooms || [])
          .filter((r) => roomNamesA.has(r.name.trim().toLowerCase()))
          .map((r) => r.name);

        if (disjointLevels && overlappingRooms.length === 0) {
          continue;
        }

        const labelA = formatScheduleSubjectLabel(a);
        const labelB = formatScheduleSubjectLabel(b);

        const message =
          overlappingRooms.length > 0
            ? `Cảnh báo trùng phòng tại ${site}: ${overlappingRooms.join(', ')} được phân công cho cả "${labelA}" và "${labelB}" vào ${a.examDate} (${a.startTime}).`
            : `Cảnh báo trùng giờ thi tại ${site}: "${labelA}" (${a.startTime}) và "${labelB}" (${b.startTime}) thi trùng khung giờ ngày ${a.examDate}.`;

        conflicts.push({
          scheduleA: a,
          scheduleB: b,
          site,
          overlappingRooms,
          message,
        });
      }
    }
  }

  return conflicts;
}

export function computeEndTime(startTime: string, durationMinutes: number): string {
  const total = timeToMinutes(startTime) + (Number(durationMinutes) || 60);
  const h = Math.floor(total / 60) % 24;
  const m = total % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
}
