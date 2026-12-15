import type {
  ExamRoom,
  ExamSite,
  RoomConfig,
  RoomSplitMethod,
  SbdConfig,
  SbdSortMode,
  Student,
  SubjectSiteRoomPlan,
} from '../types/exam';
import { getPlanKey, SITE_MAIN } from './examDefaults';

export function formatDateVN(isoOrStr: string): string {
  if (!isoOrStr) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(isoOrStr)) {
    const [y, m, d] = isoOrStr.split('-');
    return `${d}/${m}/${y}`;
  }
  return isoOrStr;
}

export function extractBirthYear(dob: string): string {
  const trimmed = (dob || '').trim();
  if (!trimmed) return '';
  const match = trimmed.match(/(19|20)\d{2}/);
  return match ? match[0] : trimmed;
}

export function splitVietnameseName(fullName: string): { firstName: string; restName: string } {
  const parts = fullName.trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return { firstName: '', restName: '' };
  if (parts.length === 1) return { firstName: parts[0], restName: '' };
  const firstName = parts[parts.length - 1];
  const restName = parts.slice(0, parts.length - 1).join(' ');
  return { firstName, restName };
}

export function compareVietnameseNames(a: string, b: string): number {
  const pa = splitVietnameseName(a);
  const pb = splitVietnameseName(b);
  const cmpFirst = pa.firstName.localeCompare(pb.firstName, 'vi', { sensitivity: 'base' });
  if (cmpFirst !== 0) return cmpFirst;
  const cmpRest = pa.restName.localeCompare(pb.restName, 'vi', { sensitivity: 'base' });
  if (cmpRest !== 0) return cmpRest;
  return a.localeCompare(b, 'vi', { sensitivity: 'base' });
}

export function sortStudentsForSbd(students: Student[], mode: SbdSortMode): Student[] {
  const copy = [...students];
  if (mode === 'original') {
    return copy.sort((a, b) => a.originalOrder - b.originalOrder);
  }
  if (mode === 'name') {
    return copy.sort((a, b) => {
      const cmp = compareVietnameseNames(a.fullName, b.fullName);
      return cmp !== 0 ? cmp : a.originalOrder - b.originalOrder;
    });
  }
  return copy.sort((a, b) => {
    const cmpClass = (a.className || '').localeCompare(b.className || '', 'vi', {
      numeric: true,
      sensitivity: 'base',
    });
    if (cmpClass !== 0) return cmpClass;
    const cmpName = compareVietnameseNames(a.fullName, b.fullName);
    return cmpName !== 0 ? cmpName : a.originalOrder - b.originalOrder;
  });
}

export function generateSbdPreview(
  students: Student[],
  config: SbdConfig,
  forbiddenCodes: Set<string> = new Set()
): { students: Student[]; duplicateCount: number } {
  const sorted = sortStudentsForSbd(students, config.sortBy);
  const prefix = config.prefix ?? '';
  const start = Math.max(1, Number(config.startNumber) || 1);
  const digits = Math.max(1, Math.min(8, Number(config.digitCount) || 3));

  const used = new Set<string>(forbiddenCodes);
  let duplicateCount = 0;

  const updated = sorted.map((student, idx) => {
    let num = start + idx;
    let code = `${prefix}${String(num).padStart(digits, '0')}`;
    while (used.has(code)) {
      duplicateCount += 1;
      num += 1;
      code = `${prefix}${String(num).padStart(digits, '0')}`;
    }
    used.add(code);
    return {
      ...student,
      sbd: code,
    };
  });

  return { students: updated, duplicateCount };
}

export function generateSbdBySites(
  allStudents: Student[],
  sbdBySite: Record<ExamSite, SbdConfig>,
  targetSites: ExamSite[]
): { updatedStudents: Student[]; conflictsBetweenSites: number } {
  const siteUpdatedMap = new Map<string, Student>();
  const usedGlobal = new Set<string>();
  let conflictsBetweenSites = 0;

  // Keep students not in targetSites untouched
  for (const s of allStudents) {
    siteUpdatedMap.set(s.id, s);
  }

  for (const site of targetSites) {
    const siteStudents = allStudents.filter((s) => s.site === site);
    const config = sbdBySite[site];
    const { students: generated } = generateSbdPreview(siteStudents, config);
    for (const gs of generated) {
      if (usedGlobal.has(gs.sbd)) {
        conflictsBetweenSites += 1;
      }
      usedGlobal.add(gs.sbd);
      siteUpdatedMap.set(gs.id, gs);
    }
  }

  return {
    updatedStudents: allStudents.map((s) => siteUpdatedMap.get(s.id) ?? s),
    conflictsBetweenSites,
  };
}

export function sortStudentsBySbd(students: Student[]): Student[] {
  return [...students].sort((a, b) => {
    if (a.sbd && b.sbd) {
      return a.sbd.localeCompare(b.sbd, 'vi', { numeric: true, sensitivity: 'base' });
    }
    if (a.sbd && !b.sbd) return -1;
    if (!a.sbd && b.sbd) return 1;
    return a.originalOrder - b.originalOrder;
  });
}

export function createRoomList(
  idPrefix: string,
  count: number,
  capacity: number,
  prefix: string,
  existingRooms: ExamRoom[] = []
): ExamRoom[] {
  const safeCount = Math.max(1, count);
  const safeCap = Math.max(1, capacity);
  const cleanPrefix = prefix.trim() || 'Phòng';

  return Array.from({ length: safeCount }, (_, i) => {
    const existing = existingRooms[i];
    const numStr = String(i + 1).padStart(2, '0');
    return {
      id: existing?.id || `${idPrefix}_room_${i + 1}`,
      name: existing?.name || `${cleanPrefix} ${numStr}`,
      capacity: safeCap,
      proctor1: existing?.proctor1 || '',
      proctor2: existing?.proctor2 || '',
    };
  });
}

function distributeEvenlyIntoRooms(
  orderedStudents: Student[],
  rooms: ExamRoom[]
): Student[] {
  const totalStudents = orderedStudents.length;
  const totalRooms = rooms.length;
  if (totalRooms === 0 || totalStudents === 0) return orderedStudents;

  const baseCount = Math.floor(totalStudents / totalRooms);
  const remainder = totalStudents % totalRooms;

  const totalCapacity = rooms.reduce((sum, r) => sum + Math.max(1, r.capacity), 0);
  if (totalCapacity < totalStudents) {
    throw new Error(
      `Tổng sức chứa của ${totalRooms} phòng (${totalCapacity} chỗ) nhỏ hơn tổng số thí sinh (${totalStudents}). Vui lòng tăng số phòng hoặc sức chứa tối đa.`
    );
  }

  const targets = rooms.map((r, idx) =>
    Math.min(r.capacity, baseCount + (idx < remainder ? 1 : 0))
  );
  let assignedTotal = targets.reduce((a, b) => a + b, 0);
  while (assignedTotal < totalStudents) {
    let added = false;
    for (let i = 0; i < totalRooms && assignedTotal < totalStudents; i++) {
      if (targets[i] < rooms[i].capacity) {
        targets[i] += 1;
        assignedTotal += 1;
        added = true;
      }
    }
    if (!added) break;
  }

  const result: Student[] = [];
  let cursor = 0;
  for (let rIdx = 0; rIdx < totalRooms; rIdx++) {
    const room = rooms[rIdx];
    const count = targets[rIdx];
    for (let k = 0; k < count && cursor < totalStudents; k++) {
      result.push({
        ...orderedStudents[cursor],
        roomId: room.id,
        roomName: room.name,
      });
      cursor += 1;
    }
  }

  return result;
}

export function assignRoomsAlgorithm(
  students: Student[],
  config: RoomConfig,
  idPrefix: string
): { students: Student[]; rooms: ExamRoom[] } {
  if (students.length === 0) {
    return { students: [], rooms: config.rooms };
  }

  const method: RoomSplitMethod = config.method;
  const maxCap = Math.max(1, Number(config.maxPerRoom) || 20);
  let targetRoomCount = Math.max(1, Number(config.roomCount) || 1);

  if (method === 'by_max_capacity') {
    targetRoomCount = Math.max(1, Math.ceil(students.length / maxCap));
  } else {
    const minNeeded = Math.ceil(students.length / maxCap);
    if (targetRoomCount < minNeeded) {
      targetRoomCount = minNeeded;
    }
  }

  const rooms = createRoomList(
    idPrefix,
    targetRoomCount,
    maxCap,
    config.roomPrefix || 'Phòng',
    config.rooms
  );

  let ordered: Student[] = [];

  if (method === 'by_sbd') {
    ordered = sortStudentsBySbd(students);
    return { students: distributeEvenlyIntoRooms(ordered, rooms), rooms };
  }

  if (method === 'random') {
    ordered = [...students];
    for (let i = ordered.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [ordered[i], ordered[j]] = [ordered[j], ordered[i]];
    }
    return { students: distributeEvenlyIntoRooms(ordered, rooms), rooms };
  }

  if (method === 'by_class') {
    ordered = [...students].sort((a, b) => {
      const cmpClass = (a.className || '').localeCompare(b.className || '', 'vi', {
        numeric: true,
        sensitivity: 'base',
      });
      if (cmpClass !== 0) return cmpClass;
      if (a.sbd && b.sbd) {
        return a.sbd.localeCompare(b.sbd, 'vi', { numeric: true });
      }
      return compareVietnameseNames(a.fullName, b.fullName);
    });
    return { students: distributeEvenlyIntoRooms(ordered, rooms), rooms };
  }

  ordered = sortStudentsBySbd(students);
  return { students: distributeEvenlyIntoRooms(ordered, rooms), rooms };
}

export function assignRoomsForSubjectSite(
  siteStudents: Student[],
  scheduleId: string,
  site: ExamSite,
  config: Omit<RoomConfig, 'locked' | 'lockedAt'>
): SubjectSiteRoomPlan {
  const siteSlug = site === SITE_MAIN ? 'main' : 'yenson';
  const planId = getPlanKey(scheduleId, site);
  const { students: assigned, rooms } = assignRoomsAlgorithm(
    siteStudents,
    { ...config, locked: false },
    `${scheduleId}_${siteSlug}`
  );

  const assignments: Record<string, string> = {};
  for (const stu of assigned) {
    if (stu.roomId) {
      assignments[stu.id] = stu.roomId;
    }
  }

  return {
    id: planId,
    scheduleId,
    site,
    method: config.method,
    roomCount: rooms.length,
    maxPerRoom: config.maxPerRoom,
    roomPrefix: config.roomPrefix,
    rooms,
    assignments,
    locked: false,
  };
}

export function verifyPlanIntegrity(
  eligibleStudents: Student[],
  plan: SubjectSiteRoomPlan | undefined
): {
  totalStudents: number;
  assignedCount: number;
  unassignedCount: number;
  duplicateSbdCount: number;
  overCapacityRooms: string[];
  isComplete: boolean;
} {
  const sbdSet = new Set<string>();
  let duplicateSbdCount = 0;
  const roomCounts: Record<string, number> = {};
  let assignedCount = 0;
  let unassignedCount = 0;

  const rooms = plan?.rooms ?? [];
  const validRoomIds = new Set(rooms.map((r) => r.id));
  const assignments = plan?.assignments ?? {};

  for (const s of eligibleStudents) {
    if (s.sbd) {
      if (sbdSet.has(s.sbd)) duplicateSbdCount += 1;
      sbdSet.add(s.sbd);
    }
    const rId = assignments[s.id];
    if (rId && validRoomIds.has(rId)) {
      assignedCount += 1;
      roomCounts[rId] = (roomCounts[rId] || 0) + 1;
    } else {
      unassignedCount += 1;
    }
  }

  const overCapacityRooms: string[] = [];
  for (const room of rooms) {
    const cnt = roomCounts[room.id] || 0;
    if (cnt > room.capacity) {
      overCapacityRooms.push(`${room.name} (${cnt}/${room.capacity})`);
    }
  }

  return {
    totalStudents: eligibleStudents.length,
    assignedCount,
    unassignedCount,
    duplicateSbdCount,
    overCapacityRooms,
    isComplete:
      eligibleStudents.length > 0 &&
      unassignedCount === 0 &&
      duplicateSbdCount === 0 &&
      overCapacityRooms.length === 0,
  };
}

export function verifyRoomAssignmentIntegrity(
  students: Student[],
  rooms: ExamRoom[]
): {
  totalStudents: number;
  assignedCount: number;
  unassignedCount: number;
  duplicateSbdCount: number;
  overCapacityRooms: string[];
  isComplete: boolean;
} {
  const sbdSet = new Set<string>();
  let duplicateSbdCount = 0;
  const roomCounts: Record<string, number> = {};
  let assignedCount = 0;
  let unassignedCount = 0;

  for (const s of students) {
    if (s.sbd) {
      if (sbdSet.has(s.sbd)) duplicateSbdCount += 1;
      sbdSet.add(s.sbd);
    }
    if (s.roomId) {
      assignedCount += 1;
      roomCounts[s.roomId] = (roomCounts[s.roomId] || 0) + 1;
    } else {
      unassignedCount += 1;
    }
  }

  const overCapacityRooms: string[] = [];
  for (const room of rooms) {
    const cnt = roomCounts[room.id] || 0;
    if (cnt > room.capacity) {
      overCapacityRooms.push(`${room.name} (${cnt}/${room.capacity})`);
    }
  }

  return {
    totalStudents: students.length,
    assignedCount,
    unassignedCount,
    duplicateSbdCount,
    overCapacityRooms,
    isComplete:
      students.length > 0 &&
      unassignedCount === 0 &&
      duplicateSbdCount === 0 &&
      overCapacityRooms.length === 0,
  };
}
