import { openDB, type DBSchema, type IDBPDatabase } from 'idb';
import type {
  BackupPayload,
  Exam,
  ExamSite,
  FormRecord,
  GradingSheet,
  SbdConfig,
  Student,
  SubmissionSheet,
} from '../types/exam';
import { normalizeExam, normalizeSiteValue, SITE_MAIN, SITE_YEN_SON } from '../utils/examDefaults';

interface BaViExamDB extends DBSchema {
  exams: {
    key: string;
    value: Exam;
  };
  students: {
    key: string;
    value: Student;
    indexes: { 'by_exam': string };
  };
  submissionSheets: {
    key: string;
    value: SubmissionSheet;
    indexes: { 'by_exam': string };
  };
  gradingSheets: {
    key: string;
    value: GradingSheet;
    indexes: { 'by_exam': string };
  };
  formRecords: {
    key: string;
    value: FormRecord;
    indexes: { 'by_exam': string };
  };
}

const DB_NAME = 'ba_vi_exam_management_db';
const DB_VERSION = 1;

let dbPromise: Promise<IDBPDatabase<BaViExamDB>> | null = null;

export function getDb(): Promise<IDBPDatabase<BaViExamDB>> {
  if (!dbPromise) {
    dbPromise = openDB<BaViExamDB>(DB_NAME, DB_VERSION, {
      upgrade(db) {
        if (!db.objectStoreNames.contains('exams')) {
          db.createObjectStore('exams', { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains('students')) {
          const store = db.createObjectStore('students', { keyPath: 'id' });
          store.createIndex('by_exam', 'examId');
        }
        if (!db.objectStoreNames.contains('submissionSheets')) {
          const store = db.createObjectStore('submissionSheets', { keyPath: 'id' });
          store.createIndex('by_exam', 'examId');
        }
        if (!db.objectStoreNames.contains('gradingSheets')) {
          const store = db.createObjectStore('gradingSheets', { keyPath: 'id' });
          store.createIndex('by_exam', 'examId');
        }
        if (!db.objectStoreNames.contains('formRecords')) {
          const store = db.createObjectStore('formRecords', { keyPath: 'id' });
          store.createIndex('by_exam', 'examId');
        }
      },
    });
  }
  return dbPromise;
}

export function generateId(prefix = 'id'): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return `${prefix}_${crypto.randomUUID()}`;
  }
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`;
}

// Exams CRUD
export async function getAllExams(): Promise<Exam[]> {
  const db = await getDb();
  const list = await db.getAll('exams');
  return list.map(normalizeExam).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
}

export async function saveExam(exam: Exam): Promise<void> {
  const db = await getDb();
  await db.put('exams', exam);
}

export async function deleteExamCascade(examId: string): Promise<void> {
  const db = await getDb();
  const tx = db.transaction(
    ['exams', 'students', 'submissionSheets', 'gradingSheets', 'formRecords'],
    'readwrite'
  );

  await tx.objectStore('exams').delete(examId);

  const studentKeys = await tx.objectStore('students').index('by_exam').getAllKeys(examId);
  for (const key of studentKeys) {
    await tx.objectStore('students').delete(key);
  }

  const subKeys = await tx.objectStore('submissionSheets').index('by_exam').getAllKeys(examId);
  for (const key of subKeys) {
    await tx.objectStore('submissionSheets').delete(key);
  }

  const gradKeys = await tx.objectStore('gradingSheets').index('by_exam').getAllKeys(examId);
  for (const key of gradKeys) {
    await tx.objectStore('gradingSheets').delete(key);
  }

  const formKeys = await tx.objectStore('formRecords').index('by_exam').getAllKeys(examId);
  for (const key of formKeys) {
    await tx.objectStore('formRecords').delete(key);
  }

  await tx.done;
}

export async function duplicateExam(sourceExam: Exam, copyStudents = true): Promise<Exam> {
  const db = await getDb();
  const now = new Date().toISOString();
  const newExamId = generateId('exam');

  const normalizedSource = normalizeExam(sourceExam);
  const resetSbdBySite: Record<ExamSite, SbdConfig> = {
    [SITE_MAIN]: {
      ...normalizedSource.sbdBySite![SITE_MAIN],
      confirmed: false,
      confirmedAt: undefined,
    },
    [SITE_YEN_SON]: {
      ...normalizedSource.sbdBySite![SITE_YEN_SON],
      confirmed: false,
      confirmedAt: undefined,
    },
  };

  const newExam: Exam = {
    ...structuredClone(normalizedSource),
    id: newExamId,
    name: `${normalizedSource.name} (Bản sao)`,
    status: 'Đang chuẩn bị',
    createdAt: now,
    updatedAt: now,
    sbdConfig: {
      ...normalizedSource.sbdConfig,
      confirmed: false,
      confirmedAt: undefined,
    },
    sbdBySite: resetSbdBySite,
    roomConfig: {
      ...normalizedSource.roomConfig,
      rooms: normalizedSource.roomConfig.rooms.map((r, idx) => ({
        ...r,
        id: `${newExamId}_room_${idx + 1}`,
      })),
      locked: false,
      lockedAt: undefined,
    },
    roomPlans: {},
  };

  await db.put('exams', newExam);

  if (copyStudents) {
    const existingStudents = await getStudentsByExam(sourceExam.id);
    const tx = db.transaction('students', 'readwrite');
    for (const s of existingStudents) {
      await tx.store.put({
        ...s,
        id: generateId('stu'),
        examId: newExamId,
        sbd: '',
        roomId: '',
        roomName: '',
      });
    }
    await tx.done;
  }

  return newExam;
}

// Students CRUD
export async function getAllStudents(): Promise<Student[]> {
  const db = await getDb();
  const list = await db.getAll('students');
  return list.map((s) => ({ ...s, site: normalizeSiteValue(s.site) }));
}

export async function getStudentsByExam(examId: string): Promise<Student[]> {
  const db = await getDb();
  const list = await db.getAllFromIndex('students', 'by_exam', examId);
  return list
    .map((s) => ({ ...s, site: normalizeSiteValue(s.site) }))
    .sort((a, b) => a.originalOrder - b.originalOrder);
}

export async function saveStudent(student: Student): Promise<void> {
  const db = await getDb();
  await db.put('students', student);
}

export async function saveStudentsBulk(students: Student[]): Promise<void> {
  const db = await getDb();
  const tx = db.transaction('students', 'readwrite');
  for (const student of students) {
    await tx.store.put(student);
  }
  await tx.done;
}

export async function replaceExamStudents(examId: string, students: Student[]): Promise<void> {
  const db = await getDb();
  const tx = db.transaction('students', 'readwrite');
  const existingKeys = await tx.store.index('by_exam').getAllKeys(examId);
  for (const key of existingKeys) {
    await tx.store.delete(key);
  }
  for (const student of students) {
    await tx.store.put(student);
  }
  await tx.done;
}

export async function deleteStudent(studentId: string): Promise<void> {
  const db = await getDb();
  await db.delete('students', studentId);
}

// Submission Sheets CRUD
export async function getAllSubmissionSheets(): Promise<SubmissionSheet[]> {
  const db = await getDb();
  return db.getAll('submissionSheets');
}

export async function getSubmissionSheetsByExam(examId: string): Promise<SubmissionSheet[]> {
  const db = await getDb();
  const list = await db.getAllFromIndex('submissionSheets', 'by_exam', examId);
  return list.map((s) => ({
    ...s,
    site: s.site ? (normalizeSiteValue(s.site) as ExamSite) : s.site,
  }));
}

export async function saveSubmissionSheet(sheet: SubmissionSheet): Promise<void> {
  const db = await getDb();
  await db.put('submissionSheets', sheet);
}

// Grading Sheets CRUD
export async function getAllGradingSheets(): Promise<GradingSheet[]> {
  const db = await getDb();
  return db.getAll('gradingSheets');
}

export async function getGradingSheetsByExam(examId: string): Promise<GradingSheet[]> {
  const db = await getDb();
  const list = await db.getAllFromIndex('gradingSheets', 'by_exam', examId);
  return list.map((s) => ({
    ...s,
    site: s.site && s.site !== 'ALL' ? (normalizeSiteValue(s.site) as ExamSite) : s.site,
  }));
}

export async function saveGradingSheet(sheet: GradingSheet): Promise<void> {
  const db = await getDb();
  await db.put('gradingSheets', sheet);
}

// Form Records CRUD
export async function getAllFormRecords(): Promise<FormRecord[]> {
  const db = await getDb();
  return db.getAll('formRecords');
}

export async function getFormRecordsByExam(examId: string): Promise<FormRecord[]> {
  const db = await getDb();
  return db.getAllFromIndex('formRecords', 'by_exam', examId);
}

export async function addFormRecord(record: FormRecord): Promise<void> {
  const db = await getDb();
  await db.put('formRecords', record);
}

// Backup & Restore JSON
export async function createFullBackupPayload(examId?: string): Promise<BackupPayload> {
  const db = await getDb();
  if (examId) {
    const exam = await db.get('exams', examId);
    const students = await getStudentsByExam(examId);
    const submissionSheets = await getSubmissionSheetsByExam(examId);
    const gradingSheets = await getGradingSheetsByExam(examId);
    const formRecords = await getFormRecordsByExam(examId);
    return {
      version: 1,
      exportedAt: new Date().toISOString(),
      schoolName: 'TRƯỜNG TH&THCS BA VÌ',
      exams: exam ? [exam] : [],
      students,
      submissionSheets,
      gradingSheets,
      formRecords,
    };
  }

  const [exams, students, submissionSheets, gradingSheets, formRecords] = await Promise.all([
    db.getAll('exams'),
    db.getAll('students'),
    db.getAll('submissionSheets'),
    db.getAll('gradingSheets'),
    db.getAll('formRecords'),
  ]);

  return {
    version: 1,
    exportedAt: new Date().toISOString(),
    schoolName: 'TRƯỜNG TH&THCS BA VÌ',
    exams,
    students,
    submissionSheets,
    gradingSheets,
    formRecords,
  };
}

export async function restoreFromBackupPayload(
  payload: BackupPayload,
  mode: 'merge' | 'replace' = 'merge'
): Promise<{ examsRestored: number; studentsRestored: number }> {
  if (!payload || !Array.isArray(payload.exams) || !Array.isArray(payload.students)) {
    throw new Error('Tệp sao lưu JSON không đúng định dạng hợp lệ.');
  }

  const db = await getDb();
  const tx = db.transaction(
    ['exams', 'students', 'submissionSheets', 'gradingSheets', 'formRecords'],
    'readwrite'
  );

  if (mode === 'replace') {
    await tx.objectStore('exams').clear();
    await tx.objectStore('students').clear();
    await tx.objectStore('submissionSheets').clear();
    await tx.objectStore('gradingSheets').clear();
    await tx.objectStore('formRecords').clear();
  }

  for (const exam of payload.exams) {
    if (mode === 'merge') {
      // Remove existing students/sheets for this examId to avoid stale ghosts
      const oldStuKeys = await tx.objectStore('students').index('by_exam').getAllKeys(exam.id);
      for (const k of oldStuKeys) await tx.objectStore('students').delete(k);

      const oldSubKeys = await tx.objectStore('submissionSheets').index('by_exam').getAllKeys(exam.id);
      for (const k of oldSubKeys) await tx.objectStore('submissionSheets').delete(k);

      const oldGradKeys = await tx.objectStore('gradingSheets').index('by_exam').getAllKeys(exam.id);
      for (const k of oldGradKeys) await tx.objectStore('gradingSheets').delete(k);

      const oldFormKeys = await tx.objectStore('formRecords').index('by_exam').getAllKeys(exam.id);
      for (const k of oldFormKeys) await tx.objectStore('formRecords').delete(k);
    }
    await tx.objectStore('exams').put(exam);
  }

  for (const student of payload.students) {
    await tx.objectStore('students').put(student);
  }

  for (const sub of payload.submissionSheets ?? []) {
    await tx.objectStore('submissionSheets').put(sub);
  }

  for (const grad of payload.gradingSheets ?? []) {
    await tx.objectStore('gradingSheets').put(grad);
  }

  for (const form of payload.formRecords ?? []) {
    await tx.objectStore('formRecords').put(form);
  }

  await tx.done;
  return {
    examsRestored: payload.exams.length,
    studentsRestored: payload.students.length,
  };
}
