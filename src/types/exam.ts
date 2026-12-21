export type EducationLevel = 'Tiểu học' | 'THCS' | 'Cả hai';
export type ExamSession = 'Sáng' | 'Chiều' | 'Tối' | 'Buổi sáng' | 'Buổi chiều' | 'Buổi tối';
export type ExamStatus = 'Đang chuẩn bị' | 'Đang thực hiện' | 'Đã hoàn thành';

export type ExamSite = 'ĐIỂM TRƯỜNG CHÍNH - HỢP NHẤT' | 'PHÂN HIỆU YÊN SƠN';
export type ExamSiteMode = 'MAIN_ONLY' | 'YEN_SON_ONLY' | 'BOTH';
export type ExamOrganizationMode = 'school_wide' | 'single';

export type SbdSortMode = 'original' | 'name' | 'class_name';

export interface SbdConfig {
  prefix: string;
  startNumber: number;
  digitCount: number;
  sortBy: SbdSortMode;
  confirmed: boolean;
  confirmedAt?: string;
}

export type RoomSplitMethod =
  | 'by_count'
  | 'by_max_capacity'
  | 'by_class'
  | 'random'
  | 'by_sbd';

export interface ExamRoom {
  id: string;
  name: string;
  capacity: number;
  proctor1: string;
  proctor2: string;
}

export interface RoomConfig {
  method: RoomSplitMethod;
  roomCount: number;
  maxPerRoom: number;
  roomPrefix: string;
  rooms: ExamRoom[];
  locked: boolean;
  lockedAt?: string;
}

export interface ExamScheduleItem {
  id: string;
  subjectName: string;
  level: EducationLevel;
  grade: string;
  examDate: string; // YYYY-MM-DD
  session: ExamSession;
  startTime: string;
  durationMinutes: number;
  sites: ExamSite[];
  locationNote?: string;
}

export interface SubjectSiteRoomPlan {
  id: string; // `${scheduleId}__${site}`
  scheduleId: string;
  site: ExamSite;
  method: RoomSplitMethod;
  roomCount: number;
  maxPerRoom: number;
  roomPrefix: string;
  rooms: ExamRoom[];
  assignments: Record<string, string>; // studentId -> roomId
  locked: boolean;
  lockedAt?: string;
}

export interface Exam {
  id: string;
  name: string;
  schoolYear: string;
  level: EducationLevel;
  grade: string;
  organizationMode?: ExamOrganizationMode;
  siteMode?: ExamSiteMode;
  // Legacy / primary summary fields (kept for compatibility)
  subject: string;
  examDate: string;
  session: ExamSession;
  startTime: string;
  endTime: string;
  durationMinutes: number;
  location: string;
  expectedCandidates: number;
  notes: string;
  status: ExamStatus;
  createdAt: string;
  updatedAt: string;
  sbdConfig: SbdConfig;
  sbdBySite?: Record<ExamSite, SbdConfig>;
  roomConfig: RoomConfig;
  subjects?: ExamScheduleItem[];
  roomPlans?: Record<string, SubjectSiteRoomPlan>;
  phachConfig?: PhachConfig;
}

export interface Student {
  id: string;
  examId: string;
  originalOrder: number;
  fullName: string;
  dob: string;
  gender: string;
  className: string;
  level?: 'Tiểu học' | 'THCS' | '';
  site?: ExamSite | '';
  school: string;
  note: string;
  sbd: string;
  roomId: string;
  roomName: string;
}

export interface SubmissionSheetEntry {
  studentId: string;
  absent: boolean;
  paperCount: number;
  signed: boolean;
}

export interface SubmissionSheet {
  id: string;
  examId: string;
  scheduleId?: string;
  site?: ExamSite;
  roomId: string;
  proctor1: string;
  proctor2: string;
  receiver: string;
  notes: string;
  entries: Record<string, SubmissionSheetEntry>;
  updatedAt: string;
}

export interface GradingEntry {
  studentId: string;
  phach: string;
  score: string;
  note: string;
}

export interface GradingSheet {
  id: string;
  examId: string;
  scheduleId?: string;
  site?: ExamSite | 'ALL';
  scopeId: string; // 'ALL' or roomId
  examiner1: string;
  examiner2: string;
  teamLeader: string;
  usePhach: boolean;
  notes: string;
  entries: Record<string, GradingEntry>;
  updatedAt: string;
}

export type PhachMode = 'sequential' | 'random';
export type PhachNumberingScope = 'continuous_across_rooms' | 'reset_per_room';

export interface PhachConfig {
  mode: PhachMode;
  numberingScope: PhachNumberingScope;
  prefix: string;
  suffix: string;
  startNumber: number;
  digitCount: number;
  step: number;
  leaveBlank: boolean;
  padTo20Rows: boolean;
}

export interface PhachSheetEntry {
  studentId: string;
  phach: string;
  score?: string;
  scoreWords?: string;
  note: string;
}

export interface PhachSheet {
  id: string;
  examId: string;
  scheduleId: string;
  site: ExamSite;
  roomId: string;
  totalReceivedText: string;
  totalRecordedText: string;
  abnormalCountText: string;
  notes: string;
  mergeRecordedText?: string;
  mergeAbnormalText?: string;
  mergeNotes?: string;
  entries: Record<string, PhachSheetEntry>;
  updatedAt: string;
}

export type FormRecordType =
  | 'attendance_list'
  | 'submission_sheet'
  | 'grading_sheet'
  | 'phach_sheet'
  | 'merge_phach_sheet'
  | 'exam_minutes';

export interface FormRecord {
  id: string;
  examId: string;
  type: FormRecordType;
  title: string;
  format: 'docx' | 'xlsx' | 'pdf' | 'print' | 'saved';
  createdAt: string;
}

export type NavSection =
  | 'overview'
  | 'exams'
  | 'students'
  | 'sbd'
  | 'rooms'
  | 'attendance'
  | 'submission'
  | 'grading'
  | 'phach'
  | 'merge_phach'
  | 'minutes';

export type PaperOrientation = 'portrait' | 'landscape';
export type ExportFontSize = 13 | 14;

export interface ExportOptions {
  orientation: PaperOrientation;
  fontSize: ExportFontSize;
}

export interface BackupPayload {
  version: number;
  exportedAt: string;
  schoolName: string;
  exams: Exam[];
  students: Student[];
  submissionSheets: SubmissionSheet[];
  gradingSheets: GradingSheet[];
  phachSheets?: PhachSheet[];
  formRecords: FormRecord[];
}
