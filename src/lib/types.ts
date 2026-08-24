export type SectionType = 'scale' | 'behavior';

export interface SectionColors {
  light: string; // raw score cell fill
  dark: string; // summary cell fill
  header: string; // header text/fill color
}

export interface SectionConfig {
  id: string;
  name: string; // เช่น "ทฤษฎี"
  type: SectionType;
  fullScore: number; // คะแนนเต็มของหมวดนี้ (รวมทุกหมวดต้อง = 100)
  rawCount: number; // จำนวนช่องคะแนนดิบ (หมวด behavior ตายตัวที่ 3: บวก/ลบ/ขาด)
  colors: SectionColors;
}

export interface SubjectInfo {
  subjectCode: string;
  subjectName: string;
  teacherName: string;
  semester: string; // ภาคเรียนที่
  academicYear: string; // ปีการศึกษา
  level: string; // ระดับชั้น เช่น ปวช.2
}

export interface GradeBand {
  min: number; // คะแนนต่ำสุดของช่วง (รวม)
  grade: string; // เช่น "4", "3.5", "0"
}

export interface Student {
  no: string; // เลขที่
  studentId: string; // เลขประจำตัว
  fullName: string; // ชื่อ-สกุล
}

export interface RoomRoster {
  id: string;
  label: string; // ชื่อห้อง เช่น "กลุ่ม 1"
  sourceFileName: string;
  students: Student[];
}

export interface GeneratorConfig {
  subject: SubjectInfo;
  sections: SectionConfig[];
  absencePenalty: number; // คะแนนหักต่อการขาดเรียน 1 ครั้ง (จิตพิสัย)
  absenceThreshold: number; // ขาดตั้งแต่กี่ครั้งขึ้นไปติด ขร.
  gradeBands: GradeBand[];
  rooms: RoomRoster[];
}

export const DEFAULT_SECTION_COLORS: SectionColors[] = [
  { light: 'DDEBF7', dark: '9BC2E6', header: '2E75B6' }, // ฟ้า
  { light: 'E2EFDA', dark: 'A9D08E', header: '548235' }, // เขียว
  { light: 'FCE4D6', dark: 'F4B183', header: 'C55A11' }, // ส้ม
  { light: 'E4DFEC', dark: 'B4A7D6', header: '7030A0' }, // ม่วง
  { light: 'FCE4EC', dark: 'F1A7C1', header: 'C00000' }, // ชมพู
  { light: 'FFF2CC', dark: 'FFD966', header: 'BF8F00' }, // เหลือง (สำรอง)
  { light: 'D9E1F2', dark: '8EA9DB', header: '1F4E78' }, // น้ำเงิน (สำรอง)
];

export const DEFAULT_GRADE_BANDS: GradeBand[] = [
  { min: 80, grade: '4' },
  { min: 75, grade: '3.5' },
  { min: 70, grade: '3' },
  { min: 65, grade: '2.5' },
  { min: 60, grade: '2' },
  { min: 55, grade: '1.5' },
  { min: 50, grade: '1' },
  { min: 0, grade: '0' },
];

export function defaultSections(): SectionConfig[] {
  return [
    { id: crypto.randomUUID(), name: 'ทฤษฎี', type: 'scale', fullScore: 20, rawCount: 10, colors: DEFAULT_SECTION_COLORS[0] },
    { id: crypto.randomUUID(), name: 'ปฏิบัติ', type: 'scale', fullScore: 20, rawCount: 10, colors: DEFAULT_SECTION_COLORS[1] },
    { id: crypto.randomUUID(), name: 'สอบกลางภาค', type: 'scale', fullScore: 20, rawCount: 1, colors: DEFAULT_SECTION_COLORS[2] },
    { id: crypto.randomUUID(), name: 'สอบปลายภาค', type: 'scale', fullScore: 20, rawCount: 1, colors: DEFAULT_SECTION_COLORS[3] },
    { id: crypto.randomUUID(), name: 'จิตพิสัย', type: 'behavior', fullScore: 20, rawCount: 3, colors: DEFAULT_SECTION_COLORS[4] },
  ];
}

export function defaultConfig(): GeneratorConfig {
  return {
    subject: {
      subjectCode: '',
      subjectName: '',
      teacherName: '',
      semester: '',
      academicYear: String(new Date().getFullYear() + 543),
      level: '',
    },
    sections: defaultSections(),
    absencePenalty: 3,
    absenceThreshold: 4,
    gradeBands: DEFAULT_GRADE_BANDS,
    rooms: [],
  };
}
