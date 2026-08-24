import type { SectionConfig } from './types';

/** ชื่อชีตของ Excel ห้ามมี : \ / ? * [ ] และยาวไม่เกิน 31 ตัวอักษร */
export function sanitizeSheetName(name: string): string {
  const cleaned = name.replace(/[:\\/?*[\]]/g, ' ').trim();
  return cleaned.slice(0, 31) || 'Sheet';
}

export function colLetter(n: number): string {
  let s = '';
  let x = n;
  while (x > 0) {
    const rem = (x - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    x = Math.floor((x - 1) / 26);
  }
  return s;
}

export const BEHAVIOR_RAW_LABELS = ['บวก', 'ลบ', 'ขาด'] as const;

export interface SectionColumns {
  section: SectionConfig;
  rawCols: number[]; // ตำแหน่งคอลัมน์ (1-based) ของช่องคะแนนดิบ
  summaryCol: number; // ตำแหน่งคอลัมน์ของช่องสรุปคะแนนหมวดนี้
}

export interface RoomSheetLayout {
  colNo: number;
  colStudentId: number;
  colName: number;
  sections: SectionColumns[];
  colTotal: number;
  colGrade: number;
  colRemark: number;
  lastCol: number;
  firstDataCol: number; // คอลัมน์แรกของบล็อกคะแนน (หลังชื่อ-สกุล)
}

export function buildRoomLayout(sections: SectionConfig[]): RoomSheetLayout {
  let col = 1;
  const colNo = col++;
  const colStudentId = col++;
  const colName = col++;
  const firstDataCol = col;
  const sectionCols: SectionColumns[] = [];
  for (const s of sections) {
    const rawCols: number[] = [];
    const n = s.type === 'behavior' ? 3 : s.rawCount;
    for (let i = 0; i < n; i++) rawCols.push(col++);
    const summaryCol = col++;
    sectionCols.push({ section: s, rawCols, summaryCol });
  }
  const colTotal = col++;
  const colGrade = col++;
  const colRemark = col++;
  return {
    colNo,
    colStudentId,
    colName,
    sections: sectionCols,
    colTotal,
    colGrade,
    colRemark,
    lastCol: colRemark,
    firstDataCol,
  };
}

export interface SummarySheetLayout {
  colNo: number;
  colStudentId: number;
  colName: number;
  sectionSummaryCols: number[]; // 1 คอลัมน์ต่อ 1 หมวด เรียงตาม sections
  colTotal: number;
  colGrade: number;
  colAbsent: number; // คอลัมน์ ขร. (จำนวนครั้งที่ขาด)
  lastCol: number;
}

export function buildSummaryLayout(sections: SectionConfig[]): SummarySheetLayout {
  let col = 1;
  const colNo = col++;
  const colStudentId = col++;
  const colName = col++;
  const sectionSummaryCols: number[] = [];
  for (let i = 0; i < sections.length; i++) sectionSummaryCols.push(col++);
  const colTotal = col++;
  const colGrade = col++;
  const colAbsent = col++;
  return { colNo, colStudentId, colName, sectionSummaryCols, colTotal, colGrade, colAbsent, lastCol: colAbsent };
}

/** หา index ของหมวด behavior แรก (จิตพิสัย) และคอลัมน์ "ขาด" (ช่องดิบลำดับที่ 3) */
export function findAbsenceColumn(layout: RoomSheetLayout): { sectionIndex: number; col: number } | null {
  const idx = layout.sections.findIndex((sc) => sc.section.type === 'behavior');
  if (idx === -1) return null;
  const sc = layout.sections[idx];
  return { sectionIndex: idx, col: sc.rawCols[2] ?? sc.rawCols[sc.rawCols.length - 1] };
}
