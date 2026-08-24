import { colLetter, type RoomSheetLayout, findAbsenceColumn } from './columns';
import type { ConfigAddresses } from './configSheet';
import type { GradeBandsAddresses } from './gradeBandsSheet';
import { CONFIG_SHEET_NAME } from './configSheet';
import { GRADE_BANDS_SHEET_NAME } from './gradeBandsSheet';

const CFG = `'${CONFIG_SHEET_NAME}'`;
const BANDS = `'${GRADE_BANDS_SHEET_NAME}'`;

export function sectionHeaderFormula(nameCell: string, fullScoreCell: string): string {
  return `${CFG}!${nameCell}&" ("&${CFG}!${fullScoreCell}&")"`;
}

export function taskNameFormula(nameCell: string): string {
  return `${CFG}!${nameCell}`;
}

export function fullScoreRowFormula(fullScoreCell: string): string {
  return `IF(${CFG}!${fullScoreCell}="","",${CFG}!${fullScoreCell})`;
}

export function scaleSummaryFormula(rawColStart: number, rawColEnd: number, summaryCol: number, row: number): string {
  const rawRange = `${colLetter(rawColStart)}${row}:${colLetter(rawColEnd)}${row}`;
  const fullRange = `$${colLetter(rawColStart)}$7:$${colLetter(rawColEnd)}$7`;
  const summaryFullCell = `${colLetter(summaryCol)}$7`;
  return `IFERROR(ROUND(SUM(${rawRange})/SUM(${fullRange})*${summaryFullCell},0),0)`;
}

export function behaviorSummaryFormula(
  plusCol: number,
  minusCol: number,
  absentCol: number,
  summaryCol: number,
  row: number,
  penaltyCell: string
): string {
  const full = `${colLetter(summaryCol)}$7`;
  const plus = `${colLetter(plusCol)}${row}`;
  const minus = `${colLetter(minusCol)}${row}`;
  const absent = `${colLetter(absentCol)}${row}`;
  return `ROUND(MAX(0,MIN(${full},${full}+${plus}-${minus}-${absent}*${CFG}!${penaltyCell})),0)`;
}

export function totalScoreFormula(summaryCols: number[], row: number): string {
  const refs = summaryCols.map((c) => `${colLetter(c)}${row}`).join(',');
  return `ROUND(SUM(${refs}),0)`;
}

export function gradeFormula(
  layout: RoomSheetLayout,
  cfg: ConfigAddresses,
  bands: GradeBandsAddresses,
  row: number
): string {
  const total = `${colLetter(layout.colTotal)}${row}`;
  const lookup = `IFERROR(INDEX(${BANDS}!$${bands.gradeCol}$${bands.firstRow}:$${bands.gradeCol}$${bands.lastRow},MATCH(${total},${BANDS}!$${bands.minCol}$${bands.firstRow}:$${bands.minCol}$${bands.lastRow},1)),"")`;
  const absence = findAbsenceColumn(layout);
  if (!absence) return lookup;
  const absentCell = `${colLetter(absence.col)}${row}`;
  return `IF(N(${absentCell})>=${CFG}!${cfg.absenceThreshold},"ขร.",${lookup})`;
}

export function highlightExpr(layout: RoomSheetLayout, row: number): string {
  const total = `$${colLetter(layout.colTotal)}${row}`;
  const grade = `$${colLetter(layout.colGrade)}${row}`;
  return `OR(${total}<50,${grade}="ขร.")`;
}

export function subjectHeaderFormula(cfg: ConfigAddresses): string {
  return `"รหัสวิชา "&${CFG}!${cfg.subjectCode}&"   "&${CFG}!${cfg.subjectName}`;
}

export function subjectSubHeaderFormula(cfg: ConfigAddresses): string {
  return `${CFG}!${cfg.level}&"   ภาคเรียนที่ "&${CFG}!${cfg.semester}&"   ปีการศึกษา "&${CFG}!${cfg.academicYear}&"   ครูผู้สอน "&${CFG}!${cfg.teacherName}`;
}
