import { colLetter, type RoomSheetLayout, findAbsenceColumn } from './columns';
import type { ConfigAddresses } from './configSheet';
import type { GradeBandsAddresses } from './gradeBandsSheet';
import { CONFIG_SHEET_NAME } from './configSheet';
import { GRADE_BANDS_SHEET_NAME } from './gradeBandsSheet';

const CFG = `'${CONFIG_SHEET_NAME}'`;
const BANDS = `'${GRADE_BANDS_SHEET_NAME}'`;

export function sectionHeaderFormula(nameCell: string, fullScoreCell: string): string {
  return `${CFG}!${nameCell}&" ("&IF(${CFG}!${fullScoreCell}="","",${CFG}!${fullScoreCell})&")"`;
}

export function taskNameFormula(nameCell: string): string {
  return `IF(${CFG}!${nameCell}="","",${CFG}!${nameCell})`;
}

export function fullScoreRowFormula(fullScoreCell: string): string {
  return `IF(${CFG}!${fullScoreCell}="","",${CFG}!${fullScoreCell})`;
}

/** หัวคอลัมน์ 2 บรรทัดของช่องสรุปคะแนนหมวด เช่น "คะแนน\n(20)" */
export function summaryHeaderFormula(fullScoreCell: string): string {
  return `"คะแนน"&CHAR(10)&"("&${CFG}!${fullScoreCell}&")"`;
}

/** หัวคอลัมน์ 2 บรรทัดของชีตสรุปกลุ่ม เช่น "ทฤษฎี\n(20)" */
export function summaryColumnHeaderFormula(nameCell: string, fullScoreCell: string): string {
  return `${CFG}!${nameCell}&CHAR(10)&"("&IF(${CFG}!${fullScoreCell}="","",${CFG}!${fullScoreCell})&")"`;
}

/** ข้อความแถวคะแนนเต็มของช่องสรุปคะแนนหมวด เช่น "รวม 20" */
export function summaryFullScoreLabelFormula(fullScoreCell: string): string {
  return `"รวม "&${CFG}!${fullScoreCell}`;
}

export function scaleSummaryFormula(rawColStart: number, rawColEnd: number, fullScoreCell: string, row: number): string {
  const rawRange = `${colLetter(rawColStart)}${row}:${colLetter(rawColEnd)}${row}`;
  const fullRange = `$${colLetter(rawColStart)}$7:$${colLetter(rawColEnd)}$7`;
  return `IFERROR(ROUND(SUM(${rawRange})/SUM(${fullRange})*${CFG}!${fullScoreCell},0),0)`;
}

export function behaviorSummaryFormula(
  plusCol: number,
  minusCol: number,
  absentCol: number,
  fullScoreCell: string,
  row: number,
  penaltyCell: string
): string {
  const full = `${CFG}!${fullScoreCell}`;
  const plus = `${colLetter(plusCol)}${row}`;
  const minus = `${colLetter(minusCol)}${row}`;
  const absent = `${colLetter(absentCol)}${row}`;
  return `ROUND(MAX(0,MIN(${full},${full}+${plus}-${minus}-${absent}*${CFG}!${penaltyCell})),0)`;
}

export function totalScoreFormula(summaryCols: number[], row: number): string {
  const refs = summaryCols.map((c) => `${colLetter(c)}${row}`).join('+');
  return `ROUND(${refs},0)`;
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

export function totalHeaderFormula(totalFullScoreCell: string): string {
  return `"คะแนนรวม"&CHAR(10)&"("&${CFG}!${totalFullScoreCell}&")"`;
}

export function roomTitleFormula(cfg: ConfigAddresses): string {
  return `"รหัสวิชา  "&${CFG}!${cfg.subjectCode}&"   "&${CFG}!${cfg.subjectName}`;
}

export function roomSubtitleFormula(cfg: ConfigAddresses, roomLabel: string): string {
  const escaped = roomLabel.replace(/"/g, '""');
  return `"ระดับชั้น "&${CFG}!${cfg.level}&"  ${escaped}      ภาคเรียนที่ "&${CFG}!${cfg.semester}&" / "&${CFG}!${cfg.academicYear}&"      ครูผู้สอน : "&${CFG}!${cfg.teacherName}`;
}

export function summaryTitleText(level: string, roomLabel: string): string {
  return `สรุปผลการเรียน  ระดับชั้น ${level}  ${roomLabel}`;
}

export function summarySubtitleFormula(cfg: ConfigAddresses): string {
  return `"รหัสวิชา "&${CFG}!${cfg.subjectCode}&"  "&${CFG}!${cfg.subjectName}&"      ภาคเรียนที่ "&${CFG}!${cfg.semester}&" / "&${CFG}!${cfg.academicYear}&"      ครูผู้สอน : "&${CFG}!${cfg.teacherName}`;
}

export function overviewSubtitleFormula(cfg: ConfigAddresses): string {
  return summarySubtitleFormula(cfg);
}
