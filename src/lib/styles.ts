import type { Cell, Fill, Font, Border, Alignment } from 'exceljs';

export const FONT_NAME = 'TH Sarabun New';

export const COLOR = {
  blueInput: 'FF0000FF', // ครูกรอกเอง
  black: 'FF000000', // สูตร/ข้อความปกติ
  green: 'FF008000', // ดึงจากชีต "ตั้งค่ารายวิชา"
  gray: 'FF808080', // ป้ายสัญลักษณ์ (+/-/×)
  red: 'FFC00000', // หัวเรื่อง / คำเตือน
  white: 'FFFFFFFF',
  yellowFill: 'FFFFF2CC', // ช่องคะแนนเต็ม / ช่องกรอกข้อมูล
  goldFill: 'FFFFD966', // ผลรวมคะแนนเต็ม / หัวคอลัมน์คะแนนรวม-เกรด
  bannerFill: 'FF305496', // แถบหัวข้อทั่วไป
  fixedHeaderFill: 'FF404040', // หัวคอลัมน์เลขที่/เลขประจำตัว/ชื่อ-สกุล
  remarkHeaderFill: 'FFF2F2F2', // หัวคอลัมน์หมายเหตุ
  dangerFill: 'FFFFC7CE', // ขร. / คะแนนรวมต่ำกว่า 50
  dangerText: 'FF9C0006',
};

export function font(opts: Partial<Font> = {}): Partial<Font> {
  return { name: FONT_NAME, size: 14, ...opts };
}

export function blueInputFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.blueInput }, ...opts });
}

export function blackFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.black }, ...opts });
}

export function greenFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.green }, ...opts });
}

export function grayFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.gray }, ...opts });
}

export function redFont(opts: Partial<Font> = {}): Partial<Font> {
  return font({ color: { argb: COLOR.red }, ...opts });
}

export function solidFill(argbWithAlpha: string): Fill {
  return { type: 'pattern', pattern: 'solid', fgColor: { argb: argbWithAlpha } };
}

export const THIN_BORDER: Partial<Border> = { style: 'thin', color: { argb: 'FF808080' } };

export function allBorders(): Partial<Record<'top' | 'left' | 'bottom' | 'right', Partial<Border>>> {
  return { top: THIN_BORDER, left: THIN_BORDER, bottom: THIN_BORDER, right: THIN_BORDER };
}

export const CENTER: Partial<Alignment> = { horizontal: 'center', vertical: 'middle', wrapText: true };
export const LEFT_MID: Partial<Alignment> = { horizontal: 'left', vertical: 'middle', wrapText: true };
export const RIGHT_MID: Partial<Alignment> = { horizontal: 'right', vertical: 'middle' };

export function styleCell(
  cell: Cell,
  opts: {
    font?: Partial<Font>;
    fill?: Fill;
    align?: Partial<Alignment>;
    border?: boolean;
    numFmt?: string;
  }
) {
  if (opts.font) cell.font = opts.font;
  if (opts.fill) cell.fill = opts.fill;
  if (opts.align) cell.alignment = opts.align;
  if (opts.border) cell.border = allBorders();
  if (opts.numFmt) cell.numFmt = opts.numFmt;
}
