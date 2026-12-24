import * as XLSX from 'xlsx';

/**
 * Returns the rows of a sheet as arrays, ignoring empty rows after the last value.
 *
 * Excel often declares a range down to row 1,048,576 when a whole column is
 * formatted. Converting that range takes several seconds, so it is shortened first.
 * The start of the range is kept, so row and column positions do not change.
 */
export function sheetToRows(sheet) {
  if (!sheet?.['!ref']) return [];

  const range = XLSX.utils.decode_range(sheet['!ref']);
  let lastRow = -1;

  for (const address of Object.keys(sheet)) {
    if (address.startsWith('!')) continue;
    const { v } = sheet[address];
    if (v === undefined || v === null || v === '') continue;
    lastRow = Math.max(lastRow, XLSX.utils.decode_cell(address).r);
  }

  if (lastRow < range.s.r) return [];

  range.e.r = Math.min(range.e.r, lastRow);
  return XLSX.utils.sheet_to_json(sheet, { header: 1, range });
}
