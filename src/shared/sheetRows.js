import * as XLSX from 'xlsx';

/**
 * Returns the rows of a sheet as arrays, ignoring empty rows after the last value.
 *
 * Excel often declares a range down to row 1,048,576 when a whole column is
 * formatted. Converting that range takes several seconds, so it is shortened first.
 * Rows always start at row 1 of the sheet, so `rows[n - 1]` is row n in Excel.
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

  if (lastRow < 0) return [];

  range.s.r = 0;
  range.e.r = Math.min(range.e.r, lastRow);
  return XLSX.utils.sheet_to_json(sheet, { header: 1, range });
}
