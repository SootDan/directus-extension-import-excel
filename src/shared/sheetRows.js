import * as XLSX from 'xlsx';

/**
 * Returns the rows of the first sheet as arrays, ignoring empty rows after the last value.
 *
 * Excel often declares a range down to row 1,048,576 when a whole column is
 * formatted. Converting that range takes several seconds, so it is shortened first.
 * Rows always start at row 1 of the sheet, so `rows[n - 1]` is row n in Excel.
 *
 * Excel stores dates as day counts. Cells with a date format are returned as ISO strings.
 */
export function readRows(data, type) {
  // cellNF keeps the number format, which is the only way to recognise a date
  const workbook = XLSX.read(data, { type, cellNF: true });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet?.['!ref']) return [];

  const date1904 = Boolean(workbook.Workbook?.WBProps?.date1904);
  const range = XLSX.utils.decode_range(sheet['!ref']);
  let lastRow = -1;

  for (const address of Object.keys(sheet)) {
    if (address.startsWith('!')) continue;
    const cell = sheet[address];
    if (cell.v === undefined || cell.v === null || cell.v === '') continue;
    lastRow = Math.max(lastRow, XLSX.utils.decode_cell(address).r);

    const isoDate = toIsoDate(cell, date1904);
    if (isoDate) sheet[address] = { t: 's', v: isoDate };
    else delete cell.z; // otherwise sheet_to_json turns durations into dates
  }

  if (lastRow < 0) return [];

  range.s.r = 0;
  range.e.r = Math.min(range.e.r, lastRow);
  return XLSX.utils.sheet_to_json(sheet, { header: 1, range });
}

// Returns YYYY-MM-DD, YYYY-MM-DDTHH:mm:ss or HH:mm:ss, or null if the cell is not a date.
function toIsoDate(cell, date1904) {
  if (cell.t !== 'n' || !cell.z || !XLSX.SSF.is_date(cell.z)) return null;
  if (/\[[hms]+\]/i.test(cell.z)) return null; // duration such as [h]:mm

  const parts = XLSX.SSF.parse_date_code(cell.v, { date1904 });
  if (!parts) return null;

  const pad = (number, length = 2) => String(number).padStart(length, '0');
  const time = `${pad(parts.H)}:${pad(parts.M)}:${pad(parts.S)}`;
  if (cell.v < 1 && !date1904) return time;

  const date = `${pad(parts.y, 4)}-${pad(parts.m)}-${pad(parts.d)}`;
  return time === '00:00:00' ? date : `${date}T${time}`;
}
