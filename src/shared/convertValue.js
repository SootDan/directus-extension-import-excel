export const CASE_MODES = ['none', 'title', 'upper', 'lower'];

const DATE_FIELD_TYPES = ['date', 'dateTime', 'timestamp'];

/**
 * Converts a cell to the text that is imported. Used by the API and by the preview.
 * Returns '' for empty cells and null if the field needs a date and the value is not one.
 */
export function convertValue(value, { caseMode, fieldType } = {}) {
  const text = value === undefined || value === null ? '' : String(value).trim();
  if (text === '') return '';
  if (DATE_FIELD_TYPES.includes(fieldType)) return parseDate(text, fieldType);
  return changeCase(text, caseMode);
}

function changeCase(text, mode) {
  if (mode === 'upper') return text.toUpperCase();
  if (mode === 'lower') return text.toLowerCase();
  if (mode === 'title') {
    // Every group of letters is a word: "NEU-SANDEZ" -> "Neu-Sandez", "O'BRIEN" -> "O'Brien"
    return text.replace(
      /(\p{L}\p{M}*)([\p{L}\p{M}]*)/gu,
      (_, first, rest) => first.toUpperCase() + rest.toLowerCase()
    );
  }
  return text;
}

// Accepts YYYY-MM-DD, DD.MM.YYYY and MM/DD/YYYY, optionally followed by a time.
function parseDate(text, fieldType) {
  const [, datePart, time] = /^(\S+?)(?:[T\s]+(\d.*))?$/.exec(text) ?? [];
  if (!datePart) return null;

  let year, month, day, match;
  if ((match = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(datePart))) [, year, month, day] = match;
  else if ((match = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(datePart))) [, day, month, year] = match;
  else if ((match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(datePart))) [, month, day, year] = match;
  else return null;

  const date = `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
  // Rejects dates that do not exist, such as 1900-02-30
  const parsed = new Date(`${date}T00:00:00Z`);
  if (Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== date) return null;

  return fieldType === 'date' ? date : `${date}T${time || '00:00:00'}`;
}
