const ExcelJS = require('exceljs');

const HEADERS = ['#', 'Test Case ID', 'Test Case Title', 'Precondiciones', 'Steps', 'Action', 'Expected Result'];

function cellText(cell) {
  const value = cell?.value;
  if (value === null || value === undefined) return '';
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return String(value).trim();
  if (Array.isArray(value.richText)) return value.richText.map(part => part.text || '').join('').trim();
  if (typeof value.text === 'string') return value.text.trim();
  if (value.result !== undefined) return String(value.result ?? '').trim();
  return '';
}

function huIdFromSheet(name) {
  const match = /\bHU[\s_-]*(\d+)\b/i.exec(name || '');
  return match ? Number(match[1]) : null;
}

function parseWorksheet(sheet) {
  const actualHeaders = HEADERS.map((_, index) => cellText(sheet.getCell(1, index + 1)).replace(/\s+/g, ' ').toLowerCase());
  const expectedHeaders = HEADERS.map(header => header.toLowerCase());
  if (actualHeaders.some((header, index) => header !== expectedHeaders[index])) {
    return { name: sheet.name, huId: null, cases: [], validFormat: false };
  }

  const cases = [];
  let current = null;
  for (let rowNumber = 2; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const id = cellText(row.getCell(2));
    const title = cellText(row.getCell(3));
    const preconditions = cellText(row.getCell(4));
    const action = cellText(row.getCell(6));
    const expected = cellText(row.getCell(7));
    const hasContent = Boolean(id || title || preconditions || action || expected);
    if (!hasContent) {
      current = null;
      continue;
    }

    const startsAnotherCase = Boolean(id && (!current || current.sourceId !== id)) ||
      Boolean(!id && title && current && current.title && title !== current.title);
    if (startsAnotherCase || !current) {
      current = { sourceId: id, title, preconditions, steps: [] };
      cases.push(current);
    } else {
      if (!current.title && title) current.title = title;
      if (!current.preconditions && preconditions) current.preconditions = preconditions;
    }

    if (action || expected) current.steps.push({ action, expected });
  }

  const sheetId = huIdFromSheet(sheet.name);
  const idMatch = cases.map(item => /^(\d+)-\d{3}$/.exec(item.sourceId || '')).find(Boolean);
  const huId = sheetId || (idMatch ? Number(idMatch[1]) : null);
  return {
    name: sheet.name,
    huId,
    cases: cases.map(item => ({ ...item, huId })),
    validFormat: true
  };
}

async function importTestCaseWorkbook(buffer) {
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch {
    const error = new Error('No pude leer el archivo. Selecciona un Excel .xlsx válido.');
    error.status = 400;
    throw error;
  }

  const sheets = workbook.worksheets.map(parseWorksheet);
  const recognized = sheets.filter(sheet => sheet.validFormat && sheet.cases.length > 0);
  if (!recognized.length) {
    const error = new Error('No encontré hojas con las columnas de la plantilla de test cases.');
    error.status = 422;
    throw error;
  }
  return {
    sheets: recognized,
    skippedSheets: sheets.filter(sheet => !sheet.validFormat).map(sheet => sheet.name),
    totalCases: recognized.reduce((total, sheet) => total + sheet.cases.length, 0)
  };
}

module.exports = { importTestCaseWorkbook };
