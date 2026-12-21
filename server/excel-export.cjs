const path = require('node:path');
const ExcelJS = require('exceljs');

const TEMPLATE_PATH = path.join(__dirname, '..', 'templates', 'PlantillaTP.xlsx');
const HEADERS = ['#', 'Test Case ID', 'Test Case Title', 'Precondiciones', 'Steps', 'Action', 'Expected Result'];

function httpError(status, message) {
  const error = new Error(message);
  error.status = status;
  return error;
}

function cleanText(value, field, maxLength = 12000) {
  if (typeof value !== 'string' || !value.trim()) throw httpError(400, `${field} es obligatorio.`);
  const text = value.trim();
  if (text.length > maxLength) throw httpError(400, `${field} supera el tamaño permitido.`);
  return text;
}

function cleanSheetName(title, huId, usedNames) {
  let name = `HU-${huId} ${title}`.replace(/[\\/?*:[\]]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31);
  if (!name) name = `HU-${huId}`;
  const base = name;
  let suffix = 2;
  while (usedNames.has(name.toLowerCase())) {
    const ending = ` (${suffix++})`;
    name = `${base.slice(0, 31 - ending.length)}${ending}`;
  }
  usedNames.add(name.toLowerCase());
  return name;
}

function styleCell(target, source) {
  target.style = structuredClone(source.style || {});
}

function textLines(value, width) {
  return Math.max(1, String(value || '').split('\n').reduce((total, line) => total + Math.ceil(Math.max(line.length, 1) / width), 0));
}

function prepareCases(payload) {
  if (!payload || !Number.isSafeInteger(payload.featureId) || payload.featureId <= 0) {
    throw httpError(400, 'La Feature del guion no es válida.');
  }
  if (!Array.isArray(payload.cases) || payload.cases.length === 0 || payload.cases.length > 1000) {
    throw httpError(400, 'Incluye entre 1 y 1000 casos completos para exportar.');
  }

  return payload.cases.map((item, index) => {
    const huId = Number(item?.huId);
    if (!Number.isSafeInteger(huId) || huId <= 0) throw httpError(400, `El caso ${index + 1} no tiene una HU válida.`);
    const id = cleanText(item.id, `ID del caso ${index + 1}`, 80);
    if (!id.startsWith(`${huId}-`)) throw httpError(400, `El ID ${id} no corresponde a la HU #${huId}.`);
    if (!Array.isArray(item.steps) || item.steps.length === 0 || item.steps.length > 100) {
      throw httpError(400, `El caso ${id} debe tener al menos un paso.`);
    }
    const rawTitle = cleanText(item.title, `Título del caso ${id}`, 500);
    const title = item.sourceAdoId
      ? rawTitle.replace(/^(?:\s*\[[^\]]*\]\s*)+/, '').trim()
      : rawTitle;
    if (!title) throw httpError(400, `El caso ${id} no tiene un título descriptivo después de quitar las etiquetas de ADO.`);
    return {
      huId,
      huTitle: cleanText(item.huTitle, `Nombre de la HU #${huId}`, 300),
      id,
      title,
      preconditions: typeof item.preconditions === 'string' ? item.preconditions.trim() : '',
      steps: item.steps.map((step, stepIndex) => ({
        action: cleanText(step?.action, `Acción del paso ${stepIndex + 1} del caso ${id}`),
        expected: cleanText(step?.expected, `Resultado esperado del paso ${stepIndex + 1} del caso ${id}`)
      }))
    };
  });
}

async function exportTestCases(payload) {
  const cases = prepareCases(payload);
  const sourceWorkbook = new ExcelJS.Workbook();
  await sourceWorkbook.xlsx.readFile(TEMPLATE_PATH);
  const sourceSheet = sourceWorkbook.worksheets[0];
  if (!sourceSheet || HEADERS.some((header, index) => sourceSheet.getCell(1, index + 1).value !== header)) {
    throw httpError(500, 'La plantilla de test cases no coincide con las columnas esperadas.');
  }

  const grouped = new Map();
  for (const testCase of cases) {
    const group = grouped.get(testCase.huId) || { title: testCase.huTitle, cases: [] };
    group.cases.push(testCase);
    grouped.set(testCase.huId, group);
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'QA Flow';
  workbook.subject = `Guion de pruebas para Feature ${payload.featureId}`;
  workbook.title = cleanText(payload.featureTitle, 'Nombre de la Feature', 500);
  workbook.created = new Date();
  const usedNames = new Set();
  let sequence = 0;

  for (const [huId, group] of grouped) {
    const sheet = workbook.addWorksheet(cleanSheetName(group.title, huId, usedNames));
    for (let column = 1; column <= 8; column += 1) {
      const sourceColumn = sourceSheet.getColumn(column);
      const targetColumn = sheet.getColumn(column);
      if (sourceColumn.width) targetColumn.width = sourceColumn.width;
      targetColumn.hidden = sourceColumn.hidden;
    }
    sheet.views = structuredClone(sourceSheet.views || []);
    sheet.pageSetup = structuredClone(sourceSheet.pageSetup || {});
    sheet.pageMargins = structuredClone(sourceSheet.pageMargins || {});
    sheet.headerFooter = structuredClone(sourceSheet.headerFooter || {});
    sheet.properties = { ...structuredClone(sourceSheet.properties || {}), tabColor: undefined };

    for (let column = 1; column <= 7; column += 1) {
      const cell = sheet.getCell(1, column);
      cell.value = HEADERS[column - 1];
      styleCell(cell, sourceSheet.getCell(1, column));
    }
    sheet.getRow(1).height = sourceSheet.getRow(1).height;

    let rowNumber = 2;
    for (const testCase of group.cases) {
      const firstRow = rowNumber;
      const lastRow = rowNumber + testCase.steps.length - 1;
      const preconditions = testCase.preconditions || '';
      for (let stepIndex = 0; stepIndex < testCase.steps.length; stepIndex += 1) {
        const row = sheet.getRow(rowNumber);
        const step = testCase.steps[stepIndex];
        const values = stepIndex === 0
          ? [++sequence, testCase.id, testCase.title, preconditions, stepIndex + 1, step.action, step.expected]
          : [null, null, null, null, stepIndex + 1, step.action, step.expected];
        for (let column = 1; column <= 7; column += 1) {
          const cell = row.getCell(column);
          styleCell(cell, sourceSheet.getCell(2, column));
          cell.value = values[column - 1];
        }
        const actionLines = textLines(step.action, 58);
        const expectedLines = textLines(step.expected, 58);
        const caseLines = Math.ceil(Math.max(textLines(testCase.title, 38), textLines(preconditions, 38)) / testCase.steps.length);
        row.height = Math.max(30, Math.max(actionLines, expectedLines, caseLines, 2) * 15);
        rowNumber += 1;
      }
      if (lastRow > firstRow) {
        for (let column = 1; column <= 4; column += 1) {
          sheet.mergeCells(firstRow, column, lastRow, column);
        }
      }
      sheet.getRow(rowNumber).height = 8;
      rowNumber += 1;
    }
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    buffer: Buffer.from(buffer),
    caseCount: cases.length,
    sheetCount: grouped.size
  };
}

module.exports = { exportTestCases };
