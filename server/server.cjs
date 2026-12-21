const http = require('node:http');
const { exportTestCases } = require('./excel-export.cjs');
const { importTestCaseWorkbook } = require('./excel-import.cjs');

const HOST = '127.0.0.1';
const PORT = Number(process.env.API_PORT || 3000);
const MAX_BODY_BYTES = 8 * 1024 * 1024;
const MAX_UPLOAD_BYTES = 20 * 1024 * 1024;
const STORY_TYPES = new Set([
  'user story',
  'historia de usuario',
  'product backlog item',
  'requirement',
  'requisito'
]);

class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function sendJson(response, status, body) {
  response.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store'
  });
  response.end(JSON.stringify(body));
}

async function readJson(request) {
  let body = '';
  for await (const chunk of request) {
    body += chunk;
    if (Buffer.byteLength(body, 'utf8') > MAX_BODY_BYTES) {
      throw new HttpError(413, 'El guion supera el tamaño permitido para exportar.');
    }
  }
  try {
    return JSON.parse(body);
  } catch {
    throw new HttpError(400, 'El contenido del guion no es JSON válido.');
  }
}

async function readBuffer(request) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > MAX_UPLOAD_BYTES) throw new HttpError(413, 'El Excel supera el límite de 20 MB.');
    chunks.push(chunk);
  }
  if (!size) throw new HttpError(400, 'Selecciona un archivo Excel para importar.');
  return Buffer.concat(chunks);
}

function configuration() {
  const adoPath = process.env.ADO_PATH?.trim();
  const pat = process.env.ADO_PAT?.trim();
  if (!adoPath || !pat) {
    throw new HttpError(503, 'Configura ADO_PATH y ADO_PAT en el archivo .env local.');
  }

  let baseUrl;
  try {
    baseUrl = new URL(`${adoPath.replace(/\/+$/, '')}/`);
  } catch {
    throw new HttpError(500, 'ADO_PATH no es una URL válida.');
  }
  if (baseUrl.protocol !== 'https:' || baseUrl.username || baseUrl.password) {
    throw new HttpError(500, 'ADO_PATH debe usar HTTPS y no incluir credenciales.');
  }
  return { baseUrl, pat };
}

async function adoGet(path, params = {}) {
  const { baseUrl, pat } = configuration();
  const url = new URL(path, baseUrl);
  for (const [key, value] of Object.entries(params)) url.searchParams.set(key, value);

  let response;
  try {
    response = await fetch(url, {
      headers: {
        Authorization: `Basic ${Buffer.from(`:${pat}`).toString('base64')}`,
        Accept: 'application/json'
      },
      signal: AbortSignal.timeout(20000)
    });
  } catch {
    throw new HttpError(502, 'No se pudo conectar con Azure DevOps. Revisa la red e inténtalo de nuevo.');
  }

  if (!response.ok) {
    if (response.status === 401 || response.status === 403) {
      throw new HttpError(502, 'Azure DevOps rechazó el acceso. Revisa el PAT y sus permisos de lectura.');
    }
    if (response.status === 404) {
      throw new HttpError(404, 'No se encontró el elemento en Azure DevOps o tu cuenta no tiene acceso.');
    }
    throw new HttpError(502, `Azure DevOps respondió con el estado ${response.status}.`);
  }
  return response.json();
}

function relationId(url) {
  const match = /\/(\d+)\/?$/.exec(url || '');
  return match ? Number(match[1]) : null;
}

function htmlToText(value) {
  let text = String(value || '').replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1');
  const entities = {
    '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'", '&nbsp;': ' ', '&#39;': "'"
  };
  for (let pass = 0; pass < 3; pass += 1) {
    text = text
      .replace(/&#x([\da-f]{1,6});/gi, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
      .replace(/&#(\d{1,7});/g, (_, number) => String.fromCodePoint(Number(number)))
      .replace(/&(?:lt|gt|quot|apos|nbsp);|&#39;/gi, entity => entities[entity.toLowerCase()] || entity)
      .replace(/&amp;/gi, '&');
  }
  return text
    .replace(/<br\s*\/?\s*>/gi, '\n')
    .replace(/<\/(p|div|li|tr|h[1-6])\s*>/gi, '\n')
    .replace(/<[^>]*>/g, ' ')
    .replace(/[\t\u00a0 ]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function parseAdoSteps(xml) {
  const steps = [];
  for (const stepMatch of String(xml || '').matchAll(/<step\b[^>]*>([\s\S]*?)<\/step>/gi)) {
    const values = [...stepMatch[1].matchAll(/<parameterizedString\b[^>]*>([\s\S]*?)<\/parameterizedString>/gi)]
      .map(match => htmlToText(match[1]));
    if (values[0] || values[1]) steps.push({ action: values[0] || '', expected: values[1] || '' });
  }
  return steps;
}

const TEST_CASE_FIELDS = 'System.Id,System.Title,System.WorkItemType,System.State,System.Parent,System.Description,Microsoft.VSTS.TCM.Steps';

async function getWorkItems(ids, fields) {
  const result = [];
  for (let offset = 0; offset < ids.length; offset += 200) {
    const batch = ids.slice(offset, offset + 200);
    if (!batch.length) continue;
    const data = await adoGet('_apis/wit/workitems', {
      ids: batch.join(','),
      fields,
      'api-version': '7.1'
    });
    result.push(...(data.value || []));
  }
  return result;
}

async function readFeature(featureId) {
  const feature = await adoGet(`_apis/wit/workitems/${featureId}`, {
    '$expand': 'relations',
    'api-version': '7.1'
  });
  const featureType = String(feature.fields?.['System.WorkItemType'] || '').toLowerCase();
  if (featureType !== 'feature') {
    throw new HttpError(422, `El elemento #${featureId} es de tipo ${feature.fields?.['System.WorkItemType'] || 'desconocido'}, no Feature.`);
  }

  const childIds = [...new Set((feature.relations || [])
    .filter((relation) => relation.rel === 'System.LinkTypes.Hierarchy-Forward')
    .map((relation) => relationId(relation.url))
    .filter((id) => id !== null))];
  const directChildren = await getWorkItems(childIds, 'System.Id,System.Title,System.WorkItemType,System.State');
  const stories = directChildren.filter((item) => STORY_TYPES.has(
    String(item.fields?.['System.WorkItemType'] || '').trim().toLowerCase()
  ));

  const bugToStories = new Map();
  const testCaseToStories = new Map();
  const testCaseToTasks = new Map();
  const testCaseItems = new Map();
  for (const story of stories) {
    const details = await adoGet(`_apis/wit/workitems/${story.id}`, {
      '$expand': 'relations',
      'api-version': '7.1'
    });
    const relatedIds = (details.relations || [])
      .filter((relation) => relation.rel === 'System.LinkTypes.Hierarchy-Forward' || relation.rel === 'System.LinkTypes.Related')
      .map((relation) => relationId(relation.url))
      .filter((id) => id !== null);
    const linkedItems = await getWorkItems([...new Set(relatedIds)], TEST_CASE_FIELDS);
    for (const linkedItem of linkedItems) {
      const type = String(linkedItem.fields?.['System.WorkItemType'] || '').trim().toLowerCase();
      if (type === 'bug') {
        const storyIds = bugToStories.get(linkedItem.id) || new Set();
        storyIds.add(story.id);
        bugToStories.set(linkedItem.id, storyIds);
      } else if (type === 'test case') {
        const storyIds = testCaseToStories.get(linkedItem.id) || new Set();
        storyIds.add(story.id);
        testCaseToStories.set(linkedItem.id, storyIds);
        testCaseItems.set(linkedItem.id, linkedItem);
      } else if (type === 'task' && /^\[tp\]/i.test(String(linkedItem.fields?.['System.Title'] || '').trim())) {
        const task = await adoGet(`_apis/wit/workitems/${linkedItem.id}`, {
          '$expand': 'relations',
          'api-version': '7.1'
        });
        const taskCaseIds = [...new Set((task.relations || [])
          .filter((relation) => relation.rel === 'System.LinkTypes.Hierarchy-Forward')
          .map((relation) => relationId(relation.url))
          .filter((id) => id !== null))];
        const taskCases = await getWorkItems(taskCaseIds, TEST_CASE_FIELDS);
        for (const testCase of taskCases) {
          if (String(testCase.fields?.['System.WorkItemType'] || '').trim().toLowerCase() !== 'test case') continue;
          const storyIds = testCaseToStories.get(testCase.id) || new Set();
          storyIds.add(story.id);
          testCaseToStories.set(testCase.id, storyIds);
          const taskIds = testCaseToTasks.get(testCase.id) || new Set();
          taskIds.add(task.id);
          testCaseToTasks.set(testCase.id, taskIds);
          testCaseItems.set(testCase.id, testCase);
        }
      }
    }
  }

  const bugItems = await getWorkItems([...bugToStories.keys()], 'System.Id,System.Title,System.WorkItemType,System.State');
  const bugs = bugItems
    .filter((item) => String(item.fields?.['System.WorkItemType'] || '').toLowerCase() === 'bug')
    .map((item) => ({
      id: item.id,
      title: item.fields?.['System.Title'] || `Bug ${item.id}`,
      state: item.fields?.['System.State'] || 'Unknown',
      huIds: [...(bugToStories.get(item.id) || [])]
    }));

  const adoTestCases = [...testCaseItems.values()].map((item) => ({
    adoId: item.id,
    title: item.fields?.['System.Title'] || `Test Case ${item.id}`,
    state: item.fields?.['System.State'] || 'Unknown',
    preconditions: htmlToText(item.fields?.['System.Description'] || ''),
    steps: parseAdoSteps(item.fields?.['Microsoft.VSTS.TCM.Steps'] || ''),
    huIds: [...(testCaseToStories.get(item.id) || [])],
    taskIds: [...(testCaseToTasks.get(item.id) || [])]
  }));

  const { baseUrl } = configuration();
  return {
    feature: {
      id: feature.id,
      title: feature.fields?.['System.Title'] || `Feature ${feature.id}`,
      state: feature.fields?.['System.State'] || '',
      url: new URL(`_workitems/edit/${feature.id}`, baseUrl).href
    },
    stories: stories.map((item) => ({
      id: item.id,
      title: item.fields?.['System.Title'] || `HU ${item.id}`,
      state: item.fields?.['System.State'] || '',
      testCases: adoTestCases.filter(testCase => testCase.huIds.includes(item.id))
    })),
    bugs
  };
}

const server = http.createServer(async (request, response) => {
  const url = new URL(request.url, `http://${HOST}:${PORT}`);
  const match = /^\/api\/features\/(\d+)$/.exec(url.pathname);
  if (request.method === 'POST' && url.pathname === '/api/exports/test-cases') {
    try {
      const payload = await readJson(request);
      const result = await exportTestCases(payload);
      response.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="Guion_Pruebas_${payload.featureId}.xlsx"`,
        'Cache-Control': 'no-store',
        'X-Exported-Cases': String(result.caseCount),
        'X-Exported-Sheets': String(result.sheetCount)
      });
      response.end(result.buffer);
    } catch (error) {
      const status = error instanceof HttpError ? error.status : Number(error?.status) || 500;
      sendJson(response, status, {
        error: status < 500 && error instanceof Error
          ? error.message
          : 'No se pudo generar el Excel con la plantilla. Revisa los datos e inténtalo de nuevo.'
      });
    }
    return;
  }
  if (request.method === 'POST' && url.pathname === '/api/import/test-cases') {
    try {
      const result = await importTestCaseWorkbook(await readBuffer(request));
      sendJson(response, 200, result);
    } catch (error) {
      const status = error instanceof HttpError ? error.status : Number(error?.status) || 500;
      sendJson(response, status, { error: error instanceof Error ? error.message : 'No se pudo importar el Excel.' });
    }
    return;
  }
  if (request.method === 'GET' && match) {
    const id = Number(match[1]);
    if (!Number.isSafeInteger(id) || id <= 0) {
      sendJson(response, 400, { error: 'Ingresa un ID de Feature válido.' });
      return;
    }
    try {
      sendJson(response, 200, await readFeature(id));
    } catch (error) {
      sendJson(response, error instanceof HttpError ? error.status : 500, {
        error: error instanceof Error ? error.message : 'Ocurrió un error al consultar Azure DevOps.'
      });
    }
    return;
  }
  sendJson(response, 404, { error: 'Ruta no encontrada.' });
});

server.listen(PORT, HOST, () => {
  console.log(`API de QA disponible en http://${HOST}:${PORT}`);
});
