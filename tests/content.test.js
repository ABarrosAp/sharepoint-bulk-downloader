'use strict';

// Rodar com: node --test
// content.js é um content script: aqui ele é carregado com chrome e fetch simulados.
// Todos os GUIDs, nomes e textos são fictícios.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const MANIFEST = JSON.parse(fs.readFileSync(path.join(ROOT, 'manifest.json'), 'utf8'));
const SOURCES = MANIFEST.content_scripts[0].js.map(file => fs.readFileSync(path.join(ROOT, file), 'utf8'));
const SITE = 'https://exemplo.sharepoint.com/sites/Teste';
const SITE_ID = '00112233-4455-6677-8899-aabbccddeeff';
const WEB_ID = '11111111-2222-3333-4444-555555555555';
const LIST_ID = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
const ITEM_ID = '12345678-1234-1234-1234-123456789abc';

function response(body, status = 200, headers = {}, url = '') {
  return {
    url,
    status,
    ok: status >= 200 && status < 300,
    headers: { get: name => headers[name] ?? null },
    json: async () => body,
    text: async () => JSON.stringify(body)
  };
}

/** Carrega content.js; `route(url)` devolve a resposta simulada. */
function load(route = () => response({})) {
  const calls = [];
  const waits = [];
  const context = vm.createContext({
    console, URL, btoa,
    window: {},
    setTimeout: (fn, ms) => { waits.push(ms); fn(); },
    fetch: async url => { calls.push(url); return route(url, calls); },
    chrome: { runtime: { onMessage: { addListener() {} }, sendMessage: async () => {} } }
  });
  SOURCES.forEach(source => vm.runInContext(source, context));
  return { context, calls, waits };
}

const plain = value => JSON.parse(JSON.stringify(value));

function transcriptRoute(transcripts) {
  return url => {
    if (url.includes('/_api/site?')) return response({ Id: SITE_ID });
    if (url.includes('/_api/web?')) return response({ Id: WEB_ID });
    if (url.endsWith('/media/transcripts')) return transcripts;
    if (url.includes('/content?format=json')) return response({ entries: [{ text: 'Olá' }] });
    throw new Error(`URL não prevista: ${url}`);
  };
}

test('buildDriveId junta os três GUIDs no formato .NET', () => {
  const driveId = load().context.buildDriveId(SITE_ID, WEB_ID, LIST_ID);
  const bytes = Buffer.from(driveId.slice(2), 'base64url');
  assert.match(driveId, /^b![\w-]{64}$/);
  assert.equal(bytes.length, 48);
  assert.equal(bytes.subarray(0, 16).toString('hex'), '33221100554477668899aabbccddeeff');
});

test('fetchTranscripts baixa o conteúdo e calcula o drive uma vez só', async () => {
  const { context, calls } = load(transcriptRoute(
    response({ value: [{ id: 't1', languageTag: 'pt-BR', isDefault: true }] })
  ));
  const result = plain(await context.fetchTranscripts(SITE, LIST_ID, ITEM_ID));
  await context.fetchTranscripts(SITE, LIST_ID, ITEM_ID);

  assert.deepEqual(result, [{ language: 'pt-BR', isDefault: true, content: { entries: [{ text: 'Olá' }] } }]);
  assert.equal(calls.filter(url => url.includes('/_api/site?')).length, 1);
  assert.ok(calls.some(url => url.endsWith(`/items/${ITEM_ID}/media/transcripts/t1/content?format=json`)));
});

test('gravação sem transcrição devolve lista vazia', async () => {
  const { context } = load(transcriptRoute(response({ value: [] })));
  assert.deepEqual(plain(await context.fetchTranscripts(SITE, LIST_ID, ITEM_ID)), []);
});

test('erro de acesso e resposta inesperada lançam erro, não "sem transcrição"', async () => {
  for (const failure of [response({}, 403), response({}, 404), response({})]) {
    const { context } = load(transcriptRoute(failure));
    await assert.rejects(context.fetchTranscripts(SITE, LIST_ID, ITEM_ID));
  }
});

test('limite do SharePoint interrompe sem insistir', async () => {
  const cases = [
    [response({}, 429, { 'Retry-After': '7' }), 7],
    [response({}, 503), null],
    [response({}, 406, {}, 'https://exemplo.sharepoint.com/_layouts/15/Throttle.htm'), null],
    [response({}, 200, {}, 'https://exemplo.sharepoint.com/_layouts/15/Throttle.htm'), null]
  ];
  for (const [throttled, retryAfterSeconds] of cases) {
    const { context, calls } = load(() => throttled);
    await assert.rejects(context.spFetchJson(SITE), { name: 'ThrottledError', retryAfterSeconds });
    assert.equal(calls.length, 1);
  }
});

test('chamadas seguidas são espaçadas', async () => {
  const { context, waits } = load();
  await Promise.all([1, 2, 3].map(() => context.spFetchJson(SITE)));
  assert.equal(waits.length, 2);
  assert.ok(waits[0] > 900 && waits[1] > 1900, waits.join());
});

test('listagem para na primeira subpasta bloqueada', async () => {
  const folder = name => ({ FileLeafRef: name, FileRef: `/sites/Teste/Docs/${name}`, FSObjType: '1' });
  let listings = 0;
  const { context } = load(url => {
    if (url.includes('/lists?')) {
      return response({ value: [{ Id: LIST_ID, Title: 'Docs', RootFolder: { ServerRelativeUrl: '/sites/Teste/Docs' } }] });
    }
    if (url.endsWith('/contextinfo')) return response({ FormDigestValue: 'x', FormDigestTimeoutSeconds: 1800 });
    listings++;
    return listings === 1 ? response({ Row: [folder('A'), folder('B')] }) : response({}, 429);
  });
  context.console = { ...console, error() {} };
  await assert.rejects(
    context.listFilesRecursive(SITE, 'https://exemplo.sharepoint.com', '/sites/Teste/Docs', 'Saida', true),
    { name: 'ThrottledError' }
  );
  assert.equal(listings, 2);
});

test('listagem devolve os identificadores usados na transcrição', async () => {
  const { context } = load(url => {
    if (url.includes('/lists?')) {
      return response({ value: [{ Id: LIST_ID, Title: 'Docs', RootFolder: { ServerRelativeUrl: '/sites/Teste/Docs' } }] });
    }
    if (url.endsWith('/contextinfo')) return response({ FormDigestValue: 'x', FormDigestTimeoutSeconds: 1800 });
    return response({ Row: [{
      FileLeafRef: 'Reunião.mp4', FileRef: '/sites/Teste/Docs/Reunião.mp4', FSObjType: '0',
      File_x0020_Size: '10', UniqueId: `{${ITEM_ID.toUpperCase()}}`
    }] });
  });
  const [file] = await context.listFilesRecursive(SITE, 'https://exemplo.sharepoint.com', '/sites/Teste/Docs', 'Saida', true);
  assert.equal(file.uniqueId, ITEM_ID);
  assert.equal(file.listId, LIST_ID);
  assert.equal(file.localPath, 'Saida/Reunião.mp4');
});
