'use strict';

// ============================================================
// State
// ============================================================

let spTabId     = null;
let spInfo      = null;
let dirHandle   = null;
let fileQueue   = [];          // tudo o que foi listado
let selectedFiles = new Set(); // itens de fileQueue marcados para baixar
let isRunning   = false;
let isPaused    = false;
let isCancelled = false;
let downloadAbort = new AbortController(); // interrompe o arquivo em download ao cancelar
let resumeAt    = null;   // retomada automática após limite do SharePoint (ms) ou null

const session = {
  totalFiles: 0, completedFiles: 0, failedFiles: 0, skippedFiles: 0, noTranscriptFiles: 0, totalBytes: 0
};

const REPORT_FILE_NAME = '_relatorio-transcricoes.csv';
const REPORT_STATUS = {
  pending: 'Não processada', ok: 'Baixada', skipped: 'Já existia',
  'no-transcript': 'Sem transcrição', failed: 'Falha', unselected: 'Não selecionada'
};

let queueMode        = 'files';    // modo em que a fila atual foi listada
let transcriptReport = new Map();  // localPath → linha do relatório; sobrevive a "Tentar novamente"

let completedEntries = [];  // { name, localPath, size, status, error, time }
let failedEntries    = [];  // same shape — used for retry
let logEntries       = [];  // { time, level, message, detail }
let statsInterval    = null;

// ============================================================
// Speed Tracker  (5-second rolling window)
// ============================================================

const speedTracker = (() => {
  const WINDOW = 5000;
  let samples   = [];   // [{ time, cumBytes }]
  let cumBytes  = 0;
  let startTime = null;
  let pausedAt  = null;

  // Tempo de execução, sem contar as pausas
  const elapsedSeconds = () => (startTime ? ((pausedAt ?? Date.now()) - startTime) / 1000 : 0);

  return {
    reset() { samples = []; cumBytes = 0; startTime = Date.now(); pausedAt = null; },
    pause()  { pausedAt ??= Date.now(); },
    resume() { if (pausedAt) startTime += Date.now() - pausedAt; pausedAt = null; },
    record(bytes) {
      cumBytes += bytes;
      const now = Date.now();
      samples.push({ time: now, bytes: cumBytes });
      const cutoff = now - WINDOW;
      while (samples.length > 1 && samples[0].time < cutoff) samples.shift();
    },
    speed() {
      if (samples.length < 2) return 0;
      const f = samples[0], l = samples[samples.length - 1];
      const dt = (l.time - f.time) / 1000;
      return dt > 0.2 ? (l.bytes - f.bytes) / dt : 0;
    },
    avgSpeed() {
      const dt = elapsedSeconds();
      return dt > 0 ? cumBytes / dt : 0;
    },
    total()   { return cumBytes; },
    elapsed: elapsedSeconds
  };
})();

// ============================================================
// Log module
// ============================================================

function addLog(level, message, detail = '') {
  const entry = { time: Date.now(), level, message, detail };
  logEntries.push(entry);
  renderLogEntry(entry);
  setText('badge-log', logEntries.length);
  setText('log-count', `${logEntries.length} entrada(s)`);
}

function renderLogEntry(entry) {
  const list = document.getElementById('log-list');
  if (!list) return;

  const d = document.createElement('div');
  d.className = `log-entry log-${entry.level}`;
  const t = new Date(entry.time).toLocaleTimeString('pt-BR');
  d.innerHTML =
    `<span class="log-time">${t}</span>` +
    `<span class="log-lvl">${entry.level.toUpperCase()}</span>` +
    `<span class="log-msg">${esc(entry.message)}</span>` +
    (entry.detail ? `<span class="log-detail">${esc(entry.detail)}</span>` : '');
  list.appendChild(d);

  // Auto-scroll if near bottom
  if (list.scrollHeight - list.scrollTop - list.clientHeight < 80) {
    list.scrollTop = list.scrollHeight;
  }

  // Keep DOM lean (max 600 rows visible)
  while (list.childElementCount > 600) list.removeChild(list.firstChild);
}

// ============================================================
// Completed / Failed entries
// ============================================================

function addCompleted(file, status, error = '') {
  const entry = { name: file.name, localPath: file.localPath, size: file.size || 0, status, error, time: Date.now() };
  completedEntries.push(entry);
  if (status === 'failed') failedEntries.push({ ...file });
  renderCompletedEntry(entry);

  setText('badge-completed', completedEntries.length);
  updateCompletedSummary();

  const retryBtn = document.getElementById('btn-retry-failed');
  if (retryBtn && failedEntries.length > 0) {
    retryBtn.classList.remove('hidden');
    retryBtn.textContent = `Tentar novamente (${failedEntries.length} falha${failedEntries.length > 1 ? 's' : ''})`;
  }
}

function renderCompletedEntry(entry) {
  const list = document.getElementById('completed-list');
  if (!list) return;

  const icon    = { ok: '✓', failed: '✗', skipped: '–', 'no-transcript': '○' }[entry.status];
  const cls     = { ok: 'ci-ok', failed: 'ci-fail', skipped: 'ci-skip', 'no-transcript': 'ci-none' }[entry.status];
  const t       = new Date(entry.time).toLocaleTimeString('pt-BR');

  const d = document.createElement('div');
  d.className = `completed-item ${cls}`;
  d.title = entry.status === 'failed' ? `ERRO: ${entry.error}`
    : entry.status === 'no-transcript' ? `Sem transcrição: ${entry.localPath}`
    : entry.localPath;
  d.innerHTML =
    `<span class="ci-icon">${icon}</span>` +
    `<span class="ci-path">${esc(entry.localPath)}</span>` +
    `<span class="ci-meta">${entry.size > 0 ? formatSize(entry.size) : ''} <span class="ci-time">${t}</span></span>`;
  list.appendChild(d);

  if (isRunning) list.scrollTop = list.scrollHeight;
}

function updateCompletedSummary() {
  const ok      = completedEntries.filter(e => e.status === 'ok').length;
  const failed  = completedEntries.filter(e => e.status === 'failed').length;
  const skipped = completedEntries.filter(e => e.status === 'skipped').length;
  const none    = completedEntries.filter(e => e.status === 'no-transcript').length;
  setText('completed-summary',
    `${ok} ok${failed > 0 ? ` · ${failed} falha(s)` : ''}${skipped > 0 ? ` · ${skipped} ignorado(s)` : ''}` +
    (none > 0 ? ` · ${none} sem transcrição` : '')
  );
}

// ============================================================
// Boot
// ============================================================

document.addEventListener('DOMContentLoaded', async () => {
  setText('app-version', `v${chrome.runtime.getManifest().version}`);
  setupButtons();
  updateModeUI();
  await loadSharePointTabs();
  await tryRestoreDirectory();
});

function setupButtons() {
  on('btn-refresh-tabs',  loadSharePointTabs);
  on('btn-pick-dir',      pickDirectory);
  on('btn-scan',          scanFiles);
  on('btn-start',         () => startDownloads(fileQueue.filter(file => selectedFiles.has(file))));
  on('btn-select-all',    () => selectFiltered(true));
  on('btn-select-none',   () => selectFiltered(false));
  on('btn-pause',         pauseDownloads);
  on('btn-resume',        resumeDownloads);
  on('btn-cancel',        cancelDownloads);
  on('btn-change-tab',    showTabSelector);
  on('btn-manual-apply',  applyManualPath);
  on('btn-export-log',    exportLog);
  on('btn-clear-log',     clearLog);
  on('btn-retry-failed',  retryFailed);

  document.getElementById('file-filter').addEventListener('input', renderFileList);

  document.querySelectorAll('input[name="download-mode"]').forEach(input =>
    input.addEventListener('change', onModeChange)
  );

  document.querySelectorAll('.tab-nav-btn').forEach(btn =>
    btn.addEventListener('click', () => switchTab(btn.dataset.tab))
  );
}

// ============================================================
// Tab navigation
// ============================================================

function switchTab(name) {
  document.querySelectorAll('.tab-nav-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === name));
  document.querySelectorAll('.tab-pane').forEach(p => p.classList.toggle('hidden', p.id !== `tab-${name}`));
}

// ============================================================
// SharePoint tab connection
// ============================================================

async function loadSharePointTabs() {
  const tabs = await chrome.tabs.query({ url: 'https://*.sharepoint.com/*' });
  const listEl = document.getElementById('sp-tab-list');
  listEl.innerHTML = '';

  if (tabs.length === 0) { show('sp-tab-none'); return; }
  hide('sp-tab-none');

  const { lastSpTabId } = await chrome.storage.session.get('lastSpTabId');
  for (const tab of tabs) {
    const btn = document.createElement('button');
    btn.className = 'tab-btn' + (tab.id === lastSpTabId ? ' preferred' : '');
    btn.textContent = tab.title || tab.url;
    btn.title = tab.url;
    btn.addEventListener('click', () => connectToTab(tab));
    listEl.appendChild(btn);
  }

  const preferred = tabs.find(t => t.id === lastSpTabId) || (tabs.length === 1 ? tabs[0] : null);
  if (preferred) connectToTab(preferred);
}

async function connectToTab(tab) {
  spTabId = tab.id;
  hide('sp-tab-area');
  show('sp-connected');

  try {
    await ensureContentScript(tab.id);
    const info = await sendToContent(tab.id, { type: 'GET_INFO' });

    if (!info?.folderPath) {
      document.getElementById('folder-path').textContent = 'Pasta não detectada';
      document.getElementById('folder-path').style.color = '#a4262c';
      show('manual-path-panel');
      setStatus('Pasta não detectada. Informe o caminho manualmente.', 'warn');
    } else {
      spInfo = info;
      document.getElementById('folder-path').textContent = info.folderPath;
      document.getElementById('folder-path').style.color = '';
      document.getElementById('site-url').textContent = info.siteUrl || info.origin;
      hide('manual-path-panel');
      const suggested = info.folderPath.split('/').filter(Boolean).pop() || 'SharePoint-Download';
      if (!document.getElementById('local-folder').value) {
        document.getElementById('local-folder').value = suggested;
      }
      setStatus('Conectado. Escolha a pasta de destino e liste os arquivos.');
    }
  } catch (err) {
    document.getElementById('folder-path').textContent = 'Erro ao comunicar com a aba';
    document.getElementById('folder-path').style.color = '#a4262c';
    show('manual-path-panel');
    setStatus(`Erro: ${err.message}`, 'error');
  }

  checkReadyToScan();
}

function showTabSelector() { hide('sp-connected'); show('sp-tab-area'); loadSharePointTabs(); }

async function applyManualPath() {
  let input = document.getElementById('manual-folder-path').value.trim();
  if (!input) return;

  let folderPath = input;
  let siteUrl = spInfo?.siteUrl || spInfo?.origin || '';

  try {
    if (input.startsWith('http')) {
      const u = new URL(input);
      folderPath = u.searchParams.get('id') || u.searchParams.get('RootFolder') || decodeURIComponent(u.pathname);
      if (!siteUrl) {
        const m = folderPath.match(/^(\/(?:sites|teams|personal)\/[^/]+)/i);
        siteUrl = m ? u.origin + m[1] : u.origin;
      }
    }
  } catch (_) {}

  if (!siteUrl && spInfo?.origin) {
    const m = folderPath.match(/^(\/(?:sites|teams|personal)\/[^/]+)/i);
    siteUrl = m ? spInfo.origin + m[1] : spInfo.origin;
  }

  spInfo = { ...(spInfo || {}), folderPath, siteUrl };
  document.getElementById('folder-path').textContent = folderPath;
  document.getElementById('folder-path').style.color = '';
  document.getElementById('site-url').textContent = siteUrl;
  hide('manual-path-panel');
  setStatus('Caminho manual aplicado.', 'ok');
  checkReadyToScan();
}

// ============================================================
// Directory selection  (File System Access API)
// ============================================================

async function pickDirectory() {
  // Brave desliga a File System Access API por padrão; Firefox não tem.
  if (typeof window.showDirectoryPicker !== 'function') {
    setStatus('Este navegador bloqueia a escolha de pasta. No Brave: abra brave://flags/#file-system-access-api, ' +
      'coloque em Enabled e reinicie o navegador. No Firefox não funciona: use Chrome ou Edge.', 'error');
    return;
  }
  try {
    const handle = await window.showDirectoryPicker({ mode: 'readwrite', startIn: 'downloads' });
    dirHandle = handle;
    await saveHandleToIDB(handle);
    updateDirUI(handle.name);
    checkReadyToScan();
    setStatus('Pasta de destino: ' + handle.name);
  } catch (err) {
    if (err.name !== 'AbortError') setStatus('Erro ao selecionar pasta: ' + err.message, 'error');
  }
}

async function tryRestoreDirectory() {
  try {
    const handle = await loadHandleFromIDB();
    if (!handle) return;
    if ((await handle.queryPermission({ mode: 'readwrite' })) === 'granted') {
      dirHandle = handle;
      updateDirUI(handle.name);
      checkReadyToScan();
    }
  } catch (_) {}
}

function updateDirUI(name) {
  document.getElementById('dir-name').textContent = name;
  show('dir-info'); hide('no-dir-msg');
  updateSubfolderHint();
}

function updateSubfolderHint() {
  const sub = document.getElementById('local-folder').value.trim() || '(raiz)';
  document.getElementById('dir-subfolder').textContent = sub;
}

document.addEventListener('input', e => { if (e.target.id === 'local-folder') updateSubfolderHint(); });

// ============================================================
// Modo de download
// ============================================================

const selectedMode = () => document.querySelector('input[name="download-mode"]:checked').value;

const selectedFormats = () =>
  [...document.querySelectorAll('input[name="transcript-format"]:checked')].map(input => input.value);

function updateModeUI() {
  document.getElementById('transcript-options').classList.toggle('hidden', selectedMode() !== 'transcripts');
}

// A fila é montada conforme o modo, então trocar de modo exige listar de novo.
function onModeChange() {
  updateModeUI();
  if (!fileQueue.length) return;
  fileQueue = [];
  selectedFiles = new Set();
  failedEntries = [];
  updateSelectionUI();
  hide('panel-files');
  hide('panel-progress');
  show('panel-empty');
  setStatus('Modo alterado. Liste os arquivos novamente.');
}

/** Só as gravações, com o nome de saída já definido. O tamanho do vídeo não conta. */
function toTranscriptQueue(files) {
  const recordings = files.filter(file => Transcripts.isRecording(file.name));
  const bases = Transcripts.outputBases(recordings.map(file => file.localPath));
  return recordings.map((file, i) => ({ ...file, size: 0, siteUrl: spInfo.siteUrl, outputBase: bases[i] }));
}

// ============================================================
// File scanning
// ============================================================

async function scanFiles() {
  if (!spInfo?.folderPath || !spTabId) {
    setStatus('Conecte a uma aba do SharePoint primeiro.', 'error');
    return;
  }

  const localFolder = document.getElementById('local-folder').value.trim() || 'SharePoint-Download';
  const includeSubs = document.getElementById('include-subfolders').checked;

  const mode = selectedMode();

  setScanLoading(true);
  disable('download-mode');
  hide('panel-files');
  setText('badge-queue', '0');
  setStatus('Listando arquivos...');

  const onScanProgress = msg => {
    if (msg.type === 'SCAN_PROGRESS' && msg.count !== undefined) {
      setStatus(`Escaneando... ${msg.count} arquivo(s) encontrados`);
      setText('badge-queue', msg.count);
    }
  };
  chrome.runtime.onMessage.addListener(onScanProgress);

  try {
    const result = await sendToContent(spTabId, {
      type: 'LIST_FILES',
      siteUrl: spInfo.siteUrl, origin: spInfo.origin,
      folderPath: spInfo.folderPath, localFolder, includeSubfolders: includeSubs
    });

    assertContentSuccess(result);

    queueMode = mode;
    fileQueue = mode === 'transcripts' ? toTranscriptQueue(result.files) : result.files;
    transcriptReport = new Map();
    selectedFiles = new Set(fileQueue);
    showQueue();

    const found = mode === 'transcripts'
      ? `${fileQueue.length} gravação(ões) em ${result.files.length} arquivo(s)`
      : `${fileQueue.length} arquivo(s)`;

    if (fileQueue.length) {
      setStatus(`Encontrado: ${found}. Desmarque o que não quiser baixar.`, 'ok');
    } else {
      setStatus(`Nada para baixar: ${found}.`, 'warn');
    }

    addLog('info', `Listagem concluída: ${found}`,
      `Pasta: ${spInfo.folderPath} · Subpastas: ${includeSubs ? 'sim' : 'não'}`);
  } catch (err) {
    setStatus('Erro ao listar: ' + err.message, 'error');
    addLog('error', 'Falha ao listar arquivos', err.message);
  } finally {
    chrome.runtime.onMessage.removeListener(onScanProgress);
    setScanLoading(false);
    enable('download-mode');
  }
}

// ============================================================
// Fila e seleção
// ============================================================

const MAX_VISIBLE_FILES = 500;

const normalizeText = text => text.normalize('NFD').replace(/\p{Diacritic}/gu, '').toLowerCase();

/** Itens que combinam com o filtro, inclusive os que passam do limite exibido. */
function filteredFiles() {
  const term = normalizeText(document.getElementById('file-filter').value.trim());
  return term ? fileQueue.filter(file => normalizeText(file.localPath).includes(term)) : fileQueue;
}

function showQueue() {
  document.getElementById('file-filter').value = '';
  renderFileList();
  hide('panel-empty');
  show('panel-files');
  switchTab('queue');
}

function renderFileList() {
  const files  = filteredFiles();
  const listEl = document.getElementById('file-list');
  listEl.innerHTML = '';

  files.slice(0, MAX_VISIBLE_FILES).forEach(file => {
    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.checked = selectedFiles.has(file);
    checkbox.addEventListener('change', () => {
      if (checkbox.checked) selectedFiles.add(file); else selectedFiles.delete(file);
      updateSelectionUI();
    });

    const path = document.createElement('span');
    path.className = 'file-path';
    path.textContent = file.localPath;

    const row = document.createElement('label');
    row.className = 'file-item';
    row.title = file.localPath;
    row.append(checkbox, path);
    listEl.appendChild(row);
  });

  if (!files.length || files.length > MAX_VISIBLE_FILES) {
    const note = document.createElement('div');
    note.className = 'file-item more';
    note.textContent = files.length
      ? `... e mais ${files.length - MAX_VISIBLE_FILES} não exibido(s). Use o filtro para encontrá-los.`
      : 'Nenhum item combina com o filtro.';
    listEl.appendChild(note);
  }
  updateSelectionUI();
}

/** Marca ou desmarca tudo o que combina com o filtro atual. */
function selectFiltered(selected) {
  filteredFiles().forEach(file => (selected ? selectedFiles.add(file) : selectedFiles.delete(file)));
  renderFileList();
}

function updateSelectionUI() {
  const totalBytes = [...selectedFiles].reduce((sum, file) => sum + (file.size || 0), 0);
  setText('selected-count', selectedFiles.size);
  setText('file-count', fileQueue.length);
  setText('total-size', totalBytes > 0 ? `(${formatSize(totalBytes)})` : '');
  setText('badge-queue', selectedFiles.size);
  document.getElementById('btn-start').disabled = isRunning || !selectedFiles.size;
}

// ============================================================
// Downloads
// ============================================================

async function startDownloads(queue) {
  if (!dirHandle) { setStatus('Selecione uma pasta de destino primeiro.', 'error'); return; }
  if (isRunning || !queue.length) return;

  const formats = selectedFormats();
  if (queueMode === 'transcripts' && !formats.length) {
    setStatus('Escolha ao menos um formato de transcrição (.vtt ou .txt).', 'error');
    return;
  }

  if ((await dirHandle.requestPermission({ mode: 'readwrite' })) !== 'granted') {
    setStatus('Permissão de escrita negada. Selecione a pasta novamente.', 'error');
    dirHandle = null; hide('dir-info'); show('no-dir-msg'); return;
  }

  const skipExisting = document.getElementById('skip-existing').checked;

  // Reset session state
  session.totalFiles    = queue.length;
  session.completedFiles = 0;
  session.failedFiles   = 0;
  session.skippedFiles  = 0;
  session.noTranscriptFiles = 0;
  session.totalBytes    = queue.reduce((s, f) => s + (f.size || 0), 0);

  completedEntries = []; failedEntries = [];
  document.getElementById('completed-list').innerHTML = '';
  document.getElementById('log-list').innerHTML = '';
  logEntries = [];
  setText('badge-completed', '0');
  setText('badge-log', '0');
  setText('log-count', '0 entradas');
  hide('btn-retry-failed');
  updateCompletedSummary();

  speedTracker.reset();
  isRunning = true; isPaused = false; isCancelled = false; resumeAt = null;
  downloadAbort = new AbortController();

  disable('btn-scan'); disable('btn-start'); disable('download-mode'); disable('queue-selection');
  hide('stats-failed');
  document.getElementById('progress-fill').classList.remove('done');
  show('panel-progress'); show('btn-pause'); show('btn-cancel');
  hide('panel-empty');

  startStatsInterval();

  addLog('info', 'Download iniciado',
    `${queue.length} arquivo(s) · ${formatSize(session.totalBytes)} · Destino: ${dirHandle.name}`);
  setStatus(`Baixando para ${dirHandle.name}...`);

  const processItem = queueMode === 'transcripts'
    ? file => processTranscript(file, formats, skipExisting)
    : file => processFile(file, skipExisting);

  if (queueMode === 'transcripts') {
    queue.filter(file => !transcriptReport.has(file.localPath)).forEach(file => reportTranscript(file, 'pending'));
  }

  for (let i = 0; i < queue.length; i++) {
    if (isCancelled) break;
    while (isPaused) {
      if (resumeAt && Date.now() >= resumeAt) resumeDownloads();
      await delay(300);
    }
    if (isCancelled) break;

    const file = queue[i];
    updateCurrentFile(file.name, i + 1, queue.length);

    try {
      recordResult(file, await processItem(file));
    } catch (err) {
      if (isCancelled && err.name === 'AbortError') break;
      if (err instanceof Throttle.ThrottledError) {
        pauseForThrottle(err);
        i--; // repete este item quando retomar
        continue;
      }
      if (queueMode === 'transcripts') reportTranscript(file, 'failed', { error: err.message });
      session.failedFiles++;
      session.completedFiles++;
      addCompleted(file, 'failed', err.message);
      addLog('error', `FALHA: ${file.name}`, err.message);
    }

    updateOverallProgress();
  }

  if (queueMode === 'transcripts') await saveTranscriptReport();

  isRunning = false;
  finishDownloads();
}

/** Contabiliza e mostra um item que terminou sem erro. */
function recordResult(file, { status, size = 0 }) {
  session.completedFiles++;
  addCompleted({ ...file, size: size || file.size }, status);

  if (status === 'skipped') {
    session.skippedFiles++;
    addLog('info', `Ignorado (já existe): ${file.name}`);
  } else if (status === 'no-transcript') {
    session.noTranscriptFiles++;
    addLog('warn', `Sem transcrição: ${file.name}`);
  } else {
    addLog('success', `OK: ${file.name}`, formatSize(size));
  }
}

async function processFile(file, skipExisting) {
  if (skipExisting && await fileExistsInDir(dirHandle, file.localPath)) return { status: 'skipped' };
  await downloadAndWrite(dirHandle, file.url, file.localPath, bytes => speedTracker.record(bytes), downloadAbort.signal);
  return { status: 'ok', size: file.size };
}

// ============================================================
// Transcrições
// ============================================================

async function processTranscript(file, formats, skipExisting) {
  if (skipExisting && await allExistInDir(dirHandle, Transcripts.mainOutputPaths(file.outputBase, formats))) {
    reportTranscript(file, 'skipped');
    return { status: 'skipped' };
  }

  const result = await sendToContent(spTabId, {
    type: 'FETCH_TRANSCRIPTS', siteUrl: file.siteUrl, listId: file.listId, uniqueId: file.uniqueId
  });
  assertContentSuccess(result);

  if (!result.transcripts.length) {
    reportTranscript(file, 'no-transcript');
    return { status: 'no-transcript' };
  }

  let size = 0;
  for (const output of Transcripts.buildOutputs(file.outputBase, result.transcripts, formats)) {
    size += await writeText(dirHandle, output.path, output.content);
  }
  speedTracker.record(size);
  reportTranscript(file, 'ok', { languages: result.transcripts.map(transcript => transcript.language) });
  return { status: 'ok', size };
}

function reportTranscript(file, status, details = {}) {
  transcriptReport.set(file.localPath, { path: file.localPath, status: REPORT_STATUS[status], ...details });
}

async function saveTranscriptReport() {
  const folder = fileQueue[0].localPath.split('/')[0];
  const rows   = fileQueue.map(file =>
    transcriptReport.get(file.localPath) || { path: file.localPath, status: REPORT_STATUS.unselected });
  const path   = `${folder}/${REPORT_FILE_NAME}`;
  try {
    await writeText(dirHandle, path, Transcripts.toReportCsv(rows));
    addLog('info', `Relatório salvo: ${path}`);
  } catch (err) {
    addLog('error', `Falha ao salvar o relatório: ${path}`, err.message);
  }
}

// ============================================================
// Gravação em disco
// ============================================================

/** Abre um arquivo para escrita, criando as pastas do caminho. */
async function openWritable(dirHandle, localPath) {
  const parts = localPath.split('/').filter(Boolean);
  let cur = dirHandle;
  for (let i = 0; i < parts.length - 1; i++) {
    cur = await cur.getDirectoryHandle(parts[i], { create: true });
  }
  const fileHandle = await cur.getFileHandle(parts[parts.length - 1], { create: true });
  return fileHandle.createWritable();
}

/** Grava texto em UTF-8 e devolve o tamanho em bytes. */
async function writeText(dirHandle, localPath, text) {
  const blob     = new Blob([text]);
  const writable = await openWritable(dirHandle, localPath);
  await writable.write(blob);
  await writable.close();
  return blob.size;
}

async function downloadAndWrite(dirHandle, url, localPath, onChunk, signal) {
  const response = await fetch(url, { credentials: 'include', signal });
  Throttle.assertNotThrottled(response);
  if (!response.ok) throw new Error(`HTTP ${response.status} ${response.statusText}`);

  const contentLength = parseInt(response.headers.get('content-length') || '0', 10);

  const writable = await openWritable(dirHandle, localPath);

  if (response.body) {
    let fileBytes = 0;
    const progressStream = new TransformStream({
      transform(chunk, controller) {
        fileBytes += chunk.byteLength;
        onChunk(chunk.byteLength);
        updateFileProgress(fileBytes, contentLength);
        controller.enqueue(chunk);
      }
    });
    await response.body.pipeThrough(progressStream).pipeTo(writable, { signal });
  } else {
    const blob = await response.blob();
    onChunk(blob.size);
    updateFileProgress(blob.size, blob.size);
    await writable.write(blob);
    await writable.close();
  }
}

/**
 * Um arquivo vazio não conta como existente: é o que sobra quando um download é
 * interrompido, já que o conteúdo só vai para o arquivo final quando termina.
 */
async function fileExistsInDir(dirHandle, localPath) {
  const parts = localPath.split('/').filter(Boolean);
  let cur = dirHandle;
  try {
    for (let i = 0; i < parts.length - 1; i++) cur = await cur.getDirectoryHandle(parts[i]);
    const fileHandle = await cur.getFileHandle(parts[parts.length - 1]);
    return (await fileHandle.getFile()).size > 0;
  } catch (_) { return false; }
}

async function allExistInDir(dirHandle, localPaths) {
  for (const localPath of localPaths) {
    if (!await fileExistsInDir(dirHandle, localPath)) return false;
  }
  return true;
}

// ============================================================
// Download controls
// ============================================================

function pauseDownloads() {
  isPaused = true;
  speedTracker.pause();
  hide('btn-pause'); show('btn-resume');
  setText('progress-title', 'Pausado');
  setStatus('Pausado — o arquivo atual será concluído antes de parar.');
  addLog('warn', 'Download pausado');
}

/** Pausa a fila; retoma sozinha se o SharePoint informou quanto esperar. */
function pauseForThrottle(err) {
  if (isCancelled) return;
  const pausedByUser = isPaused; // uma pausa manual nunca é desfeita sozinha
  if (!pausedByUser) pauseDownloads();
  resumeAt = err.retryAfterSeconds && !pausedByUser ? Date.now() + err.retryAfterSeconds * 1000 : null;
  setText('progress-title', 'Pausado pelo limite do SharePoint');
  setStatus(err.message + (resumeAt ? ' O download continua sozinho.' : ' Depois clique em Continuar.'), 'warn');
  addLog('warn', 'Limite do SharePoint', err.message);
}

function resumeDownloads() {
  isPaused = false;
  resumeAt = null;
  speedTracker.resume();
  hide('btn-resume'); show('btn-pause');
  setText('progress-title', 'Baixando...');
  addLog('info', 'Download retomado');
}

/**
 * Só sinaliza o cancelamento. Quem encerra é o laço de startDownloads, para
 * haver um único fim de execução. O arquivo em download é abortado na hora.
 */
function cancelDownloads() {
  if (!confirm('Cancelar todos os downloads restantes?')) return;
  isCancelled = true; isPaused = false;
  downloadAbort.abort();
  hide('btn-pause'); hide('btn-resume'); hide('btn-cancel');
  setText('progress-title', 'Cancelando...');
  setStatus('Cancelando...');
}

/** Encerra a execução na tela, tenha ela terminado ou sido cancelada. */
function finishDownloads() {
  stopStatsInterval();
  hide('btn-pause'); hide('btn-resume'); hide('btn-cancel');
  hide('file-progress-wrap');
  enable('btn-scan');
  enable('download-mode');
  enable('queue-selection');
  updateSelectionUI();

  const { totalFiles, completedFiles, failedFiles, skippedFiles, noTranscriptFiles } = session;
  const pending = totalFiles - completedFiles;
  const ok      = completedFiles - failedFiles - skippedFiles - noTranscriptFiles;
  const outcome = isCancelled ? 'Cancelado' : 'Concluído';

  const summary = [
    `${ok} ok`,
    failedFiles       > 0 && `${failedFiles} falha(s)`,
    skippedFiles      > 0 && `${skippedFiles} já existia(m)`,
    noTranscriptFiles > 0 && `${noTranscriptFiles} sem transcrição`,
    pending           > 0 && `${pending} não processado(s)`
  ].filter(Boolean).join(' · ');

  const needsAttention = isCancelled || failedFiles > 0;

  updateStatsUI(outcome);
  document.getElementById('progress-fill').classList.toggle('done', !isCancelled);
  setText('progress-title', outcome);
  setText('current-file-label', '');
  setStatus(`${outcome}: ${summary}.` +
    (queueMode === 'transcripts' ? ` Detalhes em ${REPORT_FILE_NAME}.` : ''), needsAttention ? 'warn' : 'ok');
  addLog(needsAttention ? 'warn' : 'success', `Download ${outcome.toLowerCase()}`,
    `${summary} · Tempo: ${formatDuration(speedTracker.elapsed())} · Vel. média: ${formatSpeed(speedTracker.avgSpeed())}`);

  switchTab('completed');
}

async function retryFailed() {
  if (!failedEntries.length) return;
  await startDownloads([...failedEntries]);
}

// ============================================================
// Stats interval — updates UI every 500ms during download
// ============================================================

function startStatsInterval() {
  stopStatsInterval();
  statsInterval = setInterval(() => updateStatsUI(), 500);
}

function stopStatsInterval() {
  if (statsInterval) { clearInterval(statsInterval); statsInterval = null; }
}

/** outcome: texto final ("Concluído" ou "Cancelado"), ou null durante o download. */
function updateStatsUI(outcome = null) {
  const speed   = speedTracker.speed();
  const avg     = speedTracker.avgSpeed();
  const elapsed = speedTracker.elapsed();
  const downloaded = speedTracker.total();
  const remaining  = Math.max(0, session.totalBytes - downloaded);
  const done  = session.completedFiles;
  const total = session.totalFiles;

  // Transcrições não têm tamanho conhecido antes do download: estima pela quantidade.
  const etaByCount = (done > 0 && done < total) ? elapsed / done * (total - done) : null;
  const etaBySize  = (speed > 0 && remaining > 0) ? remaining / speed : null;
  const eta        = queueMode === 'transcripts' ? etaByCount : etaBySize;

  const pct   = total > 0 ? Math.round((done / total) * 100) : 0;

  document.getElementById('progress-fill').style.width = `${pct}%`;
  setText('pct-label', `${pct}%`);

  // Stats grid
  setText('stat-speed',      outcome ? '—' : formatSpeed(speed));
  setText('stat-eta',        outcome || (eta !== null && !isPaused ? '~' + formatDuration(eta) : '—'));
  setText('stat-elapsed',    formatDuration(elapsed));
  setText('stat-downloaded', session.totalBytes > 0
    ? `${formatSize(downloaded)} / ${formatSize(session.totalBytes)}`
    : formatSize(downloaded));
  setText('stat-files',      `${done} / ${total}`);
  setText('stat-avg-speed',  formatSpeed(avg));

  // Summary chips
  const ok     = done - session.failedFiles - session.noTranscriptFiles;
  const failed = session.failedFiles;
  setText('stats-completed', `${ok} ok${session.skippedFiles > 0 ? ` (${session.skippedFiles} ignorados)` : ''}`);
  setText('stats-remaining', `${total - done} restantes`);
  const failEl = document.getElementById('stats-failed');
  if (failed > 0) { setText('stats-failed', `${failed} falha(s)`); failEl.classList.remove('hidden'); }
}

function updateCurrentFile(name, idx, total) {
  setText('progress-title', `Baixando ${idx} de ${total}...`);
  setText('current-file-label', name);
  document.getElementById('file-progress-fill').style.width = '0%';
  setText('file-pct-label', '');
  show('file-progress-wrap');
}

function updateFileProgress(bytes, total) {
  if (!total) return;
  const pct = Math.min(100, Math.round((bytes / total) * 100));
  document.getElementById('file-progress-fill').style.width = `${pct}%`;
  setText('file-pct-label', `${formatSize(bytes)} / ${formatSize(total)} · ${pct}%`);
}

function updateOverallProgress() { updateStatsUI(); }

// ============================================================
// Log export / clear
// ============================================================

function exportLog() {
  if (!logEntries.length) { alert('Log vazio.'); return; }

  const header = [
    'SharePoint Bulk Downloader — Log de Download',
    `Gerado em: ${new Date().toLocaleString('pt-BR')}`,
    `Pasta SharePoint: ${spInfo?.folderPath || '—'}`,
    `Pasta destino: ${dirHandle?.name || '—'}`,
    `Total de arquivos: ${session.totalFiles} · Falhas: ${session.failedFiles}`,
    '─'.repeat(80)
  ].join('\n');

  const lines = logEntries.map(e => {
    const t  = new Date(e.time).toLocaleString('pt-BR');
    const lv = e.level.toUpperCase().padEnd(7);
    return `[${t}] [${lv}] ${e.message}${e.detail ? '\n             → ' + e.detail : ''}`;
  });

  const blob = new Blob([header + '\n\n' + lines.join('\n')], { type: 'text/plain;charset=utf-8' });
  const url  = URL.createObjectURL(blob);
  const a    = Object.assign(document.createElement('a'), {
    href: url,
    download: `sp-download-log-${new Date().toISOString().slice(0, 19).replace(/[:.]/g, '-')}.txt`
  });
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function clearLog() {
  if (!confirm('Limpar o log?')) return;
  logEntries = [];
  document.getElementById('log-list').innerHTML = '';
  setText('log-count', '0 entradas');
  setText('badge-log', '0');
}

// ============================================================
// Helpers
// ============================================================

function checkReadyToScan() {
  const ready = !!spTabId && !!spInfo?.folderPath && !!dirHandle;
  document.getElementById('btn-scan').disabled = !ready;
  if (!ready) disable('btn-start');
}

function setScanLoading(loading) {
  document.getElementById('btn-scan').disabled = loading;
  document.getElementById('scan-spinner').classList.toggle('hidden', !loading);
  setText('scan-label', loading ? 'Listando...' : 'Listar Arquivos');
}

function setStatus(msg, type = '') {
  const el = document.getElementById('status-msg');
  el.textContent = msg; el.className = type;
}

function setText(id, val) { const e = document.getElementById(id); if (e) e.textContent = val; }

function formatSize(bytes) {
  if (!bytes) return '0 B';
  const u = ['B','KB','MB','GB','TB'];
  const i = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), 4);
  return `${(bytes / Math.pow(1024, i)).toFixed(1)} ${u[i]}`;
}

function formatSpeed(bps) {
  if (!bps || bps < 100) return '0 KB/s';
  if (bps < 1024 * 1024) return `${(bps / 1024).toFixed(1)} KB/s`;
  return `${(bps / (1024 * 1024)).toFixed(2)} MB/s`;
}

function formatDuration(s) {
  if (!s || s < 1) return '< 1s';
  if (s < 60)   return `${Math.floor(s)}s`;
  if (s < 3600) return `${Math.floor(s / 60)}m ${Math.floor(s % 60)}s`;
  return `${Math.floor(s / 3600)}h ${Math.floor((s % 3600) / 60)}m`;
}

function esc(str) {
  return String(str)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function show(id)   { document.getElementById(id)?.classList.remove('hidden'); }
function hide(id)   { document.getElementById(id)?.classList.add('hidden'); }
function enable(id) { const e = document.getElementById(id); if (e) e.disabled = false; }
function disable(id){ const e = document.getElementById(id); if (e) e.disabled = true; }
function on(id, fn) { document.getElementById(id)?.addEventListener('click', fn); }
function delay(ms)  { return new Promise(r => setTimeout(r, ms)); }

/** Converte a resposta de erro do content script de volta em exceção. */
function assertContentSuccess(result) {
  if (result?.success) return;
  if (result?.throttled) throw new Throttle.ThrottledError(result.retryAfterSeconds);
  throw new Error(result?.error || 'Falha desconhecida');
}

function sendToContent(tabId, message) {
  return new Promise((resolve, reject) => {
    chrome.tabs.sendMessage(tabId, message, r => {
      if (chrome.runtime.lastError) reject(new Error(chrome.runtime.lastError.message));
      else resolve(r);
    });
  });
}

async function ensureContentScript(tabId) {
  try { await sendToContent(tabId, { type: 'PING' }); }
  catch (_) {
    await chrome.scripting.executeScript({ target: { tabId }, files: chrome.runtime.getManifest().content_scripts[0].js });
    await delay(300);
  }
}

// ============================================================
// IndexedDB — persist FileSystemDirectoryHandle
// ============================================================

const IDB_NAME = 'sp-downloader-v2', IDB_STORE = 'handles';

function openIDB() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(IDB_NAME, 1);
    r.onupgradeneeded = e => e.target.result.createObjectStore(IDB_STORE);
    r.onsuccess = e => res(e.target.result);
    r.onerror   = e => rej(e.target.error);
  });
}

async function saveHandleToIDB(handle) {
  const db = await openIDB();
  await new Promise((res, rej) => {
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put(handle, 'dir');
    tx.oncomplete = res; tx.onerror = () => rej(tx.error);
  });
  db.close();
}

async function loadHandleFromIDB() {
  const db = await openIDB();
  const h = await new Promise((res, rej) => {
    const r = db.transaction(IDB_STORE).objectStore(IDB_STORE).get('dir');
    r.onsuccess = () => res(r.result || null); r.onerror = () => rej(r.error);
  });
  db.close();
  return h;
}
