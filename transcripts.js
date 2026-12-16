'use strict';

/**
 * Conversão e nomes de arquivo das transcrições.
 * Só funções puras (sem tela, rede ou disco), para serem testadas em Node.
 */
const Transcripts = (() => {
  const RECORDING_EXTENSIONS = new Set(['mp4', 'm4v', 'mov', 'webm', 'mkv', 'avi', 'mp3', 'm4a', 'wav']);
  const UNKNOWN_SPEAKER = 'Não identificado';
  const REPORT_HEADER = ['Gravação', 'Status', 'Idioma', 'Erro'];
  const UTF8_BOM = '﻿'; // faz o Excel abrir o CSV com acentos corretos

  // ── Nomes de arquivo ──────────────────────────────────────

  /** Separa "pasta/Reunião.mp4" em { base: "pasta/Reunião", extension: "mp4" }. */
  function splitExtension(path) {
    const dot = path.lastIndexOf('.');
    const hasExtension = dot > path.lastIndexOf('/') + 1;
    return hasExtension
      ? { base: path.slice(0, dot), extension: path.slice(dot + 1).toLowerCase() }
      : { base: path, extension: '' };
  }

  function isRecording(name) {
    return RECORDING_EXTENSIONS.has(splitExtension(name).extension);
  }

  /**
   * Caminho de saída, sem extensão, de cada gravação (mesma ordem da entrada).
   * "Reunião.mp4" e "Reunião.mov" na mesma pasta mantêm a extensão original, para
   * uma não sobrescrever a outra. Ignora maiúsculas, como o Windows.
   */
  function outputBases(paths) {
    const baseOf = path => splitExtension(path).base;
    const counts = new Map();
    for (const path of paths) {
      const key = baseOf(path).toLowerCase();
      counts.set(key, (counts.get(key) || 0) + 1);
    }
    return paths.map(path => (counts.get(baseOf(path).toLowerCase()) > 1 ? path : baseOf(path)));
  }

  /** Arquivos da transcrição principal: indicam que a gravação já foi baixada. */
  function mainOutputPaths(base, formats) {
    return formats.map(format => `${base}.${format}`);
  }

  // ── Tempo ─────────────────────────────────────────────────

  /** "00:01:02.3456789" → milissegundos. */
  function offsetToMs(offset) {
    const [hours, minutes, seconds] = String(offset).split(':').map(Number);
    const ms = Math.round((hours * 3600 + minutes * 60 + seconds) * 1000);
    if (!Number.isFinite(ms)) throw new Error(`Tempo inválido na transcrição: ${offset}`);
    return ms;
  }

  function formatTimestamp(ms) {
    const pad = (value, size = 2) => String(value).padStart(size, '0');
    const totalSeconds = Math.floor(ms / 1000);
    return `${pad(Math.floor(totalSeconds / 3600))}:${pad(Math.floor(totalSeconds / 60) % 60)}:` +
      `${pad(totalSeconds % 60)}.${pad(ms % 1000, 3)}`;
  }

  const formatClock = ms => formatTimestamp(ms).slice(0, -4);

  // ── Conversão ─────────────────────────────────────────────

  /** Falas com texto, no formato comum aos conversores. */
  function readEntries(content) {
    if (!Array.isArray(content?.entries)) throw new Error('Transcrição em formato inesperado.');
    return content.entries
      .map(entry => ({
        speaker: (entry.speakerDisplayName || '').trim() || UNKNOWN_SPEAKER,
        text: (entry.text || '').replace(/\s+/g, ' ').trim(),
        startMs: offsetToMs(entry.startOffset),
        endMs: offsetToMs(entry.endOffset)
      }))
      .filter(entry => entry.text);
  }

  const escapeVtt = text => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  function toVtt(content) {
    const cues = readEntries(content).map(({ speaker, text, startMs, endMs }) =>
      `${formatTimestamp(startMs)} --> ${formatTimestamp(endMs)}\n` +
      `<v ${escapeVtt(speaker)}>${escapeVtt(text)}</v>\n`);
    return ['WEBVTT\n', ...cues].join('\n');
  }

  /** Texto corrido: falas seguidas da mesma pessoa viram um bloco só. */
  function toText(content) {
    const blocks = [];
    for (const { speaker, text, startMs } of readEntries(content)) {
      const last = blocks[blocks.length - 1];
      if (last?.speaker === speaker) last.texts.push(text);
      else blocks.push({ speaker, startMs, texts: [text] });
    }
    return blocks
      .map(({ speaker, startMs, texts }) => `[${formatClock(startMs)}] ${speaker}:\n${texts.join(' ')}\n`)
      .join('\n');
  }

  const CONVERTERS = { vtt: toVtt, txt: toText };

  /**
   * Arquivos a gravar para uma gravação: [{ path, content }].
   * A transcrição principal usa o nome da gravação; as demais levam o idioma.
   * A principal vem por último: se o download for interrompido no meio, o item
   * não parece completo na próxima execução.
   */
  function buildOutputs(base, transcripts, formats) {
    const main = transcripts.find(transcript => transcript.isDefault) || transcripts[0];
    const usedBases = new Set([base.toLowerCase()]);

    const extraBase = language => {
      const wanted = `${base}.${language || 'extra'}`;
      let candidate = wanted;
      for (let n = 2; usedBases.has(candidate.toLowerCase()); n++) candidate = `${wanted}-${n}`;
      usedBases.add(candidate.toLowerCase());
      return candidate;
    };

    const render = (transcript, outputBase) => formats.map(format => ({
      path: `${outputBase}.${format}`,
      content: CONVERTERS[format](transcript.content)
    }));

    const extras = transcripts.filter(transcript => transcript !== main);
    return [
      ...extras.flatMap(transcript => render(transcript, extraBase(transcript.language))),
      ...render(main, base)
    ];
  }

  // ── Relatório ─────────────────────────────────────────────

  /** rows: [{ path, status, languages, error }]. Separador ";", padrão do Excel em pt-BR. */
  function toReportCsv(rows) {
    const cell = value => `"${String(value ?? '').replace(/\s+/g, ' ').replace(/"/g, '""')}"`;
    const lines = rows.map(({ path, status, languages = [], error }) => [path, status, languages.join(', '), error]);
    return UTF8_BOM + [REPORT_HEADER, ...lines].map(line => line.map(cell).join(';')).join('\r\n') + '\r\n';
  }

  return { isRecording, outputBases, mainOutputPaths, buildOutputs, toVtt, toText, toReportCsv };
})();

if (typeof module !== 'undefined') module.exports = Transcripts;
