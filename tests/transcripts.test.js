'use strict';

// Rodar com: node --test
// Nomes, falas e caminhos são fictícios.

const test = require('node:test');
const assert = require('node:assert/strict');
const Transcripts = require('../transcripts.js');

const entry = (speakerDisplayName, text, startOffset, endOffset) =>
  ({ speakerDisplayName, text, startOffset, endOffset });

const CONTENT = {
  entries: [
    entry('Pessoa Um', 'Olá, reunião começando.', '00:00:01.5000000', '00:00:03.2500000'),
    entry('Pessoa Um', 'Próximo ponto.', '00:00:04', '00:00:05.9996000'),
    entry('', 'a < b & c', '01:02:03.0040000', '01:02:04.0000000'),
    entry('Pessoa Dois', '   ', '01:02:05', '01:02:06')
  ]
};

test('isRecording aceita vídeo e áudio e recusa o resto', () => {
  for (const name of ['a.mp4', 'A.MP4', 'x.y.mov', 'audio.m4a']) assert.ok(Transcripts.isRecording(name), name);
  for (const name of ['a.docx', 'mp4', '.mp4', 'a.mp4.txt']) assert.ok(!Transcripts.isRecording(name), name);
});

test('outputBases troca a extensão e evita colisão na mesma pasta', () => {
  assert.deepEqual(
    Transcripts.outputBases(['p/Reunião.mp4', 'p/x.mp4', 'p/X.mov', 'q/x.mp4', 'p.v1/ata 1.2.mp4']),
    ['p/Reunião', 'p/x.mp4', 'p/X.mov', 'q/x', 'p.v1/ata 1.2']
  );
});

test('toVtt mantém tempos, acentos e pessoa, e escapa marcação', () => {
  assert.equal(Transcripts.toVtt(CONTENT), [
    'WEBVTT', '',
    '00:00:01.500 --> 00:00:03.250', '<v Pessoa Um>Olá, reunião começando.</v>', '',
    '00:00:04.000 --> 00:00:06.000', '<v Pessoa Um>Próximo ponto.</v>', '',
    '01:02:03.004 --> 01:02:04.000', '<v Não identificado>a &lt; b &amp; c</v>', ''
  ].join('\n'));
});

test('toText agrupa falas seguidas da mesma pessoa', () => {
  assert.equal(Transcripts.toText(CONTENT), [
    '[00:00:01] Pessoa Um:', 'Olá, reunião começando. Próximo ponto.', '',
    '[01:02:03] Não identificado:', 'a < b & c', ''
  ].join('\n'));
});

test('conteúdo fora do formato esperado lança erro', () => {
  assert.throws(() => Transcripts.toVtt({}), /formato inesperado/);
  assert.throws(() => Transcripts.toText({ entries: [entry('A', 'b', undefined, '00:00:01')] }), /Tempo inválido/);
});

test('buildOutputs grava a principal por último e diferencia as extras', () => {
  const transcripts = [
    { language: 'pt-BR', isDefault: true, content: CONTENT },
    { language: 'en-US', isDefault: false, content: CONTENT },
    { language: 'en-US', isDefault: false, content: CONTENT }
  ];
  assert.deepEqual(
    Transcripts.buildOutputs('p/R', transcripts, ['vtt', 'txt']).map(output => output.path),
    ['p/R.en-US.vtt', 'p/R.en-US.txt', 'p/R.en-US-2.vtt', 'p/R.en-US-2.txt', 'p/R.vtt', 'p/R.txt']
  );
  assert.deepEqual(Transcripts.mainOutputPaths('p/R', ['vtt', 'txt']), ['p/R.vtt', 'p/R.txt']);
});

test('toReportCsv abre no Excel e escapa aspas e quebras de linha', () => {
  const csv = Transcripts.toReportCsv([
    { path: 'p/R "1".mp4', status: 'Baixada', languages: ['pt-BR', 'en-US'] },
    { path: 'p/S.mp4', status: 'Falha', error: 'Erro 500\nURL: x' }
  ]);
  assert.equal(csv,
    '﻿"Gravação";"Status";"Idioma";"Erro"\r\n' +
    '"p/R ""1"".mp4";"Baixada";"pt-BR, en-US";""\r\n' +
    '"p/S.mp4";"Falha";"";"Erro 500 URL: x"\r\n');
});
