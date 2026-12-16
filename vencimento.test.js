const { test } = require('node:test');
const assert = require('node:assert/strict');
const { salvarVencimento, proximaColuna, normalizarDataVencimento } = require('./vencimento.js');

test('remove o vencimento quando a data fica vazia', () => {
  const vencimentos = { 12: '2026-12-31' };
  salvarVencimento(vencimentos, 12, '');
  assert.deepEqual(vencimentos, {});
});

test('armazena uma data ISO informada pelo usuario', () => {
  const vencimentos = {};
  salvarVencimento(vencimentos, 7, '2027-01-15');
  assert.equal(vencimentos[7], '2027-01-15');
});

test('calcula a proxima coluna depois da ultima coluna usada', () => {
  assert.equal(proximaColuna(['A', 'B', 'D']), 'E');
});

test('normaliza datas ISO e brasileiras para o formato do campo', () => {
  assert.equal(normalizarDataVencimento('2027-01-15'), '2027-01-15');
  assert.equal(normalizarDataVencimento('31/12/2026'), '2026-12-31');
  assert.equal(normalizarDataVencimento(''), '');
});
