const { test } = require('node:test');
const assert = require('node:assert/strict');
const { calcularExpressao } = require('./calculator.js');

test('calcula expressões com precedência e parênteses', () => {
  assert.equal(calcularExpressao('(2 + 3) * 4'), 20);
});

test('aceita vírgula decimal e normaliza erros de ponto flutuante', () => {
  assert.equal(calcularExpressao('0,1 + 0,2'), 0.3);
});

test('rejeita expressões incompletas e divisão por zero', () => {
  assert.throws(() => calcularExpressao('2 +'), /incompleta|inválida/i);
  assert.throws(() => calcularExpressao('5 / 0'), /zero/i);
  assert.throws(() => calcularExpressao('alert(1)'), /inválido|inválida/i);
  assert.throws(() => calcularExpressao('9'.repeat(400)), /limite/i);
});
