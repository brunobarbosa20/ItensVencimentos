const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('./jszip.min.js');

global.JSZip = JSZip;
const { criarPlanilhaBase } = require('./template.js');

test('gera uma planilha base XLSX com os cabeçalhos reconhecidos pelo app', async () => {
  const arquivo = await criarPlanilhaBase();
  const zip = await JSZip.loadAsync(await arquivo.arrayBuffer());
  const planilha = await zip.file('xl/worksheets/sheet1.xml').async('string');

  assert.equal(arquivo.name, 'Planilha base para contagem.xlsx');
  assert.match(planilha, /<t>Código<\/t>/);
  assert.match(planilha, /<t>Descrição<\/t>/);
  assert.match(planilha, /<t>Lote<\/t>/);
  assert.match(planilha, /<t>Fisico<\/t>/);
  assert.match(planilha, /<t>Vencimento<\/t>/);
  assert.match(planilha, /dimension ref="A1:E1"/);
  assert.doesNotMatch(planilha, /<row r="2"/);
});
