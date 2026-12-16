function salvarVencimento(vencimentos, linha, valor) {
  if (!valor) delete vencimentos[linha];
  else vencimentos[linha] = valor;
}

function proximaColuna(colunas) {
  const numero = Math.max(0, ...colunas.map(coluna =>
    [...coluna].reduce((total, letra) => total * 26 + letra.charCodeAt(0) - 64, 0)
  ));
  let proxima = numero + 1;
  let letras = '';
  while (proxima > 0) {
    const resto = (proxima - 1) % 26;
    letras = String.fromCharCode(65 + resto) + letras;
    proxima = Math.floor((proxima - 1) / 26);
  }
  return letras;
}

function normalizarDataVencimento(valor) {
  if (typeof valor !== 'string') return '';
  const texto = valor.trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(texto)) return texto;
  const brasileira = texto.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return brasileira ? `${brasileira[3]}-${brasileira[2]}-${brasileira[1]}` : '';
}

if (typeof module !== 'undefined') module.exports = { salvarVencimento, proximaColuna, normalizarDataVencimento };
