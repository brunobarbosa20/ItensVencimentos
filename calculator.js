function calcularExpressao(expressao) {
  const texto = String(expressao).replace(/\s/g, '');
  const tokens = [];
  let pos = 0;

  if (!texto) throw new SyntaxError('Informe uma expressão.');

  while (pos < texto.length) {
    const trecho = texto.slice(pos);
    const numero = trecho.match(/^(?:\d+(?:[.,]\d*)?|[.,]\d+)/);
    if (numero) {
      const valor = Number(numero[0].replace(',', '.'));
      if (!Number.isFinite(valor)) throw new RangeError('O resultado está fora do limite.');
      tokens.push({ tipo: 'numero', valor });
      pos += numero[0].length;
    } else if ('+-*/()'.includes(texto[pos])) {
      tokens.push({ tipo: texto[pos], valor: texto[pos] });
      pos++;
    } else {
      throw new SyntaxError('A expressão contém um caractere inválido.');
    }
  }

  let atual = 0;
  const verNumero = valor => {
    if (!Number.isFinite(valor)) throw new RangeError('O resultado está fora do limite.');
    return valor;
  };
  const primario = () => {
    const token = tokens[atual];
    if (!token) throw new SyntaxError('A expressão está incompleta.');
    if (token.tipo === 'numero') {
      atual++;
      return token.valor;
    }
    if (token.tipo === '(') {
      atual++;
      const valor = parseExpressao();
      if (tokens[atual]?.tipo !== ')') throw new SyntaxError('Faltou fechar um parêntese.');
      atual++;
      return valor;
    }
    throw new SyntaxError('A expressão está inválida.');
  };
  const unario = () => {
    const tipo = tokens[atual]?.tipo;
    if (tipo === '+' || tipo === '-') {
      atual++;
      const valor = unario();
      return tipo === '-' ? -valor : valor;
    }
    return primario();
  };
  const termo = () => {
    let valor = unario();
    while (tokens[atual]?.tipo === '*' || tokens[atual]?.tipo === '/') {
      const operador = tokens[atual++].tipo;
      const proximo = unario();
      if (operador === '/' && proximo === 0) throw new RangeError('Não é possível dividir por zero.');
      valor = verNumero(operador === '*' ? valor * proximo : valor / proximo);
    }
    return valor;
  };
  const parseExpressao = () => {
    let valor = termo();
    while (tokens[atual]?.tipo === '+' || tokens[atual]?.tipo === '-') {
      const operador = tokens[atual++].tipo;
      const proximo = termo();
      valor = verNumero(operador === '+' ? valor + proximo : valor - proximo);
    }
    return valor;
  };
  const resultado = verNumero(parseExpressao());
  if (atual !== tokens.length) throw new SyntaxError('A expressão está inválida.');
  return Number(resultado.toPrecision(15)) || 0;
}

if (typeof module !== 'undefined') module.exports = { calcularExpressao };
