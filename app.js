const $ = id => document.getElementById(id);
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const CHAVE = 'conferencia-v1';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const NAO_ENCONTRADO = 'Não encontrado';
const ENTREGUE_PRODUCAO = 'Entregue a produção';
let est = null;   // {nome, b64, tipo, valores:{linha:numero|string}, vencimentos:{linha:string}, pesos, pos}
let plan = null;  // {zip, caminho, doc, cab, colFisico, colVencimento, itens}
let saida = null;
let resultadoCalculadora = null;
let tipoNovaContagem = 'vencimento';

const norm = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
function decimal(valor) {
  const texto = String(valor);
  const exp = texto.match(/^(\d+)(?:\.(\d*))?[eE]([+-]?\d+)$/);
  if (!exp) return texto;
  const digitos = exp[1] + (exp[2] || '');
  const pos = exp[1].length + Number(exp[3]);
  if (pos <= 0) return '0.' + '0'.repeat(-pos) + digitos;
  if (pos >= digitos.length) return digitos + '0'.repeat(pos - digitos.length);
  return digitos.slice(0, pos) + '.' + digitos.slice(pos);
}
const num = valor => {
  const [inteiro, fracao] = decimal(valor).split('.');
  return inteiro.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (fracao ? ',' + fracao : '');
};
const numInteiro = valor => String(valor).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
function interpretarInteiro(valor) {
  const texto = String(valor).trim().replace(/\s/g, '');
  if (!texto) return null;
  if (/^\d+$/.test(texto)) return texto.replace(/^0+(?=\d)/, '');
  if (/^\d{1,3}(\.\d{3})+$/.test(texto)) return texto.replace(/\./g, '');
  return NaN;
}
function subtrairInteiros(a, b) {
  const primeiro = String(a).replace(/^0+(?=\d)/, '');
  const segundo = String(b).replace(/^0+(?=\d)/, '');
  const comparacao = primeiro.length === segundo.length
    ? primeiro === segundo ? 0 : primeiro < segundo ? -1 : 1
    : primeiro.length < segundo.length ? -1 : 1;
  if (!comparacao) return '0';
  const maior = comparacao > 0 ? primeiro : segundo;
  const menor = (comparacao > 0 ? segundo : primeiro).padStart(maior.length, '0');
  let emprestimo = 0, resultado = '';
  for (let i = maior.length - 1; i >= 0; i--) {
    let digito = Number(maior[i]) - Number(menor[i]) - emprestimo;
    emprestimo = digito < 0 ? 1 : 0;
    if (digito < 0) digito += 10;
    resultado = String(digito) + resultado;
  }
  const diferenca = resultado.replace(/^0+(?=\d)/, '');
  return comparacao > 0 ? diferenca : '-' + diferenca;
}
const numInteiroComSinal = valor => valor.startsWith('-') ? '-' + numInteiro(valor.slice(1)) : numInteiro(valor);
function somarInteiros(a, b) {
  let i = a.length - 1, j = b.length - 1, vaiUm = 0, resultado = '';
  while (i >= 0 || j >= 0 || vaiUm) {
    const soma = (i >= 0 ? Number(a[i--]) : 0) + (j >= 0 ? Number(b[j--]) : 0) + vaiUm;
    resultado = String(soma % 10) + resultado;
    vaiUm = Math.floor(soma / 10);
  }
  return resultado;
}
function somarDecimais(valores) {
  const partes = valores.map(valor => decimal(valor).split('.'));
  const escala = Math.max(0, ...partes.map(([, fracao = '']) => fracao.length));
  const parcelas = partes.map(([inteiro, fracao = '']) => (inteiro + fracao.padEnd(escala, '0')).replace(/^0+(?=\d)/, ''));
  const total = parcelas.reduce(somarInteiros, '0').padStart(escala + 1, '0');
  return escala ? total.slice(0, -escala) + '.' + total.slice(-escala) : total;
}
const tags = (el, t) => [...el.getElementsByTagNameNS(NS, t)];
const colDe = ref => ref.replace(/\d+/g, '');
const colNum = c => [...c].reduce((a, l) => a * 26 + l.charCodeAt(0) - 64, 0);

async function lerPlanilha(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = async p => zip.file(p) ? new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml') : null;
  const wb = await xml('xl/workbook.xml');
  const rels = await xml('xl/_rels/workbook.xml.rels');
  const textos = await xml('xl/sharedStrings.xml');
  const sst = textos ? tags(textos, 'si').map(si => tags(si, 't').map(t => t.textContent).join('')) : [];
  const estilos = await xml('xl/styles.xml');
  const fmts = {};
  if (estilos) tags(estilos, 'numFmt').forEach(f => fmts[f.getAttribute('numFmtId')] = f.getAttribute('formatCode'));
  const xfs = estilos && tags(estilos, 'cellXfs')[0] ? tags(tags(estilos, 'cellXfs')[0], 'xf') : [];
  const ehData = s => {
    const id = Number(xfs[s]?.getAttribute('numFmtId') || 0);
    return (id >= 14 && id <= 22) || /[dy]/i.test((fmts[id] || '').replace(/"[^"]*"|\[[^\]]*\]/g, ''));
  };
  const valor = c => {
    const t = c.getAttribute('t');
    if (t === 'inlineStr') return tags(c, 't').map(x => x.textContent).join('');
    const v = tags(c, 'v')[0]?.textContent;
    if (v === undefined) return '';
    if (t === 's') return sst[Number(v)];
    if (t === 'str' || t === 'e') return v;
    const n = Number(v);
    if (ehData(Number(c.getAttribute('s') || 0)))
      return new Date(Math.round((n - 25569) * 864e5)).toLocaleDateString('pt-BR', { timeZone: 'UTC' });
    return n;
  };
  for (const [indiceAba, aba] of tags(wb, 'sheet').entries()) {
    const rid = aba.getAttribute('r:id');
    const alvo = [...rels.getElementsByTagName('Relationship')].find(r => r.getAttribute('Id') === rid).getAttribute('Target');
    const caminho = alvo.startsWith('/') ? alvo.slice(1) : 'xl/' + alvo;
    const doc = await xml(caminho);
    const linhas = tags(doc, 'row').map(row => ({
      row, n: Number(row.getAttribute('r')),
      cel: Object.fromEntries(tags(row, 'c').map(c => [colDe(c.getAttribute('r')), valor(c)]))
    }));
    const i = linhas.findIndex(l => Object.values(l.cel).some(v => norm(v) === 'fisico'));
    if (i < 0) continue;
    const cab = Object.entries(linhas[i].cel).filter(([, v]) => v !== '');
    const colFisico = cab.find(([, v]) => norm(v) === 'fisico')[0];
    const vencimento = cab.find(([, v]) => norm(v) === 'vencimento');
    const colVencimento = vencimento ? vencimento[0] : null;
    const colCod = (cab.find(([, v]) => norm(v).startsWith('codigo')) || cab[0])[0];
    const colDescricao = (cab.find(([, v]) => /descri/.test(norm(v))) || [null])[0];
    const colLote = (cab.find(([, v]) => norm(v) === 'lote') || [null])[0];
    const colSistema = (cab.find(([, v]) => norm(v) === 'sistema') || cab.find(([, v]) => /estoque/.test(norm(v))) || [null])[0];
    const colDesvio = (cab.find(([, v]) => /desvio/.test(norm(v))) || [null])[0];
    let grupo = '';
    const itens = [];
    for (const l of linhas.slice(i + 1)) {
      if (l.cel[colCod] === undefined || l.cel[colCod] === '') {
        // linhas sem código são separadores (nome do mês)
        grupo = Object.values(l.cel).find(v => v !== '') || grupo;
        continue;
      }
      itens.push({ n: l.n, row: l.row, cel: l.cel, grupo });
    }
    if (!itens.length) throw new Error('Nenhum item encontrado na planilha.');
    return { zip, caminho, doc, indiceAba, cab, colFisico, colVencimento, colCod, colDescricao, colLote, colSistema, colDesvio, linhaCabecalho: linhas[i].n, itens };
  }
  throw new Error('Não encontrei a coluna "Fisico" na planilha.');
}

// 10.507,64 | 10507,64 | 10507.64 | 1.698 (mil seiscentos e noventa e oito)
function interpretar(txt) {
  let s = txt.replace(/\s/g, '');
  if (!s) return null;
  if (/^([1-9]\d{0,2})(\.\d{3})+(,\d+)?$/.test(s) || /^\d+,\d+$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  return /^\d+(\.\d+)?$/.test(s) ? s : NaN;
}

const salvar = () => {
  try { localStorage.setItem(CHAVE, JSON.stringify(est)); }
  catch { alert('Não foi possível salvar o progresso neste aparelho. Não feche o app antes de gerar a planilha.'); }
};
const salvo = () => { try { return JSON.parse(localStorage.getItem(CHAVE)); } catch { return null; } };
const tela = id => { ['inicio', 'item', 'lista', 'fim'].forEach(t => $(t).hidden = t !== id); scrollTo(0, 0); };
const preenchidos = () => plan.itens.filter(i => i.n in est.valores).length;
const el = (tag, txt, cls) => Object.assign(document.createElement(tag), { textContent: txt, className: cls || '' });
const mostrar = v => v === undefined || v === '' ? '—' : typeof v === 'number' ? num(v) : v;
const formatarQuantidade = v => est?.tipo === 'rotulo' ? numInteiro(v) : num(v);

function definirCalculadoraAberta(aberta) {
  const painel = $('painelCalc');
  painel.classList.toggle('is-open', aberta);
  painel.setAttribute('aria-hidden', String(!aberta));
  painel.inert = !aberta;
  $('abrirCalc').setAttribute('aria-expanded', String(aberta));
}

function calcularDesvio(total, item) {
  if (total === undefined || !plan.colSistema) return null;
  const sistema = interpretarInteiro(item.cel[plan.colSistema]);
  if (sistema === null || Number.isNaN(sistema)) return null;
  return subtrairInteiros(String(total), sistema);
}

function atualizarDesvioRotulo() {
  const campo = $('desvioAtual');
  if (!campo || est?.tipo !== 'rotulo') return;
  const item = plan.itens[est.pos];
  const quantidade = interpretarInteiro($('qtd').value);
  const excedente = interpretarInteiro($('excedente').value);
  if (Number.isNaN(quantidade) || Number.isNaN(excedente) || (quantidade === null && excedente === null)) {
    campo.textContent = '—';
    return;
  }
  const total = somarInteiros(quantidade ?? '0', excedente ?? '0');
  const desvio = calcularDesvio(total, item);
  campo.textContent = desvio === null ? '—' : numInteiroComSinal(desvio);
}

function abrirItem(p) {
  definirCalculadoraAberta(false);
  const rotulo = est.tipo === 'rotulo';
  $('alternativasVencimento').hidden = rotulo;
  $('campoVencimento').hidden = rotulo;
  $('abrirCalc').hidden = rotulo;
  $('painelCalc').hidden = rotulo;
  document.querySelector('.calc').hidden = rotulo;
  est.pos = p; salvar();
  const it = plan.itens[p];
  $('pos').textContent = `Item ${p + 1} de ${plan.itens.length} · linha ${it.n}${it.grupo ? ' · ' + it.grupo : ''} · ${preenchidos()} preenchidos`;
  $('prog').max = plan.itens.length; $('prog').value = preenchidos();
  const colunasExibidas = rotulo
    ? plan.cab.filter(([c]) => c !== plan.colFisico && c !== plan.colVencimento)
    : plan.cab.filter(([c]) => c !== plan.colFisico);
  $('info').replaceChildren(...colunasExibidas.map(([c, titulo]) => {
    const d = el('div', '', /descri/.test(norm(titulo)) ? 'full' : '');
    // código e lote são identificadores: sem separador de milhar
    const desvioSalvo = rotulo && c === plan.colDesvio ? calcularDesvio(est.valores[it.n], it) : null;
    const v = rotulo && c === plan.colDesvio
      ? desvioSalvo === null ? '—' : numInteiroComSinal(desvioSalvo)
      : c === plan.colCod || /lote/.test(norm(titulo)) ? String(it.cel[c] ?? '—') : mostrar(it.cel[c]);
    const valor = el('dd', v, d.className ? 'nome' : '');
    if (rotulo && c === plan.colDesvio) valor.id = 'desvioAtual';
    d.append(el('dt', titulo), valor);
    return d;
  }));
  const atual = est.valores[it.n];
  $('naoEncontrado').checked = !rotulo && atual === NAO_ENCONTRADO;
  $('entregueProducao').checked = !rotulo && atual === ENTREGUE_PRODUCAO;
  const alternativaMarcada = $('naoEncontrado').checked || $('entregueProducao').checked;
  $('entradaQuantidade').hidden = alternativaMarcada;
  $('qtd').inputMode = rotulo ? 'numeric' : 'decimal';
  $('rotuloQuantidadeLabel').textContent = rotulo ? 'Quantidade contada' : 'Quantidade no físico';
  $('campoExcedente').hidden = !rotulo;
  const quantidadeAtual = rotulo ? est.contagensRotulo?.[it.n] : atual;
  $('qtd').value = quantidadeAtual === undefined || quantidadeAtual === NAO_ENCONTRADO || quantidadeAtual === ENTREGUE_PRODUCAO
    ? '' : rotulo ? String(quantidadeAtual) : num(quantidadeAtual);
  $('excedente').value = rotulo ? est.excedentes?.[it.n] || '' : '';
  $('vencimento').value = rotulo ? '' : est.vencimentos?.[it.n] || '';
  $('expressaoCalc').value = '';
  $('resultadoCalc').textContent = '';
  $('erroCalc').textContent = '';
  $('usarResultado').disabled = true;
  resultadoCalculadora = null;
  atualizarBarricas();
  previa();
  $('ant').disabled = p === 0;
  tela('item');
  ($('naoEncontrado').checked ? $('naoEncontrado') :
    $('entregueProducao').checked ? $('entregueProducao') : $('qtd')).focus();
}
function previa() {
  const rotulo = est?.tipo === 'rotulo';
  if (rotulo) {
    const quantidade = interpretarInteiro($('qtd').value);
    const excedente = interpretarInteiro($('excedente').value);
    if (Number.isNaN(quantidade) || Number.isNaN(excedente)) {
      $('previa').textContent = 'Use números inteiros, sem casas decimais.';
      atualizarDesvioRotulo();
      return;
    }
    if (quantidade === null && excedente === null) {
      $('previa').textContent = ' ';
      atualizarDesvioRotulo();
      return;
    }
    const contagem = quantidade ?? '0';
    const extra = excedente ?? '0';
    const total = somarInteiros(contagem, extra);
    $('previa').textContent = `Total no físico: ${numInteiro(total)} (${numInteiro(contagem)} + ${numInteiro(extra)})`;
    atualizarDesvioRotulo();
    return;
  }
  const v = interpretar($('qtd').value);
  $('previa').textContent = v === null ? ' ' : Number.isNaN(v)
    ? 'Número inválido'
    : 'Será gravado: ' + formatarQuantidade(v);
}
function pesosDoItem() {
  if (!est.pesos) est.pesos = {};
  const linha = plan.itens[est.pos].n;
  return est.pesos[linha] || (est.pesos[linha] = []);
}
function atualizarBarricas() {
  const pesos = pesosDoItem();
  $('listaBarricas').replaceChildren(...pesos.map((peso, i) => {
    const item = el('li', '');
    item.append(el('span', `Barrica ${i + 1}: ${num(peso)}`));
    const remover = el('button', 'Remover', 'sec');
    remover.type = 'button';
    remover.setAttribute('aria-label', `Remover peso da barrica ${i + 1}`);
    remover.onclick = () => {
      pesos.splice(i, 1);
      if (!pesos.length) delete est.pesos[plan.itens[est.pos].n];
      salvar();
      atualizarBarricas();
    };
    item.append(remover);
    return item;
  }));
  const total = somarDecimais(pesos);
  $('somaBarricas').textContent = `Soma: ${num(total)}`;
  $('usarSoma').disabled = !pesos.length;
  $('usarSomaResultado').disabled = !pesos.length || resultadoCalculadora === null;
}
// grava o que está digitado; retorna false se for inválido
function gravar() {
  const n = plan.itens[est.pos].n;
  if (est.tipo === 'rotulo') {
    const quantidade = interpretarInteiro($('qtd').value);
    const excedente = interpretarInteiro($('excedente').value);
    if (Number.isNaN(quantidade) || Number.isNaN(excedente)) {
      previa();
      (Number.isNaN(quantidade) ? $('qtd') : $('excedente')).focus();
      return false;
    }
    if (quantidade === null && excedente === null) {
      delete est.valores[n];
      delete est.contagensRotulo[n];
      delete est.excedentes[n];
    } else {
      const contagem = quantidade ?? '0';
      const extra = excedente ?? '0';
      est.contagensRotulo[n] = contagem;
      if (excedente === null) delete est.excedentes[n];
      else est.excedentes[n] = extra;
      est.valores[n] = somarInteiros(contagem, extra);
    }
    salvar();
    return true;
  }
  if (!est.vencimentos) est.vencimentos = {};
  salvarVencimento(est.vencimentos, n, $('vencimento').value);
  if ($('naoEncontrado').checked) {
    est.valores[n] = NAO_ENCONTRADO;
    salvar();
    return true;
  }
  if ($('entregueProducao').checked) {
    est.valores[n] = ENTREGUE_PRODUCAO;
    salvar();
    return true;
  }
  const v = interpretar($('qtd').value);
  if (Number.isNaN(v)) { previa(); $('qtd').focus(); return false; }
  if (v === null) delete est.valores[n]; else est.valores[n] = v;
  salvar();
  return true;
}
function avancar() {
  const proximo = proximoPendente();
  if (proximo !== null) abrirItem(proximo); else abrirLista();
}
function proximoPendente() {
  for (let i = 1; i < plan.itens.length; i++) {
    const p = (est.pos + i) % plan.itens.length;
    if (!(plan.itens[p].n in est.valores)) return p;
  }
  return null;
}
function abrirLista() {
  $('resumo').textContent = `${preenchidos()} de ${plan.itens.length} itens preenchidos`;
  for (const valor of ['naoEncontrado', 'entregueProducao']) {
    const opcao = $('filtroEstado').querySelector(`option[value="${valor}"]`);
    opcao.hidden = est.tipo === 'rotulo';
    opcao.disabled = est.tipo === 'rotulo';
  }
  if (est.tipo === 'rotulo' && ['naoEncontrado', 'entregueProducao'].includes($('filtroEstado').value)) $('filtroEstado').value = 'todos';
  filtrar();
  tela('lista');
}
function filtrar() {
  const q = norm($('busca').value);
  const estado = $('filtroEstado').value;
  $('itens').replaceChildren(...plan.itens.flatMap((it, p) => {
    const texto = Object.values(it.cel).join(' ');
    if (q && !norm(texto).includes(q)) return [];
    const preenchido = it.n in est.valores;
    const naoEncontrado = est.valores[it.n] === NAO_ENCONTRADO;
    const entregueProducao = est.valores[it.n] === ENTREGUE_PRODUCAO;
    if (estado === 'pendentes' && preenchido) return [];
    if (estado === 'preenchidos' && (!preenchido || naoEncontrado || entregueProducao)) return [];
    if (estado === 'naoEncontrado' && !naoEncontrado) return [];
    if (estado === 'entregueProducao' && !entregueProducao) return [];
    const a = it.cel[plan.colCod] ?? '';
    const b = plan.colDescricao ? it.cel[plan.colDescricao] ?? '' : '';
    const c = plan.colLote ? it.cel[plan.colLote] ?? '' : '';
    const btn = el('button', '', 'item');
    const valor = est.valores[it.n];
    const resultado = it.n in est.valores ? (valor === NAO_ENCONTRADO || valor === ENTREGUE_PRODUCAO ? valor : formatarQuantidade(valor)) : 'pendente';
    btn.append(el('span', `${b || a}${b && a ? ` (${a})` : ''}${c ? ` · lote ${c}` : ''}`), el('b', resultado, it.n in est.valores ? '' : 'err'));
    btn.onclick = () => abrirItem(p);
    return [btn];
  }));
}

async function gerarArquivo() {
  const doc = plan.doc.cloneNode(true);
  for (const view of tags(doc, 'sheetView')) view.setAttribute('tabSelected', '1');
  const col = plan.colFisico;
  const linhas = Object.fromEntries(tags(doc, 'row').map(r => [r.getAttribute('r'), r]));
  if (est.tipo === 'rotulo' && plan.colVencimento) {
    for (const row of tags(doc, 'row')) {
      const referencia = plan.colVencimento + row.getAttribute('r');
      const celula = tags(row, 'c').find(c => c.getAttribute('r') === referencia);
      if (celula) row.removeChild(celula);
    }
  }
  let colVencimento = est.tipo === 'rotulo' ? null : plan.colVencimento;
  if (est.tipo !== 'rotulo') {
    if (!colVencimento) {
      colVencimento = proximaColuna(plan.cab.map(([cabecalho]) => cabecalho));
      plan.colVencimento = colVencimento;
    }
    const linhaCabecalho = linhas[plan.linhaCabecalho];
    let cabecalhoVencimento = tags(linhaCabecalho, 'c').find(x => x.getAttribute('r') === colVencimento + plan.linhaCabecalho);
    if (!cabecalhoVencimento) {
      cabecalhoVencimento = doc.createElementNS(NS, 'c');
      cabecalhoVencimento.setAttribute('r', colVencimento + plan.linhaCabecalho);
      cabecalhoVencimento.setAttribute('t', 'inlineStr');
      const inline = doc.createElementNS(NS, 'is');
      const texto = doc.createElementNS(NS, 't');
      texto.textContent = 'Vencimento';
      inline.append(texto);
      cabecalhoVencimento.append(inline);
      linhaCabecalho.insertBefore(cabecalhoVencimento, tags(linhaCabecalho, 'c').find(x => colNum(colDe(x.getAttribute('r'))) > colNum(colVencimento)) || null);
    }
  }
  for (const it of plan.itens) {
    const row = linhas[it.n], ref = col + it.n;
    const v = est.valores[it.n];
    if (v !== undefined) {
      let c = tags(row, 'c').find(x => x.getAttribute('r') === ref);
      if (!c) {
        c = doc.createElementNS(NS, 'c');
        c.setAttribute('r', ref);
        row.insertBefore(c, tags(row, 'c').find(x => colNum(colDe(x.getAttribute('r'))) > colNum(col)) || null);
      }
      c.replaceChildren();
      if (v === NAO_ENCONTRADO || v === ENTREGUE_PRODUCAO) {
        c.setAttribute('t', 'inlineStr');
        const texto = doc.createElementNS(NS, 't');
        texto.textContent = v;
        const inline = doc.createElementNS(NS, 'is');
        inline.append(texto);
        c.append(inline);
      } else {
        c.removeAttribute('t');
        const no = doc.createElementNS(NS, 'v');
        no.textContent = String(v);
        c.append(no);
      }
    }
    if (est.tipo === 'rotulo' && v !== undefined && plan.colDesvio) {
      const desvio = calcularDesvio(v, it);
      if (desvio !== null) {
        const refDesvio = plan.colDesvio + it.n;
        let celulaDesvio = tags(row, 'c').find(x => x.getAttribute('r') === refDesvio);
        if (!celulaDesvio) {
          celulaDesvio = doc.createElementNS(NS, 'c');
          celulaDesvio.setAttribute('r', refDesvio);
          row.insertBefore(celulaDesvio, tags(row, 'c').find(x => colNum(colDe(x.getAttribute('r'))) > colNum(plan.colDesvio)) || null);
        }
        celulaDesvio.replaceChildren();
        celulaDesvio.removeAttribute('t');
        const valorDesvio = doc.createElementNS(NS, 'v');
        valorDesvio.textContent = desvio;
        celulaDesvio.append(valorDesvio);
      }
    }
    if (!colVencimento) continue;
    const refVencimento = colVencimento + it.n;
    let celulaVencimento = tags(row, 'c').find(x => x.getAttribute('r') === refVencimento);
    if (!celulaVencimento) {
      celulaVencimento = doc.createElementNS(NS, 'c');
      celulaVencimento.setAttribute('r', refVencimento);
      row.insertBefore(celulaVencimento, tags(row, 'c').find(x => colNum(colDe(x.getAttribute('r'))) > colNum(colVencimento)) || null);
    }
    celulaVencimento.replaceChildren();
    const vencimento = est.vencimentos?.[it.n];
    if (vencimento) {
      celulaVencimento.setAttribute('t', 'inlineStr');
      const inline = doc.createElementNS(NS, 'is');
      const texto = doc.createElementNS(NS, 't');
      texto.textContent = vencimento;
      inline.append(texto);
      celulaVencimento.append(inline);
    } else {
      celulaVencimento.removeAttribute('t');
    }
  }
  const zip = await JSZip.loadAsync(await plan.zip.generateAsync({ type: 'uint8array' }));
  zip.file(plan.caminho, new XMLSerializer().serializeToString(doc));
  if (est.tipo === 'rotulo') {
    await formatarFisicoInteiro(zip, plan.caminho, plan.colFisico, plan.itens);
    if (plan.colDesvio) await formatarFisicoInteiro(zip, plan.caminho, plan.colDesvio, plan.itens);
  }
  await invalidarCadeiaCalculo(zip, plan.indiceAba);
  const blob = await zip.generateAsync({ type: 'blob', mimeType: XLSX, compression: 'DEFLATE' });
  const nome = est.nome.replace(/\.xlsx$/i, '') + ' - preenchido.xlsx';
  return new File([blob], nome, { type: XLSX });
}

async function formatarFisicoInteiro(zip, caminhoPlanilha, colunaFisico, itens) {
  const arquivoEstilos = zip.file('xl/styles.xml');
  if (!arquivoEstilos) return;
  const parse = async arquivo => new DOMParser().parseFromString(await arquivo.async('string'), 'application/xml');
  const estilos = await parse(arquivoEstilos);
  const cellXfs = tags(estilos, 'cellXfs')[0];
  if (!cellXfs) return;
  const estilosBase = tags(cellXfs, 'xf');
  const estiloInteiro = new Map();
  const estiloParaInteiro = indice => {
    if (estiloInteiro.has(indice)) return estiloInteiro.get(indice);
    const base = estilosBase[indice];
    if (!base) return indice;
    if (Number(base.getAttribute('numFmtId') || 0) === 3) return indice;
    const novo = base.cloneNode(true);
    novo.setAttribute('numFmtId', '3');
    novo.setAttribute('applyNumberFormat', '1');
    const novoIndice = tags(cellXfs, 'xf').length;
    cellXfs.appendChild(novo);
    cellXfs.setAttribute('count', String(novoIndice + 1));
    estiloInteiro.set(indice, novoIndice);
    return novoIndice;
  };

  const doc = await parse(zip.file(caminhoPlanilha));
  const linhas = Object.fromEntries(tags(doc, 'row').map(linha => [linha.getAttribute('r'), linha]));
  for (const item of itens) {
    const linha = linhas[item.n];
    if (!linha) continue;
    const ref = colunaFisico + item.n;
    let celula = tags(linha, 'c').find(c => c.getAttribute('r') === ref);
    if (!celula) {
      celula = doc.createElementNS(NS, 'c');
      celula.setAttribute('r', ref);
      linha.insertBefore(celula, tags(linha, 'c').find(c => colNum(colDe(c.getAttribute('r'))) > colNum(colunaFisico)) || null);
    }
    celula.setAttribute('s', String(estiloParaInteiro(Number(celula.getAttribute('s') || 0))));
  }
  zip.file('xl/styles.xml', new XMLSerializer().serializeToString(estilos));
  zip.file(caminhoPlanilha, new XMLSerializer().serializeToString(doc));
}

async function invalidarCadeiaCalculo(zip, indiceAba) {
  const relNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const tiposNs = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const lerXml = async caminho => new DOMParser().parseFromString(await zip.file(caminho).async('string'), 'application/xml');
  const gravarXml = (caminho, documento) => zip.file(caminho, new XMLSerializer().serializeToString(documento));

  zip.remove('xl/calcChain.xml');

  const rels = await lerXml('xl/_rels/workbook.xml.rels');
  for (const rel of [...rels.getElementsByTagNameNS(relNs, 'Relationship')]) {
    if (rel.getAttribute('Type').endsWith('/calcChain')) rel.parentNode.removeChild(rel);
  }
  gravarXml('xl/_rels/workbook.xml.rels', rels);

  const tipos = await lerXml('[Content_Types].xml');
  for (const tipo of [...tipos.getElementsByTagNameNS(tiposNs, 'Override')]) {
    if (tipo.getAttribute('PartName') === '/xl/calcChain.xml') tipo.parentNode.removeChild(tipo);
  }
  gravarXml('[Content_Types].xml', tipos);

  const workbook = await lerXml('xl/workbook.xml');
  const workbookView = tags(workbook, 'workbookView')[0];
  const abas = tags(workbook, 'sheet');
  const indiceAbaAnterior = Number(workbookView?.getAttribute('activeTab') || 0);
  if (workbookView) workbookView.setAttribute('activeTab', String(indiceAba));
  if (indiceAbaAnterior !== indiceAba) {
    const abaAnterior = abas[indiceAbaAnterior];
    const relId = abaAnterior?.getAttribute('r:id');
    const relAnterior = [...rels.getElementsByTagNameNS(relNs, 'Relationship')]
      .find(rel => rel.getAttribute('Id') === relId);
    if (relAnterior) {
      const alvo = relAnterior.getAttribute('Target');
      const caminhoAnterior = alvo.startsWith('/') ? alvo.slice(1) : 'xl/' + alvo;
      if (zip.file(caminhoAnterior)) {
        const abaDoc = await lerXml(caminhoAnterior);
        for (const view of tags(abaDoc, 'sheetView')) view.removeAttribute('tabSelected');
        gravarXml(caminhoAnterior, abaDoc);
      }
    }
  }
  let calc = tags(workbook, 'calcPr')[0];
  if (!calc) {
    calc = workbook.createElementNS(NS, 'calcPr');
    const extensoes = tags(workbook, 'extLst')[0];
    workbook.documentElement.insertBefore(calc, extensoes || null);
  }
  calc.setAttribute('calcMode', 'auto');
  calc.setAttribute('fullCalcOnLoad', '1');
  calc.setAttribute('forceFullCalc', '1');
  gravarXml('xl/workbook.xml', workbook);
}

function baixarArquivo(arquivo) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(arquivo);
  a.download = arquivo.name;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
const baixar = () => baixarArquivo(saida);
async function compartilharArquivo(arquivo) {
  if (!navigator.canShare?.({ files: [arquivo] })) return false;
  await navigator.share({ files: [arquivo], title: arquivo.name });
  return true;
}

async function carregar(estado) {
  estado.tipo ||= 'vencimento';
  const bytes = Uint8Array.from(atob(estado.b64), c => c.charCodeAt(0));
  plan = await lerPlanilha(bytes);
  estado.vencimentos ||= {};
  estado.contagensRotulo ||= {};
  estado.excedentes ||= {};
  if (estado.tipo === 'rotulo') {
    for (const item of plan.itens) {
      if (estado.contagensRotulo[item.n] === undefined && estado.valores[item.n] !== undefined) {
        estado.contagensRotulo[item.n] = String(estado.valores[item.n]);
      }
    }
  }
  if (plan.colVencimento) {
    for (const item of plan.itens) {
      const valor = item.cel[plan.colVencimento];
      const vencimento = normalizarDataVencimento(valor);
      if (estado.vencimentos[item.n] === undefined && vencimento) {
        estado.vencimentos[item.n] = vencimento;
      }
    }
  }
  est = estado; salvar();
  // retoma no item onde parou
  if (preenchidos() === plan.itens.length) abrirLista();
  else if (!(plan.itens[est.pos].n in est.valores)) abrirItem(est.pos);
  else {
    const proximo = proximoPendente();
    if (proximo !== null) abrirItem(proximo); else abrirLista();
  }
}

$('arq').onchange = async e => {
  const f = e.target.files[0];
  e.target.value = '';
  if (!f) return;
  const antigo = salvo();
  if (antigo && Object.keys(antigo.valores).length && !confirm('Isso apaga o preenchimento salvo da planilha anterior. Continuar?')) return;
  $('erro').textContent = '';
  try {
    const b = new Uint8Array(await f.arrayBuffer());
    let s = '';
    for (let i = 0; i < b.length; i += 32768) s += String.fromCharCode(...b.subarray(i, i + 32768));
    await carregar({ nome: f.name, b64: btoa(s), tipo: tipoNovaContagem, valores: {}, pos: 0 });
  } catch (err) { $('erro').textContent = 'Erro ao abrir: ' + err.message; }
};
$('iniciarRotulo').onclick = () => { tipoNovaContagem = 'rotulo'; $('arq').click(); };
$('abrirPlanilha').onclick = e => {
  if (e.target === e.currentTarget) tipoNovaContagem = 'vencimento';
};
$('continuar').onclick = () => carregar(salvo()).catch(err => $('erro').textContent = err.message);
$('criarBase').onclick = async () => {
  const status = $('baseStatus');
  status.className = 'muted';
  status.textContent = '';
  let arquivo;
  try { arquivo = await criarPlanilhaBase(); }
  catch (err) {
    status.className = 'err';
    status.textContent = 'Erro ao criar a planilha base: ' + err.message;
    return;
  }
  try {
    if (await compartilharArquivo(arquivo)) {
      status.textContent = 'Compartilhamento concluído.';
      return;
    }
  } catch (err) {
    if (err.name === 'AbortError') return;
  }
  baixarArquivo(arquivo);
  status.textContent = 'A planilha foi baixada. Para enviar pelo WhatsApp, anexe o arquivo baixado.';
};
$('criarModeloRotulo').onclick = async () => {
  const status = $('baseStatus');
  status.className = 'muted';
  status.textContent = '';
  let arquivo;
  try { arquivo = await criarPlanilhaRotulo(); }
  catch (err) {
    status.className = 'err';
    status.textContent = 'Erro ao criar o modelo de rótulo: ' + err.message;
    return;
  }
  try {
    if (await compartilharArquivo(arquivo)) { status.textContent = 'Compartilhamento concluído.'; return; }
  } catch (err) { if (err.name === 'AbortError') return; }
  baixarArquivo(arquivo);
  status.textContent = 'O modelo foi baixado. Para enviar pelo WhatsApp, anexe o arquivo baixado.';
};
$('qtd').oninput = previa;
$('excedente').oninput = previa;
$('abrirCalc').onclick = () => {
  const aberta = $('abrirCalc').getAttribute('aria-expanded') !== 'true';
  definirCalculadoraAberta(aberta);
  (aberta ? $('expressaoCalc') : $('qtd')).focus();
};
$('painelCalc').onkeydown = e => {
  if (e.key === 'Escape') {
    definirCalculadoraAberta(false);
    $('abrirCalc').focus();
  }
};
$('expressaoCalc').oninput = () => {
  resultadoCalculadora = null;
  $('resultadoCalc').textContent = '';
  $('erroCalc').textContent = '';
  $('usarResultado').disabled = true;
  $('usarSomaResultado').disabled = true;
};
$('expressaoCalc').onkeydown = e => {
  if (e.key === 'Enter') { e.preventDefault(); $('teclasCalc').querySelector('[data-acao="calcular"]').click(); }
};
$('teclasCalc').onclick = e => {
  const botao = e.target.closest('button');
  if (!botao) return;
  const expressao = $('expressaoCalc');
  if (botao.dataset.acao === 'calcular') {
    try {
      resultadoCalculadora = String(calcularExpressao(expressao.value));
      $('resultadoCalc').textContent = 'Resultado: ' + num(resultadoCalculadora);
      $('erroCalc').textContent = '';
      $('usarResultado').disabled = false;
      $('usarSomaResultado').disabled = !pesosDoItem().length;
    } catch (err) {
      if (!(err instanceof SyntaxError) && !(err instanceof RangeError)) throw err;
      resultadoCalculadora = null;
      $('resultadoCalc').textContent = '';
      $('erroCalc').textContent = err.message;
      $('usarResultado').disabled = true;
      $('usarSomaResultado').disabled = true;
    }
    return;
  }
  if (botao.dataset.acao === 'limpar') expressao.value = '';
  else if (botao.dataset.acao === 'apagar') expressao.value = expressao.value.slice(0, -1);
  else if (botao.dataset.valor) expressao.value += botao.dataset.valor;
  expressao.dispatchEvent(new Event('input', { bubbles: true }));
  expressao.focus();
};
$('usarResultado').onclick = () => {
  if (resultadoCalculadora === null) return;
  $('qtd').value = num(resultadoCalculadora);
  previa();
  definirCalculadoraAberta(false);
  $('qtd').focus();
};
$('naoEncontrado').onchange = () => {
  if ($('naoEncontrado').checked) $('entregueProducao').checked = false;
  $('entradaQuantidade').hidden = $('naoEncontrado').checked || $('entregueProducao').checked;
};
$('entregueProducao').onchange = () => {
  if ($('entregueProducao').checked) $('naoEncontrado').checked = false;
  $('entradaQuantidade').hidden = $('naoEncontrado').checked || $('entregueProducao').checked;
};
$('adicionarPeso').onclick = () => {
  const peso = interpretar($('pesoBarrica').value);
  if (peso === null || Number.isNaN(peso)) {
    $('erroBarricas').textContent = 'Informe um peso válido.';
    $('pesoBarrica').focus();
    return;
  }
  pesosDoItem().push(peso);
  $('pesoBarrica').value = '';
  $('erroBarricas').textContent = '';
  salvar();
  atualizarBarricas();
  $('pesoBarrica').focus();
};
$('pesoBarrica').oninput = () => { $('erroBarricas').textContent = ''; };
$('pesoBarrica').onkeydown = e => {
  if (e.key === 'Enter') { e.preventDefault(); $('adicionarPeso').click(); }
};
$('usarSoma').onclick = () => {
  const total = somarDecimais(pesosDoItem());
  $('qtd').value = num(total);
  previa();
  $('qtd').focus();
};
$('usarSomaResultado').onclick = () => {
  if (resultadoCalculadora === null || !pesosDoItem().length) return;
  const total = somarDecimais([...pesosDoItem(), resultadoCalculadora]);
  $('qtd').value = num(total);
  previa();
  definirCalculadoraAberta(false);
  $('qtd').focus();
};
$('form').onsubmit = e => { e.preventDefault(); if (gravar()) avancar(); };
$('ant').onclick = () => { if (gravar()) abrirItem(est.pos - 1); };
$('pular').onclick = () => avancar();
$('verLista').onclick = () => { if (gravar()) abrirLista(); };
$('busca').oninput = filtrar;
$('filtroEstado').onchange = filtrar;
$('gerar').onclick = async () => {
  saida = await gerarArquivo();
  const falta = plan.itens.length - preenchidos();
  $('nomeSaida').textContent = saida.name;
  $('faltam').textContent = falta ? `Atenção: ${falta} item(ns) ficaram com o físico em branco.` : '';
  $('aviso').textContent = '';
  tela('fim');
};
$('compartilhar').onclick = async () => {
  try {
    if (await compartilharArquivo(saida)) return;
  } catch (err) {
    if (err.name === 'AbortError') return;
  }
  baixar();
  $('aviso').textContent = 'Este navegador não permite compartilhar Excel direto. O arquivo foi baixado: abra a pasta Downloads e compartilhe por lá (WhatsApp, e-mail etc.).';
};
$('baixar').onclick = baixar;
$('voltar').onclick = abrirLista;
const inicio = () => {
  const s = salvo();
  $('continuar').hidden = !s;
  if (s) $('continuar').textContent = `Continuar: ${s.nome}`;
  tela('inicio');
};
$('sair').onclick = inicio;
inicio();
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
