const $ = id => document.getElementById(id);
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const CHAVE = 'conferencia-v1';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const NAO_ENCONTRADO = 'Não encontrado';
const ENTREGUE_PRODUCAO = 'Entregue a produção';
let est = null;   // {nome, b64, valores:{linha:numero|string}, pesos, pos}
let plan = null;  // {zip, caminho, doc, cab, colFisico, itens}
let saida = null;
let resultadoCalculadora = null;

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
  for (const aba of tags(wb, 'sheet')) {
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
    const colCod = (cab.find(([, v]) => norm(v).startsWith('codigo')) || cab[0])[0];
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
    return { zip, caminho, doc, cab, colFisico, itens };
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

function definirCalculadoraAberta(aberta) {
  const painel = $('painelCalc');
  painel.classList.toggle('is-open', aberta);
  painel.setAttribute('aria-hidden', String(!aberta));
  painel.inert = !aberta;
  $('abrirCalc').setAttribute('aria-expanded', String(aberta));
}

function abrirItem(p) {
  definirCalculadoraAberta(false);
  est.pos = p; salvar();
  const it = plan.itens[p];
  $('pos').textContent = `Item ${p + 1} de ${plan.itens.length} · linha ${it.n}${it.grupo ? ' · ' + it.grupo : ''} · ${preenchidos()} preenchidos`;
  $('prog').max = plan.itens.length; $('prog').value = preenchidos();
  $('info').replaceChildren(...plan.cab.filter(([c]) => c !== plan.colFisico).map(([c, titulo]) => {
    const d = el('div', '', /descri/.test(norm(titulo)) ? 'full' : '');
    // código e lote são identificadores: sem separador de milhar
    const v = /codigo|lote/.test(norm(titulo)) ? String(it.cel[c] ?? '—') : mostrar(it.cel[c]);
    d.append(el('dt', titulo), el('dd', v, d.className ? 'nome' : ''));
    return d;
  }));
  const atual = est.valores[it.n];
  $('naoEncontrado').checked = atual === NAO_ENCONTRADO;
  $('entregueProducao').checked = atual === ENTREGUE_PRODUCAO;
  const alternativaMarcada = $('naoEncontrado').checked || $('entregueProducao').checked;
  $('entradaQuantidade').hidden = alternativaMarcada;
  $('qtd').value = atual === undefined || atual === NAO_ENCONTRADO || atual === ENTREGUE_PRODUCAO ? '' : num(atual);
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
  const v = interpretar($('qtd').value);
  $('previa').textContent = v === null ? ' ' : Number.isNaN(v) ? 'Número inválido' : 'Será gravado: ' + num(v);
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
    const [a, b, c] = plan.cab.map(([col]) => it.cel[col]);
    const btn = el('button', '', 'item');
    const valor = est.valores[it.n];
    const resultado = it.n in est.valores ? (valor === NAO_ENCONTRADO || valor === ENTREGUE_PRODUCAO ? valor : num(valor)) : 'pendente';
    btn.append(el('span', `${b} (${a} · lote ${c})`), el('b', resultado, it.n in est.valores ? '' : 'err'));
    btn.onclick = () => abrirItem(p);
    return [btn];
  }));
}

async function gerarArquivo() {
  const doc = plan.doc.cloneNode(true);
  const col = plan.colFisico;
  const linhas = Object.fromEntries(tags(doc, 'row').map(r => [r.getAttribute('r'), r]));
  for (const it of plan.itens) {
    const row = linhas[it.n], ref = col + it.n;
    let c = tags(row, 'c').find(x => x.getAttribute('r') === ref);
    const v = est.valores[it.n];
    if (v === undefined) continue;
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
  const zip = await JSZip.loadAsync(await plan.zip.generateAsync({ type: 'uint8array' }));
  zip.file(plan.caminho, new XMLSerializer().serializeToString(doc));
  const blob = await zip.generateAsync({ type: 'blob', mimeType: XLSX, compression: 'DEFLATE' });
  const nome = est.nome.replace(/\.xlsx$/i, '') + ' - preenchido.xlsx';
  return new File([blob], nome, { type: XLSX });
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
  const bytes = Uint8Array.from(atob(estado.b64), c => c.charCodeAt(0));
  plan = await lerPlanilha(bytes);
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
    await carregar({ nome: f.name, b64: btoa(s), valores: {}, pos: 0 });
  } catch (err) { $('erro').textContent = 'Erro ao abrir: ' + err.message; }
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
$('qtd').oninput = previa;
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
