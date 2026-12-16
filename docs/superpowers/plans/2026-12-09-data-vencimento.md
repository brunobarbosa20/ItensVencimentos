# Data de vencimento por item Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Permitir informar a data de vencimento de cada item e grava-la na coluna Vencimento da planilha gerada.

**Architecture:** Usar um campo HTML `input[type=date]` no formulario do item, manter as datas em `est.vencimentos` no progresso local e expandir a leitura e a exportacao para reconhecer/criar uma coluna chamada Vencimento.

**Tech Stack:** JavaScript puro, DOM, JSZip, node:test.

**Spec:** Design aprovado na conversa de 2026-12-09.

## Global Constraints

- A coluna da planilha base deve se chamar exatamente `Vencimento`.
- A data do item deve ser opcional e nao pode bloquear o preenchimento da quantidade.
- Datas vazias removem o vencimento do item no estado em memoria.
- A coluna Vencimento deve ser criada na planilha de saida mesmo quando a planilha de entrada nao a possuir.
- O campo Fisico e a quantidade continuam sendo gravados como antes.

## Review Focus

- Planilha base sem linhas de dados: verifica que Vencimento existe como quarto ou quinto cabeçalho, sem linha 2.
- Data vazia: ao limpar o campo, remove o vencimento ao salvar e nao grava uma celula vazia.
- Planilha sem coluna Vencimento: adiciona a coluna na exportacao sem sobrescrever outras colunas.
- Linha com data existente: carrega o valor no campo e preserva na exportacao ao avancar.
- Fisico sem vencimento e vencimento sem Fisico: cada valor deve ser gravado independentemente.

---

### Task 1: Cobrir a planilha base com vencimento

**Files:**
- Modify: `template.js`
- Modify: `template.test.js`

**Interfaces:**
- Consumes: `criarPlanilhaBase()` existente.
- Produces: um XLSX cujo cabeçalho inclui `Vencimento`.

- [ ] **Step 1: Alterar o teste para exigir o cabeçalho Vencimento e a faixa expandida**

Em `template.test.js`, adicionar as assertions de que `Vencimento` aparece no XML da planilha e que a tabela nao referencia uma segunda linha vazia.

- [ ] **Step 2: Executar o teste e confirmar que falha**

Run: `node --test template.test.js`
Expected: falha porque o XML ainda tem somente os quatro cabeçalhos antigos.

- [ ] **Step 3: Atualizar `template.js`**

Adicionar `Vencimento` em `cabecalhos`, expandir `dimension`, larguras das colunas, `<cols>`, filtro automatico e a faixa de dados para a nova coluna.

- [ ] **Step 4: Executar o teste e confirmar que passa**

Run: `node --test template.test.js`
Expected: PASS.

### Task 2: Ler, armazenar e mostrar o vencimento por item

**Files:**
- Modify: `index.html`
- Modify: `app.js`

**Interfaces:**
- Consumes: `plan.cab`, item de `plan.itens`, `est.valores`.
- Produces: `est.vencimentos[linha]` como string ISO `AAAA-MM-DD`, ou propriedade ausente.

- [ ] **Step 1: Adicionar o campo de data ao formulario**

Em `index.html`, dentro de `form`, adicionar um bloco com o rotulo `Data de vencimento` e um campo `id="vencimento" type="date"` entre a quantidade e os botoes de navegacao.

- [ ] **Step 2: Inicializar o progresso com vencimentos**

Em `app.js`, permitir `est` com `vencimentos: {}`. Ao abrir item, carregar `est.vencimentos[it.n] || ''` no campo.

- [ ] **Step 3: Reconhecer a coluna na leitura**

Em `lerPlanilha`, encontrar `colVencimento` pelo cabeçalho normalizado `vencimento` e inclui-lo no retorno `plan` quando existir.

- [ ] **Step 4: Salvar a data junto com o fisico**

Em `gravar`, ler `$('vencimento').value`, remover `est.vencimentos[n]` quando vazio e armazenar a string no objeto, preservando o salvamento atual de quantidade e alternativas.

- [ ] **Step 5: Verificar pelo teste manual mais amplo**

Executar `node --test` e confirmar que os testes existentes permanecem passando.

### Task 3: Exportar o vencimento na planilha final

**Files:**
- Modify: `app.js`

**Interfaces:**
- Consumes: `plan.doc`, `plan.cab`, `est.vencimentos`, `plan.itens`.
- Produces: uma celula em `Vencimento` para cada item com vencimento informado.

- [ ] **Step 1: Determinar a coluna na exportacao**

Em `gerarArquivo`, localizar uma coluna existente pelo cabecalho `Vencimento`; quando nao existir, criar uma nova coluna no fim da linha 1 e atualizar o XML do documento.

- [ ] **Step 2: Criar ou localizar a celula de vencimento**

Para cada item, localizar ou criar a celula na linha e coluna determinadas, na mesma linha que o campo Fisico.

- [ ] **Step 3: Gravar a data como texto ISO**

Quando `est.vencimentos[it.n]` tiver valor, configurar a celula como `inlineStr` e gravar `AAAA-MM-DD`; quando estiver vazio, remover o conteudo da celula sem alterar o restante da linha.

- [ ] **Step 4: Validar os cenarios de entrada e saida**

Abrir a planilha base criada pelo app e confirmar que aparece uma coluna Vencimento; informar uma data em um item e gerar a planilha final; abrir o XLSX e confirmar a data na coluna correspondente.
