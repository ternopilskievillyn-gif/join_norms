# Conversor ABNT Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Site estático em que se envia um `.docx` e se baixa o mesmo documento reformatado nas normas ABNT, com relatório do que foi corrigido e do que exige atenção, tudo processado no navegador.

**Architecture:** Um `.docx` é um zip de XML. `JSZip` abre o arquivo, as regras ABNT editam o XML do próprio documento (nunca regeneram nem mudam o texto) e o zip é regravado. Um classificador atribui um papel (corpo, título, citação longa, legenda, referência...) a cada parágrafo, por estilos do Word e, na falta deles, por heurística. Cada regra recebe os parágrafos classificados e escreve no `Report`. A UI em marrom (Vite + TypeScript, sem framework) orquestra envio, pré-visualização, relatório e download.

**Tech Stack:** Vite, TypeScript, JSZip, docx-preview, Vitest (ambiente jsdom), Firebase Hosting (plano Spark).

**Spec:** `docs/superpowers/specs/2026-12-21-conversor-abnt-design.md`

**Nota sobre git:** a pasta não é um repositório e o usuário não pediu commits; por isso o plano não tem passos de commit.

## Global Constraints

Valores da spec, que valem para todas as tarefas (twips: 1 cm = 566,93; `w:sz` em meio-pontos):

- Papel A4: 11906 × 16838 twips. Margens: superior e esquerda 3 cm = **1701**; inferior e direita 2 cm = **1134**.
- Fonte única à escolha: `Times New Roman` ou `Arial`; corpo tamanho 12 (`w:sz` 24); cor preta.
- Corpo: espaçamento 1,5 (`w:line` 360, `lineRule` auto), justificado (`w:jc` `both`), recuo de primeira linha 1,25 cm = **709**.
- Citação longa: recuo à esquerda 4 cm = **2268**, tamanho 10 (`w:sz` 20), espaçamento simples (`w:line` 240), sem aspas no começo e no fim (só relatório se tiver).
- Notas de rodapé, legendas, fontes de figuras/tabelas: tamanho 10, espaçamento simples.
- Referências: alinhadas à esquerda, espaçamento simples, uma linha em branco entre elas (`w:after` 240).
- Numeração de páginas no canto superior direito, tamanho 10, visível a partir da primeira página de texto.
- Maiúsculas de títulos via propriedade `w:caps` (nunca reescrever o texto).
- Entrada só `.docx`, até 25 MB (`25 * 1024 * 1024` bytes). Saída `nome_ABNT.docx`. Nenhum envio de arquivo para servidor, sem analytics.
- Interface em português do Brasil; paleta: `#2B1D14` texto, `#6F4E37` café, `#B07A4A` caramelo, `#E8D9C5` areia, `#F6EFE6` creme.
- Anti-objetivo central: o texto (todos os `w:t`) fica idêntico antes e depois, exceto o sumário inserido por opção.
- Toda decisão por heurística aparece no relatório como "atenção".

## Review Focus

Entradas que a spec implica e nenhuma tarefa exerce por si só; cada uma tem seu teste na tarefa dona:

1. **Documento sem nenhum estilo de título** (tudo "Normal"): o classificador usa heurística e o relatório diz que detectou por heurística (Tarefa 3, 9).
2. **Converter duas vezes** o mesmo arquivo: saída idêntica, sem seção ou sumário duplicados (Tarefa 7, 9).
3. **Tabelas e listas**: parágrafos dentro de `w:tbl` e parágrafos com `w:numPr` não ganham recuo de primeira linha nem justificado forçado (Tarefa 4).
4. **Documento incomum**: vazio, só imagens, sumário dentro de `w:sdt`, revisões rastreadas (`w:ins`/`w:del`) e comentários (Tarefa 3, 8).
5. **Arquivos errados**: `.doc` antigo, PDF renomeado, zip que não é docx, docx com senha, zip corrompido, acima de 25 MB (Tarefa 2); nome de arquivo com acento e espaços (Tarefa 10).

---

## Estrutura de arquivos

```
package.json  tsconfig.json  vite.config.ts  index.html  firebase.json  README.md
src/main.ts                    # liga UI e conversão
src/styles.css                 # tema marrom
src/core/types.ts              # tipos, Report, DocxError
src/core/xml.ts                # helpers de XML do Word e ordem de filhos
src/core/docx-package.ts       # openDocx / saveDocx / validações
src/core/classify.ts           # papel de cada parágrafo
src/core/convert.ts            # convertDocx: orquestra as regras
src/core/filename.ts           # outputName
src/core/rules/layout.ts       # página, fontes, parágrafos de corpo
src/core/rules/headings.ts     # títulos e títulos sem numeração
src/core/rules/blocks.ts       # citações, legendas, fontes, tabelas, notas, referências
src/core/rules/pagenumber.ts   # seções e numeração de páginas
src/core/rules/checks.ts       # itens ausentes, revisões, comentários
src/core/rules/toc.ts          # inserção opcional do sumário
src/ui/messages.ts  src/ui/report-view.ts  src/ui/preview.ts
tests/helpers/make-docx.ts     tests/*.test.ts
```

---

### Task 1: Projeto, tipos e gerador de `.docx` de teste

**Files:**
- Create: `package.json`, `tsconfig.json`, `vite.config.ts`, `index.html` (casca mínima), `src/core/types.ts`, `src/core/xml.ts`, `tests/helpers/make-docx.ts`
- Test: `tests/make-docx.test.ts`, `tests/xml.test.ts`

**Interfaces:**
- Produces (`types.ts`):
  - `type DocType = 'tcc' | 'trabalho' | 'relatorio'`; `type FontFamily = 'Times New Roman' | 'Arial'`
  - `interface ConvertOptions { docType: DocType; font: FontFamily; insertToc: boolean }`
  - `type ErrorCode = 'not-docx' | 'legacy-doc' | 'encrypted' | 'corrupt' | 'too-large'`; `class DocxError extends Error { constructor(public code: ErrorCode) }`
  - `interface ReportItem { kind: 'fixed' | 'attention'; code: string; message: string; count?: number }`
  - `class Report { items: ReportItem[]; fixed(code: string, message: string, count?: number): void; attention(code: string, message: string, count?: number): void; has(code: string): boolean }`
- Produces (`xml.ts`): `W_NS: string`; `wEl(doc: XMLDocument, tag: string, attrs?: Record<string,string>): Element` (tag sem prefixo, ex. `'pPr'`); `setProp(parent: Element, tag: string, attrs: Record<string,string> | null): Element | null` substitui o filho `w:tag` existente ou o insere na posição certa pela ordem do esquema (`PPR_ORDER`, `RPR_ORDER`, `SECTPR_ORDER`), `null` remove; `paragraphs(root: Document | Element): Element[]` (todos os `w:p`); `textOf(p: Element): string` (concatena `w:t`); `getAttr(el: Element, name: string): string | null`.
- Produces (`make-docx.ts`): `makeDocx(bodyXml: string, extras?: { styles?: string; footnotes?: string; comments?: boolean; headers?: Record<string,string> }): Promise<Uint8Array>`; `p(text: string, pPr?: string, rPr?: string): string`; `parseXml(xml: string): XMLDocument`.

- [ ] **Step 1: Criar o projeto.** `npm init`, dependências `jszip`, `docx-preview`; dev `vite`, `typescript`, `vitest`, `jsdom`. Scripts `dev`, `build` (`tsc --noEmit && vite build`), `test` (`vitest run`). `vite.config.ts` com `test: { environment: 'jsdom' }`. `tsconfig` com `strict: true`, `target ES2022`, `lib` com `DOM`.
- [ ] **Step 2: Escrever os testes que falham.** `make-docx.test.ts`: `makeDocx(p('Olá'))` produz zip com `[Content_Types].xml`, `word/document.xml` e `word/_rels/document.xml.rels`; o `document.xml` contém `Olá` e é XML válido. `xml.test.ts`: `setProp` num `w:pPr` com `<w:jc/>` e `<w:spacing/>` ao inserir `w:ind` fica entre `spacing` e `jc` (ordem do esquema); `setProp(..., null)` remove; chamar duas vezes substitui, não duplica.
- [ ] **Step 3: Rodar `npx vitest run`.** Esperado: FAIL (módulos inexistentes).
- [ ] **Step 4: Implementar** `types.ts`, `xml.ts` e `make-docx.ts` conforme as assinaturas. As ordens do esquema vêm da especificação OOXML (`CT_PPr`: `pStyle, keepNext, keepLines, pageBreakBefore, numPr, pBdr, shd, tabs, spacing, ind, contextualSpacing, jc, outlineLvl, rPr, sectPr`; `CT_RPr`: `rStyle, rFonts, b, bCs, i, iCs, caps, color, sz, szCs, highlight`; `CT_SectPr`: `headerReference, footerReference, type, pgSz, pgMar, pgNumType, titlePg`). Use só `getElementsByTagNameNS(W_NS, ...)`, nunca `querySelector`.
- [ ] **Step 5: Rodar `npx vitest run`.** Esperado: PASS.

### Task 2: Abrir e salvar o pacote `.docx`, com validação

**Files:**
- Create: `src/core/docx-package.ts`
- Test: `tests/docx-package.test.ts`

**Interfaces:**
- Consumes: `DocxError`, `ErrorCode` (Tarefa 1); `makeDocx`.
- Produces:
  - `MAX_BYTES: number`
  - `interface DocxPackage { zip: JSZip; document: XMLDocument; styles: XMLDocument | null; footnotes: XMLDocument | null; settings: XMLDocument | null; contentTypes: XMLDocument; documentRels: XMLDocument; hasComments: boolean }`
  - `openDocx(data: ArrayBuffer | Uint8Array): Promise<DocxPackage>` (lança `DocxError`)
  - `saveDocx(pkg: DocxPackage): Promise<Uint8Array>` (reserializa todas as partes XML carregadas e regrava o zip)

- [ ] **Step 1: Escrever os testes que falham** (cada um espera `rejects` com `code` exato):
  - bytes `D0 CF 11 E0` sem `EncryptedPackage` em UTF-16LE → `'legacy-doc'`; com ele → `'encrypted'`
  - começa com `%PDF` → `'not-docx'`; zip sem `word/document.xml` (ex.: com arquivo `mimetype`, como `.odt`) → `'not-docx'`
  - bytes aleatórios que não são zip, e zip truncado → `'corrupt'`
  - tamanho `> MAX_BYTES` → `'too-large'` (checar antes de qualquer parse)
  - `openDocx(await makeDocx(p('x')))` → `styles` e `footnotes` nulos quando ausentes, `hasComments` verdadeiro só se há `word/comments.xml`
  - round-trip: `saveDocx(await openDocx(d))` reabre e preserva uma parte binária extra (`word/media/a.png`) byte a byte
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar** `openDocx`/`saveDocx` em `src/core/docx-package.ts`, com `DOMParser` e `XMLSerializer` nativos; o `document.xml` serializado deve manter a declaração `<?xml ... standalone="yes"?>`.
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 3: Classificador de parágrafos

**Files:**
- Create: `src/core/classify.ts`
- Test: `tests/classify.test.ts`

**Interfaces:**
- Consumes: `DocxPackage`, `paragraphs`, `textOf`.
- Produces:
  - `type Role = 'cover' | 'body' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'title-unnumbered' | 'quote-long' | 'caption' | 'source' | 'reference' | 'toc' | 'table-cell' | 'figure' | 'empty'`
  - `interface ParaInfo { el: Element; role: Role; by: 'style' | 'heuristic' | 'position'; text: string }`
  - `classifyDocument(pkg: DocxPackage): ParaInfo[]` (só os parágrafos de `word/document.xml`, em ordem)
  - `UNNUMBERED_TITLES: string[]` (sem acento e em maiúsculas: `RESUMO, ABSTRACT, SUMARIO, REFERENCIAS, APENDICE, ANEXO, AGRADECIMENTOS, LISTA DE ILUSTRACOES, LISTA DE TABELAS, LISTA DE ABREVIATURAS E SIGLAS, LISTA DE SIMBOLOS`, aceitando sufixos como `APÊNDICE A`)

- [ ] **Step 1: Escrever os testes que falham**, um por regra, com fixtures de `makeDocx`:
  - estilos `Heading1..5` e `Título 1..5` (resolvidos pelo nome em `styles.xml`) → `h1..h5`, `by: 'style'`; estilos de citação, legenda e sumário idem
  - **sem estilos (Review Focus 1):** `1 INTRODUÇÃO` negrito → `h1`, `by: 'heuristic'`; `2.1 Contexto histórico` → `h2`; `3.1.1.1 Algo` → `h4`; frase longa começando com `1.` e terminando em ponto → `body`
  - `Resumo`/`REFERÊNCIAS`/`Apêndice A` → `title-unnumbered`, ignorando acento e caixa
  - `Figura 3 – Mapa`, `Tabela 1`, `Quadro 2` → `caption`; `Fonte: IBGE (2020)` → `source`
  - parágrafos depois de `REFERÊNCIAS` até o próximo título → `reference`
  - citação longa por heurística: recuo à esquerda ≥ 1134 twips e texto > 250 caracteres; texto curto com o mesmo recuo continua `body`
  - parágrafo dentro de `w:tbl` → `table-cell`; com `w:drawing` e sem texto → `figure`; sem texto e sem desenho → `empty`
  - antes do primeiro `h1` ou `title-unnumbered`, tudo é `cover` (`by: 'position'`); se não houver nenhum título, nada é `cover` e tudo é `body`
  - **Review Focus 4:** parágrafos dentro de `w:sdt` com `docPartGallery` "Table of Contents" ou com `instrText` contendo `TOC` → `toc`; documento sem parágrafos → lista vazia sem erro
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar `classifyDocument`.** Ordem de decisão: tabela → sumário → desenho/vazio → estilo → heurística (título sem numeração, título numerado curto ≤ 120 caracteres e em negrito ou maiúsculas, legenda, fonte, citação) → região de referências → `body`; por fim marcar `cover` por posição. O nível de título numerado é o número de pontos mais 1.
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 4: Página, fontes e parágrafos de corpo

**Files:**
- Create: `src/core/rules/layout.ts`
- Test: `tests/layout.test.ts`

**Interfaces:**
- Consumes: `DocxPackage`, `ParaInfo`, `ConvertOptions`, `Report`, `setProp`.
- Produces (todas `(pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report) => void`):
  - `applyPageLayout`: em **todo** `w:sectPr`, `pgSz` A4 e `pgMar` top 1701, left 1701, bottom 1134, right 1134, header 709, footer 709, gutter 0; cria um `sectPr` final no `w:body` se não existir
  - `applyFonts`: em todo `w:r` do documento e das notas de rodapé: `rFonts` (ascii, hAnsi, cs, eastAsia = fonte; **remover** `asciiTheme`, `hAnsiTheme`, `eastAsiaTheme`, `cstheme`), `color` removida, `sz`/`szCs` 24 (20 para os papéis `quote-long`, `caption`, `source` e para notas de rodapé); também `docDefaults` e o estilo `Normal` em `styles.xml`
  - `applyBodyParagraphs`: para `body`: `spacing line=360 lineRule=auto before=0 after=0`, `jc both`, `ind firstLine=709` (remove `left`, `hanging`, `right`)

- [ ] **Step 1: Escrever os testes que falham:**
  - `pgMar` e `pgSz` com os valores exatos acima, também num documento com duas seções
  - fonte: um run com `asciiTheme="majorHAnsi"` e `color 2F5496` sai com `rFonts ascii="Times New Roman"`, sem atributos de tema, sem `w:color`; negrito e itálico do run continuam
  - corpo: parágrafo `body` recebe exatamente `line=360`, `jc both`, `firstLine=709`
  - **Review Focus 3:** parágrafo `body` com `w:numPr` mantém `w:ind` e `w:jc` originais mas recebe espaçamento e fonte; `table-cell` recebe só fonte e `line=240`, sem `firstLine` e sem `jc` forçado; `cover` recebe só fonte
  - o relatório ganha `fixed` com os códigos `page-layout`, `font`, `body-format`, com `count` do número de parágrafos alterados
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar** as três funções em `src/core/rules/layout.ts` usando `setProp`. Só registrar item `fixed` se algo mudou de fato.
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 5: Títulos

**Files:**
- Create: `src/core/rules/headings.ts`
- Test: `tests/headings.test.ts`

**Interfaces:**
- Consumes: mesmas das regras da Tarefa 4.
- Produces: `applyHeadings(pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report): void`

Formato por papel (fonte e tamanho 12; todos com `jc left`, `ind` zerado, `line 360`, `before 0`, `after 360`, `keepNext`): `h1` `caps` + negrito + `pageBreakBefore`; `h2` `caps`, sem negrito; `h3` negrito, sem `caps`; `h4` itálico; `h5` normal. `title-unnumbered`: igual a `h1` mas `jc center`. Remove `caps`, `b`, `i` herdados que contrariem o papel (direto no run).

- [ ] **Step 1: Escrever os testes que falham:** um por papel conferindo `caps`/`b`/`i`/`jc`/`pageBreakBefore`; o texto do título continua exatamente igual (maiúsculas só via `w:caps`); títulos detectados por heurística geram `attention` `heading-heuristic` com a contagem; títulos por estilo, não.
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar `applyHeadings`**; registrar `fixed` `headings`.
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 6: Citações, legendas, fontes, tabelas, notas de rodapé e referências

**Files:**
- Create: `src/core/rules/blocks.ts`
- Test: `tests/blocks.test.ts`

**Interfaces:**
- Produces: `applyBlocks(pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report): void`

Formatos: `quote-long`: `ind left=2268` sem `firstLine`, `line 240`, `jc both`; `caption` e `source`: `jc center`, `line 240`, `ind` zerado; `reference`: `jc left`, `line 240`, `after 240`, `ind` zerado; notas de rodapé (todo `w:p` em `footnotes.xml`, menos separadores): `line 240`, `jc both`, `ind` zerado. O tamanho 10 já é aplicado por `applyFonts` (Tarefa 4).

- [ ] **Step 1: Escrever os testes que falham:** valores exatos acima para cada papel; citação longa que começa e termina com aspas gera `attention` `quote-marks` (não altera o texto); `Figura` com a legenda **abaixo** do desenho gera `attention` `caption-position`, legenda acima não; sem `footnotes.xml` não quebra; `reference` ganha `fixed` `references`; citação detectada por heurística gera `attention` `quote-heuristic`.
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar `applyBlocks`.**
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 7: Seções e numeração de páginas

**Files:**
- Create: `src/core/rules/pagenumber.ts`
- Test: `tests/pagenumber.test.ts`

**Interfaces:**
- Consumes: `DocxPackage` (usa `zip`, `contentTypes`, `documentRels`).
- Produces: `applyPageNumbers(pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report): void`

Comportamento: o início do texto é o primeiro `h1` que não seja `title-unnumbered`; o cabeçalho é um `word/headerN.xml` novo com um campo `PAGE` à direita, tamanho 10, na fonte escolhida (registrar em `[Content_Types].xml` e em `document.xml.rels`). Seções antes do início do texto ficam sem `headerReference`; cada `sectPr` na seção do início do texto e depois dela recebe `headerReference type="default"`. Se o início do texto cair no meio de uma seção, inserir antes dele um parágrafo vazio com `sectPr` (copiando `pgSz`/`pgMar`, `type nextPage`), reaproveitando um que já termine o parágrafo imediatamente anterior. Remover `headerReference`/`footerReference` e `titlePg` preexistentes nas seções afetadas; se havia cabeçalho/rodapé com texto, `attention` `header-replaced`. A contagem de páginas não reinicia. Sem início do texto detectado: numerar desde a página 1 e `attention` `no-body-start`.

- [ ] **Step 1: Escrever os testes que falham:** (a) documento com capa + `1 INTRODUÇÃO`: o `sectPr` final tem `headerReference`, existe uma seção anterior sem cabeçalho, o cabeçalho contém `PAGE`, `jc right` e `sz 20`; (b) sem `h1` → todas as seções com cabeçalho e `attention` `no-body-start`; (c) **idempotência (Review Focus 2):** aplicar duas vezes dá o mesmo número de `sectPr` e de partes `header*.xml`; (d) rodapé preexistente com texto é removido com `attention`.
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar `applyPageNumbers`.**
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 8: Verificações do relatório e sumário opcional

**Files:**
- Create: `src/core/rules/checks.ts`, `src/core/rules/toc.ts`
- Test: `tests/checks.test.ts`, `tests/toc.test.ts`

**Interfaces:**
- Produces:
  - `checkCompleteness(pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report): void`
  - `insertToc(pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report): boolean` (retorna `true` se inseriu; o chamador reclassifica)

Itens esperados por tipo: `tcc` → capa, folha de rosto, resumo, sumário, referências; `trabalho` → capa, folha de rosto, sumário, referências; `relatorio` → capa, sumário, referências. Capa presente = região `cover` com ≥ 3 parágrafos não vazios; folha de rosto presente = `cover` contém o texto `apresentad` ou `trabalho de conclusão` (sem acento, sem caixa); o restante pela existência de `title-unnumbered` correspondente ou de papel `toc`. Faltando: `attention` com código `missing-capa|missing-folha-rosto|missing-resumo|missing-sumario|missing-referencias`. Também: `w:ins`/`w:del` no documento → `attention` `tracked-changes`; `pkg.hasComments` → `attention` `comments`; nenhum título detectado → `attention` `no-headings`.

`insertToc`: só se `opts.insertToc` e não há papel `toc`. Insere, antes do primeiro `h1` não sem numeração, um parágrafo `SUMÁRIO` (já com a estrutura de título sem numeração) e um parágrafo com campo complexo `TOC \o "1-5" \h \z \u`; marca `w:outlineLvl` (0 a 4) nos títulos detectados por heurística para que o campo os encontre; define `w:updateFields` em `settings.xml` (criando-o e registrando se faltar). `fixed` `toc-inserted`. Inserir a única vez: com `toc` existente, devolve `false`.

- [ ] **Step 1: Escrever os testes que falham:** um por item `missing-*` por tipo (relatório não exige folha de rosto nem resumo); capa com ≥ 3 parágrafos passa; `w:ins` gera `tracked-changes`; `comments` com `hasComments`; `insertToc` insere título e campo antes do `h1`, define `outlineLvl` em título heurístico, `updateFields` em settings, e **segunda chamada** sobre o resultado retorna `false` sem duplicar; com `insertToc: false` não insere e `missing-sumario` aparece.
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar** as duas funções.
- [ ] **Step 4: Rodar o teste.** Esperado: PASS.

### Task 9: Orquestrador `convertDocx` e testes de integração

**Files:**
- Create: `src/core/convert.ts`
- Test: `tests/convert.test.ts`

**Interfaces:**
- Consumes: todas as tarefas anteriores.
- Produces: `convertDocx(input: ArrayBuffer | Uint8Array, options: ConvertOptions): Promise<{ output: Uint8Array; report: Report }>` (propaga `DocxError`)

Ordem: `openDocx` → `classifyDocument` → `insertToc` (se inseriu, reclassificar) → `applyPageLayout` → `applyFonts` → `applyBodyParagraphs` → `applyHeadings` → `applyBlocks` → `applyPageNumbers` → `checkCompleteness` → `saveDocx`.

- [ ] **Step 1: Escrever os testes que falham**, usando um TCC sintético (capa, folha de rosto, RESUMO, SUMÁRIO, `1 INTRODUÇÃO`, `1.1` subtítulo, parágrafos, citação longa, tabela com legenda e fonte, nota de rodapé, REFERÊNCIAS com 3 itens):
  - **texto preservado:** a concatenação de todos os `w:t` do `document.xml` e das notas é igual antes e depois (com `insertToc: false`)
  - **idempotência:** `convertDocx` sobre a saída gera `document.xml` idêntico ao da primeira saída (comparação de string), inclusive com `insertToc: true`
  - **Review Focus 1:** o mesmo TCC sem nenhum estilo, só com formatação direta, produz o mesmo resultado de formatação e relatório com `heading-heuristic`
  - **Review Focus 4:** documento vazio e documento só com imagem convertem sem erro; mídia (`word/media/*`) preservada; `w:ins` preservado
  - arquivo inválido propaga `DocxError` com o `code` correto
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar `convertDocx`** em `src/core/convert.ts`.
- [ ] **Step 4: Rodar `npx vitest run`.** Esperado: toda a suíte PASS.
- [ ] **Step 5: Teste manual com documento real:** pedir ao usuário um `.docx` real (ou usar um que ele indicar), converter por um script de uma linha com `tsx`/vitest, abrir a saída no Word e conferir margens, numeração, títulos e que o arquivo abre sem aviso de corrupção. Anotar qualquer divergência como correção nesta tarefa.

### Task 10: Interface, tema marrom, publicação

**Files:**
- Create: `src/core/filename.ts`, `src/ui/messages.ts`, `src/ui/report-view.ts`, `src/ui/preview.ts`, `src/main.ts`, `src/styles.css`, `firebase.json`, `README.md`
- Modify: `index.html`
- Test: `tests/filename.test.ts`, `tests/ui.test.ts`

**Interfaces:**
- Consumes: `convertDocx`, `Report`, `DocxError`, `ErrorCode`.
- Produces: `outputName(original: string): string`; `errorMessage(code: ErrorCode): string` (texto em pt-BR para cada código); `renderReport(report: Report, container: HTMLElement): void`; `renderPreview(data: Uint8Array, container: HTMLElement): Promise<void>` (via `renderAsync` do `docx-preview`; falha de pré-visualização mostra aviso e não impede o download).

- [ ] **Step 1: Escrever os testes que falham:** `outputName('relatório final.docx')` → `relatório final_ABNT.docx`; `'TCC.DOCX'` → `TCC_ABNT.docx`; `'a.b.docx'` → `a.b_ABNT.docx`; sem extensão → `nome_ABNT.docx`. `errorMessage` devolve texto não vazio para os 5 códigos (iterar por todos). `renderReport` com um item `fixed` e um `attention` cria duas listas com títulos "Corrigido automaticamente" e "Precisa da sua atenção", mostra `count` quando houver, e usa `textContent` (não `innerHTML`) — um `message` com `<img onerror>` não vira elemento.
- [ ] **Step 2: Rodar o teste.** Esperado: FAIL.
- [ ] **Step 3: Implementar** `filename.ts`, `messages.ts`, `report-view.ts`, `preview.ts`.
- [ ] **Step 4: Montar a tela** (`index.html`, `main.ts`, `styles.css`) conforme o esboço da spec §7: seletores de tipo e fonte, opção "Inserir sumário", área de soltar arquivo operável por teclado (um `<label>` ligado a um `<input type="file" accept=".docx">`), mensagem "Seu arquivo não sai do seu computador", estado de carregamento, pré-visualização ao lado do relatório e botão "Baixar" com `outputName`. Variáveis CSS com a paleta das Global Constraints; contraste de texto ≥ 4,5:1; avisos âmbar e sucessos verde-oliva dessaturados; layout responsivo (uma coluna abaixo de 800 px).
- [ ] **Step 5: Publicação.** `firebase.json` com `hosting.public: "dist"`, `cleanUrls`, SPA sem rewrites desnecessários e cabeçalho `Content-Security-Policy` restrito a `self`; `README.md` com `npm run dev`, `npm test`, `npm run build` e `firebase deploy --only hosting` (o deploy é feito pelo usuário).
- [ ] **Step 6: Rodar `npx vitest run` e `npm run build`.** Esperado: testes PASS e build gerando `dist/`.
- [ ] **Step 7: Verificar no navegador:** `npm run dev`, abrir a página, enviar o `.docx` sintético e um arquivo `.pdf` (deve aparecer a mensagem de erro em pt-BR), tirar captura de tela e conferir tons de marrom, pré-visualização, relatório e download. Corrigir o que estiver fora do esboço.
