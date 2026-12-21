import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument, type ParaInfo } from '../src/core/classify';
import { makeDocx, p, type Extras } from './helpers/make-docx';

async function classify(body: string, extras?: Extras): Promise<ParaInfo[]> {
  return classifyDocument(await openDocx(await makeDocx(body, extras)));
}
const roleOf = (r: ParaInfo[], text: string) => r.find((x) => x.text === text)!;
const B = '<w:b/>';
const style = (id: string, name: string) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/></w:style>`;
const ps = (id: string) => `<w:pStyle w:val="${id}"/>`;

describe('by Word styles', () => {
  it('maps heading styles (English and Portuguese names) to h1..h5', async () => {
    const styles = [1, 2, 3, 4, 5].map((n) => style(`H${n}`, n % 2 ? `heading ${n}` : `Título ${n}`)).join('');
    const body = [1, 2, 3, 4, 5].map((n) => p(`Seção ${n}`, ps(`H${n}`))).join('');
    const r = await classify(body, { styles });
    [1, 2, 3, 4, 5].forEach((n) => {
      const x = roleOf(r, `Seção ${n}`);
      expect(x.role).toBe(`h${n}`);
      expect(x.by).toBe('style');
    });
  });
  it('maps quote, caption and toc styles', async () => {
    const styles = style('Q', 'Quote') + style('C', 'Legenda') + style('T1', 'toc 1');
    const r = await classify(p('Capa'.repeat(1)) + p('1 TÍTULO', '', B) + p('citado', ps('Q')) + p('Figura 9', ps('C')) + p('1 Intro ..... 3', ps('T1')), { styles });
    expect(roleOf(r, 'citado').role).toBe('quote-long');
    expect(roleOf(r, 'Figura 9').role).toBe('caption');
    expect(roleOf(r, '1 Intro ..... 3').role).toBe('toc');
  });
});

describe('heuristics without any heading style (Review Focus 1)', () => {
  it('numbered headings by bold or caps get levels from the dots', async () => {
    const r = await classify(
      p('1 INTRODUÇÃO', '', B) + p('2.1 Contexto histórico', '', B) + p('3.1.1.1 Algo', '', B) + p('4 METODOLOGIA'),
    );
    expect(roleOf(r, '1 INTRODUÇÃO')).toMatchObject({ role: 'h1', by: 'heuristic' });
    expect(roleOf(r, '2.1 Contexto histórico').role).toBe('h2');
    expect(roleOf(r, '3.1.1.1 Algo').role).toBe('h4');
    expect(roleOf(r, '4 METODOLOGIA').role).toBe('h1');
  });
  it('already-formatted headings (not bold, caps by property) are still recognised', async () => {
    const r = await classify(
      p('1 Introdução', '', '<w:b/>') + p('1.1 Contexto histórico') + p('1.1.1.1 Algo', '', '<w:i/>') + p('2 Metodologia', '', '<w:caps/>') + p('3 uma linha de lista sem negrito'),
    );
    expect(roleOf(r, '1.1 Contexto histórico')).toMatchObject({ role: 'h2', by: 'heuristic' });
    expect(roleOf(r, '1.1.1.1 Algo').role).toBe('h4');
    expect(roleOf(r, '2 Metodologia').role).toBe('h1');
    expect(roleOf(r, '3 uma linha de lista sem negrito').role).toBe('body');
  });
  it('a long sentence starting with "1." and ending in a period stays body', async () => {
    const t = '1. Esta é uma frase longa de lista que descreve o procedimento adotado pelos pesquisadores em campo.';
    const r = await classify(p('1 INTRODUÇÃO', '', B) + p(t, '', B));
    expect(roleOf(r, t).role).toBe('body');
  });
  it('unnumbered titles ignore accent and case', async () => {
    const r = await classify(p('Resumo') + p('REFERÊNCIAS') + p('Apêndice A') + p('Sumário'));
    for (const t of ['Resumo', 'REFERÊNCIAS', 'Apêndice A', 'Sumário']) expect(roleOf(r, t).role).toBe('title-unnumbered');
  });
  it('captions and sources', async () => {
    const r = await classify(p('1 INTRODUÇÃO', '', B) + p('Figura 3 – Mapa') + p('Tabela 1') + p('Quadro 2 – X') + p('Fonte: IBGE (2020).'));
    expect(roleOf(r, 'Figura 3 – Mapa').role).toBe('caption');
    expect(roleOf(r, 'Tabela 1').role).toBe('caption');
    expect(roleOf(r, 'Quadro 2 – X').role).toBe('caption');
    expect(roleOf(r, 'Fonte: IBGE (2020).').role).toBe('source');
  });
  it('paragraphs after REFERÊNCIAS are references until the next title', async () => {
    const r = await classify(p('1 INTRODUÇÃO', '', B) + p('texto') + p('REFERÊNCIAS') + p('SILVA, A. Livro. 2020.') + p('') + p('SOUZA, B. Outro. 2019.') + p('APÊNDICE A') + p('depois'));
    expect(roleOf(r, 'SILVA, A. Livro. 2020.').role).toBe('reference');
    expect(roleOf(r, 'SOUZA, B. Outro. 2019.').role).toBe('reference');
    expect(roleOf(r, 'depois').role).toBe('body');
  });
  it('long quote by indent ≥ 1134 twips and > 250 chars; short indented text stays body', async () => {
    const long = 'a'.repeat(260);
    const r = await classify(p('1 INTRODUÇÃO', '', B) + p(long, '<w:ind w:left="2268"/>') + p('curto', '<w:ind w:left="2268"/>'));
    expect(roleOf(r, long)).toMatchObject({ role: 'quote-long', by: 'heuristic' });
    expect(roleOf(r, 'curto').role).toBe('body');
  });
});

describe('structure', () => {
  it('table cells, figures and empty paragraphs', async () => {
    const tbl = `<w:tbl><w:tr><w:tc>${p('célula')}</w:tc></w:tr></w:tbl>`;
    const fig = '<w:p><w:r><w:drawing/></w:r></w:p>';
    const r = await classify(p('1 INTRODUÇÃO', '', B) + tbl + fig + p(''));
    expect(roleOf(r, 'célula').role).toBe('table-cell');
    expect(r.filter((x) => x.role === 'figure').length).toBe(1);
    expect(r.filter((x) => x.role === 'empty').length).toBe(1);
  });
  it('everything before the first h1/unnumbered title is cover; none if no title exists', async () => {
    const r = await classify(p('UNIVERSIDADE X') + p('Autor') + p('1 INTRODUÇÃO', '', B) + p('texto'));
    expect(roleOf(r, 'UNIVERSIDADE X')).toMatchObject({ role: 'cover', by: 'position' });
    expect(roleOf(r, 'texto').role).toBe('body');
    const r2 = await classify(p('só texto') + p('mais texto'));
    expect(r2.every((x) => x.role === 'body')).toBe(true);
  });
  it('toc inside an sdt gallery or with a TOC field is toc (Review Focus 4)', async () => {
    const sdt = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent>${p('Sumário')}${p('1 Intro 3')}</w:sdtContent></w:sdt>`;
    const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r><w:r><w:t>entrada</w:t></w:r></w:p>';
    const r = await classify(p('capa') + sdt + field + p('1 INTRODUÇÃO', '', B));
    expect(roleOf(r, '1 Intro 3').role).toBe('toc');
    expect(roleOf(r, 'Sumário').role).toBe('toc');
    expect(roleOf(r, 'entrada').role).toBe('toc');
  });
  it('document with no paragraphs gives an empty list', async () => {
    expect(await classify('')).toEqual([]);
  });
});
