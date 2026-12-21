import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { checkCompleteness } from '../src/core/rules/checks';
import { Report, type ConvertOptions, type DocType } from '../src/core/types';
import { makeDocx, p, type Extras } from './helpers/make-docx';

const B = '<w:b/>';
const opts = (docType: DocType): ConvertOptions => ({ docType, font: 'Times New Roman', insertToc: false });

async function check(body: string, docType: DocType, extras?: Extras) {
  const pkg = await openDocx(await makeDocx(body, extras));
  const report = new Report();
  checkCompleteness(pkg, classifyDocument(pkg), opts(docType), report);
  return report;
}
const codes = (r: Report) => r.items.map((i) => i.code).sort();

const FULL =
  p('UNIVERSIDADE X') + p('AUTOR') + p('TÍTULO') +
  p('Trabalho de Conclusão de Curso apresentado ao curso de Y.') +
  p('RESUMO') + p('texto do resumo') + p('SUMÁRIO') + p('1 INTRODUÇÃO', '', B) + p('texto') + p('REFERÊNCIAS') + p('SILVA, A.');

describe('checkCompleteness', () => {
  it('tcc without anything is missing capa, folha de rosto, resumo, sumário and referências', async () => {
    const r = await check(p('só texto'), 'tcc');
    for (const c of ['missing-capa', 'missing-folha-rosto', 'missing-resumo', 'missing-sumario', 'missing-referencias']) expect(r.has(c)).toBe(true);
    expect(r.has('no-headings')).toBe(true);
    expect(r.items.every((i) => i.kind === 'attention')).toBe(true);
  });
  it('a complete tcc raises no missing-* item', async () => {
    const r = await check(FULL, 'tcc');
    expect(codes(r).filter((c) => c.startsWith('missing-'))).toEqual([]);
  });
  it('trabalho does not expect resumo; relatorio expects neither resumo nor folha de rosto', async () => {
    const t = await check(p('só texto'), 'trabalho');
    expect(t.has('missing-resumo')).toBe(false);
    expect(t.has('missing-folha-rosto')).toBe(true);
    const rel = await check(p('só texto'), 'relatorio');
    expect(rel.has('missing-resumo')).toBe(false);
    expect(rel.has('missing-folha-rosto')).toBe(false);
    expect(rel.has('missing-capa')).toBe(true);
    expect(rel.has('missing-sumario')).toBe(true);
  });
  it('capa needs at least 3 non-empty cover paragraphs', async () => {
    const two = await check(p('UNIVERSIDADE') + p('AUTOR') + p('1 INTRODUÇÃO', '', B), 'tcc');
    expect(two.has('missing-capa')).toBe(true);
    const three = await check(p('UNIVERSIDADE') + p('AUTOR') + p('TÍTULO') + p('1 INTRODUÇÃO', '', B), 'tcc');
    expect(three.has('missing-capa')).toBe(false);
  });
  it('tracked changes and comments are reported (Review Focus 4)', async () => {
    const ins = '<w:p><w:ins w:id="1" w:author="a"><w:r><w:t>novo</w:t></w:r></w:ins></w:p>';
    const r = await check(ins + p('1 INTRODUÇÃO', '', B), 'relatorio', { comments: true });
    expect(r.has('tracked-changes')).toBe(true);
    expect(r.has('comments')).toBe(true);
    const clean = await check(FULL, 'tcc');
    expect(clean.has('tracked-changes')).toBe(false);
    expect(clean.has('comments')).toBe(false);
  });
});
