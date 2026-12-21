import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { applyHeadings } from '../src/core/rules/headings';
import { Report, type ConvertOptions } from '../src/core/types';
import { W_NS, getAttr, textOf } from '../src/core/xml';
import { makeDocx, p, type Extras } from './helpers/make-docx';

const OPTS: ConvertOptions = { docType: 'tcc', font: 'Times New Roman', insertToc: false };
const B = '<w:b/>';

async function run(body: string, extras?: Extras) {
  const pkg = await openDocx(await makeDocx(body, extras));
  const paras = classifyDocument(pkg);
  const report = new Report();
  applyHeadings(pkg, paras, OPTS, report);
  return { pkg, paras, report };
}
const el = (paras: { el: Element; text: string }[], t: string) => paras.find((x) => x.text === t)!.el;
const first = (e: Element, tag: string) => e.getElementsByTagNameNS(W_NS, tag)[0] as Element | undefined;
const on = (e: Element, tag: string) => {
  const x = first(first(e, 'rPr')!, tag);
  if (!x) return false;
  const v = getAttr(x, 'val');
  return v !== '0' && v !== 'false';
};

describe('applyHeadings', () => {
  it('h1: caps + bold, left, page break before, spacing 360/0/360, keepNext', async () => {
    const { paras } = await run(p('1 Introdução', '', B));
    const e = el(paras, '1 Introdução');
    expect(on(e, 'caps')).toBe(true); expect(on(e, 'b')).toBe(true); expect(on(e, 'i')).toBe(false);
    const ppr = first(e, 'pPr')!;
    expect(getAttr(first(ppr, 'jc')!, 'val')).toBe('left');
    expect(first(ppr, 'pageBreakBefore')).toBeDefined();
    expect(first(ppr, 'keepNext')).toBeDefined();
    const sp = first(ppr, 'spacing')!;
    expect([getAttr(sp, 'line'), getAttr(sp, 'before'), getAttr(sp, 'after')]).toEqual(['360', '0', '360']);
    expect(getAttr(first(ppr, 'ind')!, 'firstLine')).toBe('0');
  });
  it('h2 caps no bold; h3 bold no caps; h4 italic; h5 plain', async () => {
    const { paras } = await run(
      p('1 INTRO', '', B) + p('1.1 Dois', '', B) + p('1.1.1 Três', '', B) + p('1.1.1.1 Quatro', '', B) + p('1.1.1.1.1 Cinco', '', B),
    );
    const e2 = el(paras, '1.1 Dois'), e3 = el(paras, '1.1.1 Três'), e4 = el(paras, '1.1.1.1 Quatro'), e5 = el(paras, '1.1.1.1.1 Cinco');
    expect([on(e2, 'caps'), on(e2, 'b'), on(e2, 'i')]).toEqual([true, false, false]);
    expect([on(e3, 'caps'), on(e3, 'b'), on(e3, 'i')]).toEqual([false, true, false]);
    expect([on(e4, 'caps'), on(e4, 'b'), on(e4, 'i')]).toEqual([false, false, true]);
    expect([on(e5, 'caps'), on(e5, 'b'), on(e5, 'i')]).toEqual([false, false, false]);
    expect(first(first(e2, 'pPr')!, 'pageBreakBefore')).toBeUndefined();
    for (const e of [e2, e3, e4, e5]) expect(getAttr(first(first(e, 'pPr')!, 'spacing')!, 'before')).toBe('360');
  });
  it('unnumbered titles are centered, bold, caps, page break before', async () => {
    const { paras } = await run(p('Resumo'));
    const e = el(paras, 'Resumo');
    expect(getAttr(first(first(e, 'pPr')!, 'jc')!, 'val')).toBe('center');
    expect(on(e, 'caps') && on(e, 'b')).toBe(true);
    expect(first(first(e, 'pPr')!, 'pageBreakBefore')).toBeDefined();
  });
  it('never changes the text (caps is a property, not a rewrite)', async () => {
    const { paras } = await run(p('1.1 Contexto histórico', '', B) + p('Resumo'));
    expect(paras.map((x) => textOf(x.el))).toEqual(['1.1 Contexto histórico', 'Resumo']);
  });
  it('reports heuristic headings as attention, but not style headings', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style>';
    const a = await run(p('1 INTRO', '', B) + p('1.1 Sub', '', B));
    expect(a.report.items.find((i) => i.code === 'heading-heuristic')).toMatchObject({ kind: 'attention', count: 2 });
    expect(a.report.has('headings')).toBe(true);
    const b = await run(p('Título', '<w:pStyle w:val="H1"/>'), { styles });
    expect(b.report.has('heading-heuristic')).toBe(false);
  });
});
