import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { applyBlocks } from '../src/core/rules/blocks';
import { Report, type ConvertOptions } from '../src/core/types';
import { W_NS, getAttr } from '../src/core/xml';
import { makeDocx, p, type Extras } from './helpers/make-docx';

const OPTS: ConvertOptions = { docType: 'tcc', font: 'Times New Roman', insertToc: false };
const B = '<w:b/>';
const H = p('1 INTRODUÇÃO', '', B);

async function run(body: string, extras?: Extras) {
  const pkg = await openDocx(await makeDocx(body, extras));
  const paras = classifyDocument(pkg);
  const report = new Report();
  applyBlocks(pkg, paras, OPTS, report);
  return { pkg, paras, report };
}
const first = (e: Element | Document, tag: string) => e.getElementsByTagNameNS(W_NS, tag)[0] as Element | undefined;
const at = (paras: { el: Element; text: string }[], t: string) => paras.find((x) => x.text === t)!.el;
const A = (e: Element | undefined, n: string) => (e ? getAttr(e, n) : null);
const LONG = 'a'.repeat(260);

describe('applyBlocks', () => {
  it('long quote: left 4cm, single spacing, justified', async () => {
    const { paras, report } = await run(H + p(LONG, '<w:ind w:left="2268" w:firstLine="709"/>'));
    const e = at(paras, LONG);
    expect(A(first(e, 'ind'), 'left')).toBe('2268');
    expect(A(first(e, 'ind'), 'firstLine')).toBeNull();
    expect(A(first(e, 'spacing'), 'line')).toBe('240');
    expect(A(first(e, 'jc'), 'val')).toBe('both');
    expect(report.has('quotes')).toBe(true);
    expect(report.items.find((i) => i.code === 'quote-heuristic')).toMatchObject({ kind: 'attention', count: 1 });
  });
  it('quote wrapped in quotation marks is reported, text untouched', async () => {
    const t = '“' + 'a'.repeat(260) + '”';
    const { paras, report } = await run(H + p(t, '<w:ind w:left="2268"/>'));
    expect(at(paras, t).textContent).toContain('“');
    expect(report.has('quote-marks')).toBe(true);
  });
  it('captions and sources: centered, single, no indent', async () => {
    const { paras } = await run(H + p('Figura 1 – X', '<w:ind w:firstLine="709"/>') + p('Fonte: Y.'));
    for (const t of ['Figura 1 – X', 'Fonte: Y.']) {
      const e = at(paras, t);
      expect(A(first(e, 'jc'), 'val')).toBe('center');
      expect(A(first(e, 'spacing'), 'line')).toBe('240');
      expect(A(first(e, 'ind'), 'firstLine')).toBe('0');
    }
  });
  it('caption below a figure is reported, above is not', async () => {
    const fig = '<w:p><w:r><w:drawing/></w:r></w:p>';
    const below = await run(H + fig + p('Figura 1 – X') + p('texto'));
    expect(below.report.has('caption-position')).toBe(true);
    const above = await run(H + p('Figura 1 – X') + fig + p('Fonte: Y.'));
    expect(above.report.has('caption-position')).toBe(false);
  });
  it('references: left, single spacing, blank line after', async () => {
    const { paras, report } = await run(H + p('REFERÊNCIAS') + p('SILVA, A. Livro. 2020.', '<w:jc w:val="both"/><w:ind w:firstLine="709"/>'));
    const e = at(paras, 'SILVA, A. Livro. 2020.');
    expect(A(first(e, 'jc'), 'val')).toBe('left');
    expect(A(first(e, 'spacing'), 'line')).toBe('240');
    expect(A(first(e, 'spacing'), 'after')).toBe('240');
    expect(A(first(e, 'ind'), 'firstLine')).toBe('0');
    expect(report.has('references')).toBe(true);
  });
  it('footnotes: single spacing, justified, no indent; separators skipped; absent footnotes ok', async () => {
    const fns = '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' + `<w:footnote w:id="1">${p('nota', '<w:ind w:firstLine="709"/>')}</w:footnote>`;
    const { pkg, report } = await run(H, { footnotes: fns });
    const notes = Array.from(pkg.footnotes!.getElementsByTagNameNS(W_NS, 'footnote'));
    const ppr = first(notes[1], 'pPr')!;
    expect(A(first(ppr, 'spacing'), 'line')).toBe('240');
    expect(A(first(ppr, 'jc'), 'val')).toBe('both');
    expect(A(first(ppr, 'ind'), 'firstLine')).toBe('0');
    expect(first(notes[0], 'pPr')).toBeUndefined();
    expect(report.has('footnotes')).toBe(true);
    await run(H);
  });
});
