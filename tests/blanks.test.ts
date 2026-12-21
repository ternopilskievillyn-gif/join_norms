import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { removeBlankSpacers } from '../src/core/rules/blanks';
import { Report, type ConvertOptions } from '../src/core/types';
import { W_NS, paragraphs, textOf } from '../src/core/xml';
import { makeDocx, p } from './helpers/make-docx';

const OPTS: ConvertOptions = { docType: 'relatorio', font: 'Times New Roman', insertToc: false };
const B = '<w:b/>';
const empty = '<w:p/>';
const sectBreak = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>';

async function run(body: string) {
  const pkg = await openDocx(await makeDocx(body));
  const report = new Report();
  const removed = removeBlankSpacers(pkg, classifyDocument(pkg), OPTS, report);
  const texts = paragraphs(pkg.document).map((x) => (x.getElementsByTagNameNS(W_NS, 'sectPr').length ? '[SECT]' : textOf(x)));
  return { pkg, report, removed, texts };
}

describe('removeBlankSpacers (blank lines that spill onto a blank page)', () => {
  it('removes empty paragraphs right before a section break, keeping the break itself', async () => {
    const { texts, removed, report } = await run(p('1 INTRODUÇÃO', '', B) + p('texto') + empty + empty + empty + sectBreak + p('2 MÉTODO', '', B));
    expect(texts).toEqual(['1 INTRODUÇÃO', 'texto', '[SECT]', '2 MÉTODO']);
    expect(removed).toBe(3);
    expect(report.items.find((i) => i.code === 'blank-lines')?.count).toBe(3);
  });
  it('removes empty paragraphs right before a heading that starts a new page', async () => {
    const { texts } = await run(p('1 INTRODUÇÃO', '', B) + p('texto') + empty + empty + p('2 MÉTODO', '', B) + p('mais'));
    expect(texts).toEqual(['1 INTRODUÇÃO', 'texto', '2 MÉTODO', 'mais']);
  });
  it('keeps blank lines inside the text, and never touches the cover', async () => {
    const { texts, removed } = await run(empty + empty + p('UNIVERSIDADE') + empty + empty + p('1 INTRODUÇÃO', '', B) + p('a') + empty + p('b'));
    expect(texts).toEqual(['', '', 'UNIVERSIDADE', '', '', '1 INTRODUÇÃO', 'a', '', 'b']);
    expect(removed).toBe(0);
  });
  it('keeps empty paragraphs that hold something: a page break, a drawing or a field', async () => {
    const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    const drawing = '<w:p><w:r><w:drawing/></w:r></w:p>';
    const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>';
    const { removed } = await run(p('1 INTRODUÇÃO', '', B) + p('t') + pageBreak + drawing + field + p('2 MÉTODO', '', B));
    expect(removed).toBe(0);
  });
  it('does not merge two tables: an empty paragraph between them stays', async () => {
    const tbl = (t: string) => `<w:tbl><w:tr><w:tc>${p(t)}</w:tc></w:tr></w:tbl>`;
    const { removed } = await run(p('1 INTRODUÇÃO', '', B) + tbl('a') + empty + tbl('b') + p('2 MÉTODO', '', B));
    expect(removed).toBe(0);
  });
});
