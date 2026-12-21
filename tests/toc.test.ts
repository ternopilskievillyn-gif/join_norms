import { describe, it, expect } from 'vitest';
import { openDocx, saveDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { insertToc } from '../src/core/rules/toc';
import { Report, type ConvertOptions } from '../src/core/types';
import { W_NS, getAttr, textOf, paragraphs } from '../src/core/xml';
import { makeDocx, p } from './helpers/make-docx';

const B = '<w:b/>';
const on = (insert: boolean): ConvertOptions => ({ docType: 'tcc', font: 'Times New Roman', insertToc: insert });
const BODY = p('UNIVERSIDADE') + p('1 INTRODUÇÃO', '', B) + p('texto') + p('1.1 Contexto', '', B) + p('REFERÊNCIAS');

async function run(bytes: Uint8Array, insert = true) {
  const pkg = await openDocx(bytes);
  const report = new Report();
  const inserted = await insertToc(pkg, classifyDocument(pkg), on(insert), report);
  return { pkg, report, inserted };
}

describe('insertToc', () => {
  it('inserts SUMÁRIO title and a TOC field before the first h1, with outline levels and updateFields', async () => {
    const { pkg, report, inserted } = await run(await makeDocx(BODY));
    expect(inserted).toBe(true);
    const ps = paragraphs(pkg.document);
    const idxTitle = ps.findIndex((x) => textOf(x) === 'SUMÁRIO');
    const idxH1 = ps.findIndex((x) => textOf(x) === '1 INTRODUÇÃO');
    expect(idxTitle).toBeGreaterThan(0);
    expect(idxTitle).toBeLessThan(idxH1);
    const instr = Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'instrText')).map((i) => i.textContent);
    expect(instr.some((t) => t!.includes('TOC \\o "1-5" \\h \\z \\u'))).toBe(true);
    const lvl = (t: string) => getAttr(ps.find((x) => textOf(x) === t)!.getElementsByTagNameNS(W_NS, 'outlineLvl')[0], 'val');
    expect(lvl('1 INTRODUÇÃO')).toBe('0');
    expect(lvl('1.1 Contexto')).toBe('1');
    expect(lvl('REFERÊNCIAS')).toBe('0');
    expect(getAttr(pkg.settings!.getElementsByTagNameNS(W_NS, 'updateFields')[0], 'val')).toBe('true');
    expect(report.has('toc-inserted')).toBe(true);
    expect(report.has('toc-update')).toBe(true);
  });
  it('second call on the result returns false and does not duplicate', async () => {
    const first = await run(await makeDocx(BODY));
    const second = await run(await saveDocx(first.pkg));
    expect(second.inserted).toBe(false);
    expect(paragraphs(second.pkg.document).filter((x) => textOf(x) === 'SUMÁRIO').length).toBe(1);
  });
  it('does nothing when the option is off', async () => {
    const { pkg, inserted } = await run(await makeDocx(BODY), false);
    expect(inserted).toBe(false);
    expect(paragraphs(pkg.document).some((x) => textOf(x) === 'SUMÁRIO')).toBe(false);
  });
  it('without any h1 it cannot place the toc and warns', async () => {
    const { report, inserted } = await run(await makeDocx(p('só texto')));
    expect(inserted).toBe(false);
    expect(report.has('toc-not-inserted')).toBe(true);
  });
});

describe('existing table of contents', () => {
  const FIELD = (txt: string) =>
    `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${txt}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
  it('asks Word to refresh it (pages move after formatting) and tells the user', async () => {
    const { pkg, report, inserted } = await run(await makeDocx(p('SUMÁRIO') + FIELD('1 INTRODUÇÃO 3') + p('1 INTRODUÇÃO', '', B) + p('texto')), false);
    expect(inserted).toBe(false);
    expect(getAttr(pkg.settings!.getElementsByTagNameNS(W_NS, 'updateFields')[0], 'val')).toBe('true');
    expect(report.items.find((i) => i.code === 'toc-update')?.kind).toBe('attention');
  });
  it('does nothing when the document has no table of contents field', async () => {
    const { pkg, report } = await run(await makeDocx(p('1 INTRODUÇÃO', '', B) + p('texto')), false);
    expect(pkg.settings?.getElementsByTagNameNS(W_NS, 'updateFields').length ?? 0).toBe(0);
    expect(report.has('toc-update')).toBe(false);
  });
});
