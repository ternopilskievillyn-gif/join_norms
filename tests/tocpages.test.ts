import { describe, it, expect } from 'vitest';
import { convertDocx } from '../src/core/convert';
import { openDocx } from '../src/core/docx-package';
import { W_NS, textOf, paragraphs } from '../src/core/xml';
import type { Measurer } from '../src/core/layout/measure';
import type { ConvertOptions } from '../src/core/types';
import { makeDocx, p } from './helpers/make-docx';

const measure: Measurer = (text, f) => text.length * f.size * 0.5;
const opts: ConvertOptions = { docType: 'tcc', font: 'Times New Roman', insertToc: false };
const B = '<w:b/>';
const BREAK = '<w:pageBreakBefore/>';

const entry = (name: string, label: string, old: string) =>
  `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="${name}"><w:r><w:t>${label}</w:t></w:r><w:r><w:tab/></w:r>` +
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF ${name} \\h </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${old}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>`;

const toc = (rows: [string, string, string][]) =>
  `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
  rows.map((r) => entry(...r)).join('') +
  `<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;

const heading = (name: string, text: string, firstRun = '', pPr = BREAK) =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:bookmarkStart w:id="1" w:name="${name}"/><w:r><w:rPr>${B}</w:rPr>${firstRun}<w:t>${text}</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`;

async function pagesInToc(body: string): Promise<string[]> {
  const { output } = await convertDocx(await makeDocx(body, { styles: STYLES }), opts, { measure });
  const pkg = await openDocx(output);
  return paragraphs(pkg.document)
    .filter((x) => x.getElementsByTagNameNS(W_NS, 'instrText')[0]?.textContent?.includes('PAGEREF'))
    .map((x) => textOf(x).replace(/^.*\t/, '').replace(/^.*?(\d+)$/, '$1'));
}

const ROWS: [string, string, string][] = [
  ['_Toc1', '1 INTRODUÇÃO', '9'],
  ['_Toc2', '2 TEORIA', '9'],
  ['_Toc3', 'REFERÊNCIAS', '9'],
];
const STYLES = '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>';
const TEXT = p('texto do trabalho');

describe('updateTocPages', () => {
  it('writes the page each title lands on when the file has no saved page breaks', async () => {
    const body = p('capa') + p('SUMÁRIO') + toc(ROWS) +
      heading('_Toc1', '1 INTRODUÇÃO') + TEXT +
      heading('_Toc2', '2 TEORIA') + TEXT +
      heading('_Toc3', 'REFERÊNCIAS');
    const nums = await pagesInToc(body);
    expect(nums).toEqual(['3', '4', '5']);
  });

  it('starts counting from the page Word saved for the first title', async () => {
    const mark = '<w:lastRenderedPageBreak/>';
    const body = p('capa') + `<w:p><w:r>${mark}<w:t>folha</w:t></w:r></w:p>` + `<w:p><w:r>${mark}<w:t>SUMÁRIO</w:t></w:r></w:p>` + toc(ROWS) +
      heading('_Toc1', '1 INTRODUÇÃO', mark) + TEXT +
      heading('_Toc2', '2 TEORIA') + TEXT +
      heading('_Toc3', 'REFERÊNCIAS');
    expect(await pagesInToc(body)).toEqual(['4', '5', '6']);
  });

  it('keeps the old numbers when the title does not open its page and nothing is known about the cover', async () => {
    const box = '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/></w:drawing></w:r>';
    const body = `<w:p>${box}<w:r><w:t>capa</w:t></w:r></w:p>` + p('SUMÁRIO') + toc(ROWS) +
      heading('_Toc1', '1 INTRODUÇÃO') + TEXT +
      heading('_Toc2', '2 TEORIA') + TEXT +
      heading('_Toc3', 'REFERÊNCIAS');
    expect(await pagesInToc(body)).toEqual(['9', '9', '9']);
  });

  it('adds a result when the field had none and reports it', async () => {
    const noResult = `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>1 INTRODUÇÃO</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Toc1 </w:instrText></w:r><w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>` +
      `<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
    const { output, report } = await convertDocx(await makeDocx(p('SUMÁRIO') + noResult + heading('_Toc1', '1 INTRODUÇÃO'), { styles: STYLES }), opts, { measure });
    const pkg = await openDocx(output);
    expect(report.has('toc-pages')).toBe(true);
    expect(textOf(paragraphs(pkg.document).find((x) => textOf(x).includes('1 INTRODUÇÃO') && x.getElementsByTagNameNS(W_NS, 'instrText').length)!)).toMatch(/2$/);
  });

  it('gives a page number back to an entry that lost its field', async () => {
    const lost = '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="_Toc2"><w:r><w:t>2 TEORIA</w:t></w:r><w:r><w:tab/></w:r></w:hyperlink></w:p>';
    const body = p('SUMÁRIO') + toc(ROWS.slice(0, 1)).replace(/<w:p><w:r><w:fldChar w:fldCharType="end"\/><\/w:r><\/w:p>$/, lost + '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>') +
      heading('_Toc1', '1 INTRODUÇÃO') + TEXT + heading('_Toc2', '2 TEORIA');
    const { output } = await convertDocx(await makeDocx(body, { styles: STYLES }), opts, { measure });
    const pkg = await openDocx(output);
    const row = paragraphs(pkg.document).find((x) => textOf(x).startsWith('2 TEORIA') && x.getElementsByTagNameNS(W_NS, 'hyperlink').length)!;
    expect(textOf(row)).toBe('2 TEORIA3');
    expect(row.getElementsByTagNameNS(W_NS, 'instrText')[0].textContent).toContain('PAGEREF _Toc2');
  });

  it('relinks an entry whose bookmark disappeared to the heading with the same title', async () => {
    const dead = '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="_Toc99"><w:r><w:t>2</w:t></w:r><w:r><w:t>TEORIA</w:t></w:r><w:r><w:tab/></w:r></w:hyperlink></w:p>';
    const body = p('SUMÁRIO') + toc(ROWS.slice(0, 1)).replace(/<w:p><w:r><w:fldChar w:fldCharType="end"\/><\/w:r><\/w:p>$/, dead + '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>') +
      heading('_Toc1', '1 INTRODUÇÃO') + TEXT + heading('_Toc7', '2 TEORIA em prática');
    const { output } = await convertDocx(await makeDocx(body, { styles: STYLES }), opts, { measure });
    const pkg = await openDocx(output);
    const row = paragraphs(pkg.document).find((x) => textOf(x).startsWith('2TEORIA'))!;
    expect(textOf(row)).toBe('2TEORIA3');
    expect(Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'bookmarkStart')).some((b) => b.getAttributeNS(W_NS, 'name') === '_Toc99')).toBe(true);
  });

  it('does nothing without a measurer', async () => {
    const body = p('SUMÁRIO') + toc(ROWS) + heading('_Toc1', '1 INTRODUÇÃO') + heading('_Toc2', '2 TEORIA') + heading('_Toc3', 'REFERÊNCIAS');
    const { output, report } = await convertDocx(await makeDocx(body, { styles: STYLES }), opts);
    expect(report.has('toc-pages')).toBe(false);
    const pkg = await openDocx(output);
    expect(textOf(paragraphs(pkg.document).find((x) => textOf(x).includes('INTRODUÇÃO') && x.getElementsByTagNameNS(W_NS, 'instrText').length)!)).toMatch(/9$/);
  });
});
