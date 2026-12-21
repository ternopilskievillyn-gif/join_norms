import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { applyPageLayout, applyFonts, applyBodyParagraphs } from '../src/core/rules/layout';
import { Report, type ConvertOptions } from '../src/core/types';
import { W_NS, getAttr } from '../src/core/xml';
import { makeDocx, p, type Extras } from './helpers/make-docx';

const OPTS: ConvertOptions = { docType: 'tcc', font: 'Times New Roman', insertToc: false };
const B = '<w:b/>';

async function setup(body: string, extras?: Extras) {
  const pkg = await openDocx(await makeDocx(body, extras));
  const paras = classifyDocument(pkg);
  return { pkg, paras, report: new Report() };
}
const first = (root: Element | Document, tag: string) => root.getElementsByTagNameNS(W_NS, tag)[0] as Element | undefined;
const A = (el: Element | undefined, n: string) => (el ? getAttr(el, n) : null);

describe('applyPageLayout', () => {
  it('sets A4 and ABNT margins in every section', async () => {
    const sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840" w:orient="landscape"/><w:pgMar w:top="1" w:right="1" w:bottom="1" w:left="1" w:header="1" w:footer="1" w:gutter="5"/></w:sectPr>';
    const { pkg, paras, report } = await setup(`<w:p><w:pPr>${sect}</w:pPr></w:p>` + p('texto'));
    applyPageLayout(pkg, paras, OPTS, report);
    const sects = Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'sectPr'));
    expect(sects.length).toBe(2);
    for (const s of sects) {
      expect(A(first(s, 'pgSz'), 'w')).toBe('11906');
      expect(A(first(s, 'pgSz'), 'h')).toBe('16838');
      expect(A(first(s, 'pgSz'), 'orient')).toBeNull();
      const m = first(s, 'pgMar');
      expect([A(m, 'top'), A(m, 'left'), A(m, 'bottom'), A(m, 'right'), A(m, 'gutter')]).toEqual(['1701', '1701', '1134', '1134', '0']);
    }
    expect(report.has('page-layout')).toBe(true);
  });
  it('creates a final sectPr when none exists', async () => {
    const { pkg, paras, report } = await setup(p('x'), { sectPr: '' });
    applyPageLayout(pkg, paras, OPTS, report);
    expect(first(pkg.document.documentElement, 'sectPr')).toBeDefined();
  });
});

describe('applyFonts', () => {
  it('replaces theme fonts and color, sets 12pt, keeps bold/italic', async () => {
    const rPr = '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:b/><w:i/><w:color w:val="2F5496"/><w:sz w:val="40"/>';
    const { pkg, paras, report } = await setup(p('texto', '', rPr));
    applyFonts(pkg, paras, OPTS, report);
    const r = first(pkg.document, 'rPr')!;
    const f = first(r, 'rFonts')!;
    expect([A(f, 'ascii'), A(f, 'hAnsi'), A(f, 'cs'), A(f, 'eastAsia')]).toEqual(Array(4).fill('Times New Roman'));
    expect(A(f, 'asciiTheme')).toBeNull();
    expect(A(f, 'hAnsiTheme')).toBeNull();
    expect(first(r, 'color')).toBeUndefined();
    expect(A(first(r, 'sz'), 'val')).toBe('24');
    expect(first(r, 'b')).toBeDefined();
    expect(first(r, 'i')).toBeDefined();
    expect(report.has('font')).toBe(true);
  });
  it('uses Arial when chosen and adds an rPr to runs without one', async () => {
    const { pkg, paras, report } = await setup(p('texto'));
    applyFonts(pkg, paras, { ...OPTS, font: 'Arial' }, report);
    const run = first(pkg.document, 'r')!;
    expect(run.firstElementChild!.localName).toBe('rPr');
    expect(A(first(run, 'rFonts'), 'ascii')).toBe('Arial');
  });
  it('quote, caption and source runs are 10pt; footnotes are 10pt', async () => {
    const long = 'a'.repeat(260);
    const fn = `<w:footnote w:id="1">${p('nota')}</w:footnote>`;
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + p(long, '<w:ind w:left="2268"/>') + p('Figura 1 – X') + p('Fonte: Y.') + p('corpo'), { footnotes: fn });
    applyFonts(pkg, paras, OPTS, report);
    const szOf = (text: string) => A(first(paras.find((x) => x.text === text)!.el, 'sz'), 'val');
    expect(szOf(long)).toBe('20');
    expect(szOf('Figura 1 – X')).toBe('20');
    expect(szOf('Fonte: Y.')).toBe('20');
    expect(szOf('corpo')).toBe('24');
    expect(A(first(pkg.footnotes!, 'sz'), 'val')).toBe('20');
  });
  it('sets defaults in styles.xml (docDefaults and Normal)', async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
    const { pkg, paras, report } = await setup(p('x'), { styles });
    applyFonts(pkg, paras, OPTS, report);
    const dd = first(pkg.styles!, 'rPrDefault')!;
    expect(A(first(dd, 'rFonts'), 'ascii')).toBe('Times New Roman');
    expect(A(first(dd, 'sz'), 'val')).toBe('24');
    const normal = first(pkg.styles!, 'style')!;
    expect(A(first(normal, 'sz'), 'val')).toBe('24');
  });
});

describe('applyBodyParagraphs', () => {
  it('body gets 1.5 spacing, justified, 1.25cm first line', async () => {
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + p('corpo', '<w:ind w:left="500" w:hanging="200"/><w:jc w:val="left"/>'));
    applyBodyParagraphs(pkg, paras, OPTS, report);
    const ppr = first(paras.find((x) => x.text === 'corpo')!.el, 'pPr')!;
    const sp = first(ppr, 'spacing');
    expect([A(sp, 'line'), A(sp, 'lineRule'), A(sp, 'before'), A(sp, 'after')]).toEqual(['360', 'auto', '0', '0']);
    expect(A(first(ppr, 'jc'), 'val')).toBe('both');
    const ind = first(ppr, 'ind')!;
    expect(A(ind, 'firstLine')).toBe('709');
    expect(A(ind, 'left')).toBeNull();
    expect(A(ind, 'hanging')).toBeNull();
    expect(report.has('body-format')).toBe(true);
  });
  it('list items keep their indent and alignment (Review Focus 3)', async () => {
    const ppr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/><w:jc w:val="left"/>';
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + p('item', ppr));
    applyBodyParagraphs(pkg, paras, OPTS, report);
    const el = paras.find((x) => x.text === 'item')!.el;
    expect(A(first(el, 'ind'), 'left')).toBe('720');
    expect(A(first(el, 'jc'), 'val')).toBe('left');
    expect(A(first(el, 'spacing'), 'line')).toBe('360');
  });
  it('table cells: single spacing, first line explicitly 0 (a style may indent), centered stays centered', async () => {
    const tbl = `<w:tbl><w:tr><w:tc>${p('célula', '<w:ind w:firstLine="709"/><w:jc w:val="center"/>')}</w:tc></w:tr></w:tbl>`;
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + tbl);
    applyBodyParagraphs(pkg, paras, OPTS, report);
    const el = paras.find((x) => x.text === 'célula')!.el;
    expect(A(first(el, 'spacing'), 'line')).toBe('240');
    expect(A(first(el, 'ind'), 'firstLine')).toBe('0');
    expect(A(first(el, 'jc'), 'val')).toBe('center');
  });
  it('table cells without any indent get an explicit first line 0, so a style indent does not apply', async () => {
    const tbl = `<w:tbl><w:tr><w:tc>${p('célula')}</w:tc></w:tr></w:tbl>`;
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + tbl);
    applyBodyParagraphs(pkg, paras, OPTS, report);
    expect(A(first(paras.find((x) => x.text === 'célula')!.el, 'ind'), 'firstLine')).toBe('0');
  });
  it('table cells keep the spacing before/after the author set', async () => {
    const tbl = `<w:tbl><w:tr><w:tc>${p('célula', '<w:spacing w:before="120" w:after="120"/>')}</w:tc></w:tr></w:tbl>`;
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + tbl);
    applyBodyParagraphs(pkg, paras, OPTS, report);
    const sp = first(paras.find((x) => x.text === 'célula')!.el, 'spacing');
    expect(A(sp, 'before')).toBe('120');
    expect(A(sp, 'after')).toBe('120');
    expect(A(sp, 'line')).toBe('240');
  });
  it('table cells are never justified (narrow columns get wide gaps): left unless centered or right', async () => {
    const cell = (t: string, jc = '') => `<w:tc>${p(t, jc)}</w:tc>`;
    const tbl = `<w:tbl><w:tr>${cell('a')}${cell('b', '<w:jc w:val="both"/>')}${cell('c', '<w:jc w:val="right"/>')}</w:tr></w:tbl>`;
    const { pkg, paras, report } = await setup(p('1 INTRODUÇÃO', '', B) + tbl);
    applyBodyParagraphs(pkg, paras, OPTS, report);
    const jc = (t: string) => A(first(paras.find((x) => x.text === t)!.el, 'jc'), 'val');
    expect([jc('a'), jc('b'), jc('c')]).toEqual(['left', 'left', 'right']);
  });
  it('cover paragraphs are not touched', async () => {
    const { pkg, paras, report } = await setup(p('UNIVERSIDADE', '<w:jc w:val="center"/>') + p('1 INTRODUÇÃO', '', B));
    applyBodyParagraphs(pkg, paras, OPTS, report);
    const el = paras[0].el;
    expect(A(first(el, 'jc'), 'val')).toBe('center');
    expect(first(el, 'spacing')).toBeUndefined();
  });
});
