import { describe, it, expect } from 'vitest';
import { openDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { convertDocx } from '../src/core/convert';
import { W_NS, getAttr, textOf } from '../src/core/xml';
import { makeDocx, p, parseXml } from './helpers/make-docx';
import JSZip from 'jszip';

const B = '<w:b/>';
const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:color w:val="333333"/>';
const style = (id: string, name: string) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/></w:style>`;
const box = (inner: string) => `<w:p><w:r><w:pict><w:txbxContent>${inner}</w:txbxContent></w:pict></w:r></w:p>`;

// Cover made of a text box and a paragraph misusing the "toc 1" style, then a table of contents page and the body.
const cover =
  box(p('FARMÁCIA', '<w:jc w:val="center"/>', ARIAL) + p('1 NÃO É TÍTULO', '', B + ARIAL)) +
  p('ANHANGUERA (UNOPAR)', '<w:pStyle w:val="T1"/>', ARIAL);
const rest =
  p('SUMÁRIO') +
  p('1 INTRODUÇÃO ..... 3', '<w:pStyle w:val="T1"/>', ARIAL) +
  p('1 INTRODUÇÃO', '', B) +
  p('Texto do corpo.');

const build = () => makeDocx(cover + rest, { styles: style('T1', 'toc 1') });

describe('text boxes and the cover (the cover must stay as the author made it)', () => {
  it('classifies text-box paragraphs as cover, never as headings, and outer text ignores the box', async () => {
    const paras = classifyDocument(await openDocx(await build()));
    expect(paras.find((x) => x.text === '1 NÃO É TÍTULO')!.role).toBe('cover');
    expect(paras.find((x) => x.text === 'FARMÁCIA')!.role).toBe('cover');
    expect(paras.filter((x) => x.role === 'h1').map((x) => x.text)).toEqual(['1 INTRODUÇÃO']);
    const outer = paras.find((x) => x.el.getElementsByTagNameNS(W_NS, 'txbxContent').length > 0)!;
    expect(outer.text).toBe('');
    expect(outer.role).toBe('figure');
  });

  it('treats toc-styled paragraphs before the first title as cover, but keeps real toc entries as toc', async () => {
    const paras = classifyDocument(await openDocx(await build()));
    expect(paras.find((x) => x.text === 'ANHANGUERA (UNOPAR)')!.role).toBe('cover');
    expect(paras.find((x) => x.text === '1 INTRODUÇÃO ..... 3')!.role).toBe('toc');
  });

  it('textOf ignores text inside a nested text box', async () => {
    const pkg = await openDocx(await build());
    const outer = Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'p')).find((e) => e.getElementsByTagNameNS(W_NS, 'txbxContent').length > 0)!;
    expect(textOf(outer)).toBe('');
  });

  it('convert leaves text boxes, cover paragraphs and toc entries untouched', async () => {
    const { output } = await convertDocx(await build(), { docType: 'relatorio', font: 'Times New Roman', insertToc: false });
    const doc = parseXml(await (await JSZip.loadAsync(output)).file('word/document.xml')!.async('string'));
    const find = (t: string) => Array.from(doc.getElementsByTagNameNS(W_NS, 'p')).find((e) => textOf(e) === t)!;
    for (const t of ['FARMÁCIA', '1 NÃO É TÍTULO', 'ANHANGUERA (UNOPAR)', '1 INTRODUÇÃO ..... 3']) {
      const para = find(t);
      expect(para.getElementsByTagNameNS(W_NS, 'spacing').length, `${t}: spacing`).toBe(0);
      expect(para.getElementsByTagNameNS(W_NS, 'ind').length, `${t}: ind`).toBe(0);
      const run = para.getElementsByTagNameNS(W_NS, 'r')[0];
      expect(getAttr(run.getElementsByTagNameNS(W_NS, 'rFonts')[0], 'ascii'), `${t}: font`).toBe('Arial');
      expect(getAttr(run.getElementsByTagNameNS(W_NS, 'sz')[0], 'val'), `${t}: size`).toBe('20');
      expect(getAttr(run.getElementsByTagNameNS(W_NS, 'color')[0], 'val'), `${t}: color`).toBe('333333');
    }
    expect(getAttr(find('FARMÁCIA').getElementsByTagNameNS(W_NS, 'jc')[0], 'val')).toBe('center');
    // the body is still converted
    const body = find('Texto do corpo.');
    expect(getAttr(body.getElementsByTagNameNS(W_NS, 'rFonts')[0], 'ascii')).toBe('Times New Roman');
  });
});

describe('cover keeps the look it inherits from document defaults', () => {
  it('freezes inherited font and size on cover and toc runs before the defaults change', async () => {
    const styles =
      '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Capa"><w:name w:val="Capa"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style>';
    const docx = await makeDocx(
      p('UNIVERSIDADE', '<w:pStyle w:val="Capa"/>') + p('Plain cover line') + p('RESUMO') + p('1 INTRODUÇÃO', '', B) + p('Texto.'),
      { styles },
    );
    const { output } = await convertDocx(docx, { docType: 'relatorio', font: 'Times New Roman', insertToc: false });
    const doc = parseXml(await (await JSZip.loadAsync(output)).file('word/document.xml')!.async('string'));
    const run = (t: string) => Array.from(doc.getElementsByTagNameNS(W_NS, 'p')).find((e) => textOf(e) === t)!.getElementsByTagNameNS(W_NS, 'r')[0];
    const uni = run('UNIVERSIDADE');
    expect(getAttr(uni.getElementsByTagNameNS(W_NS, 'rFonts')[0], 'ascii')).toBe('Arial');
    expect(getAttr(uni.getElementsByTagNameNS(W_NS, 'sz')[0], 'val')).toBe('28'); // from its paragraph style
    const plain = run('Plain cover line');
    expect(getAttr(plain.getElementsByTagNameNS(W_NS, 'rFonts')[0], 'ascii')).toBe('Arial');
    expect(getAttr(plain.getElementsByTagNameNS(W_NS, 'sz')[0], 'val')).toBe('22'); // from docDefaults
  });
});

describe('report about text boxes', () => {
  it('tells the user the cover was kept as is and the preview may show it stacked', async () => {
    const { report } = await convertDocx(await build(), { docType: 'relatorio', font: 'Times New Roman', insertToc: false });
    const item = report.items.find((i) => i.code === 'textbox-kept');
    expect(item?.kind).toBe('attention');
    expect(item?.message).toMatch(/caixas de texto/);
    expect(item?.message).toMatch(/Word/);
  });
  it('stays silent when there are no text boxes', async () => {
    const { report } = await convertDocx(await makeDocx(p('RESUMO') + p('1 INTRODUÇÃO', '', B) + p('Texto.')), { docType: 'relatorio', font: 'Times New Roman', insertToc: false });
    expect(report.has('textbox-kept')).toBe(false);
  });
});
