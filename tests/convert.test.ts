import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { convertDocx } from '../src/core/convert';
import { W_NS } from '../src/core/xml';
import type { ConvertOptions } from '../src/core/types';
import { makeDocx, p, parseXml } from './helpers/make-docx';
import { makeTcc, withPng } from './helpers/fixtures';

const OPTS: ConvertOptions = { docType: 'tcc', font: 'Times New Roman', insertToc: false };
const textsOf = async (data: Uint8Array) => {
  const z = await JSZip.loadAsync(data);
  const out: string[] = [];
  for (const part of ['word/document.xml', 'word/footnotes.xml']) {
    const f = z.file(part);
    if (!f) continue;
    out.push(...Array.from(parseXml(await f.async('string')).getElementsByTagNameNS(W_NS, 't')).map((t) => t.textContent ?? ''));
  }
  return out.join('|');
};
const docXml = async (d: Uint8Array) => (await JSZip.loadAsync(d)).file('word/document.xml')!.async('string');

describe('convertDocx', () => {
  it('preserves every piece of text (anti-goal)', async () => {
    const input = await makeTcc();
    const { output } = await convertDocx(input, OPTS);
    expect(await textsOf(output)).toBe(await textsOf(input));
  });

  it('produces a corrected document and a report with fixed and attention items', async () => {
    const { output, report } = await convertDocx(await makeTcc(), OPTS);
    const xml = await docXml(output);
    expect(xml).toContain('w:pgMar');
    expect(xml).toContain('w:firstLine="709"');
    for (const c of ['page-layout', 'font', 'body-format', 'headings', 'quotes', 'references', 'footnotes', 'page-numbers']) expect(report.has(c)).toBe(true);
    expect(report.has('heading-heuristic')).toBe(true);
    expect(report.has('missing-resumo')).toBe(false);
    expect(report.has('missing-capa')).toBe(false);
  });

  it('the first body heading right after the inserted section break has no extra page break (no blank page)', async () => {
    const { output } = await convertDocx(await makeTcc(), OPTS);
    const doc = parseXml(await docXml(output));
    const h1 = Array.from(doc.getElementsByTagNameNS(W_NS, 'p')).find((x) => x.textContent === '1 Introdução')!;
    expect(h1.getElementsByTagNameNS(W_NS, 'pageBreakBefore').length).toBe(0);
    expect(h1.previousElementSibling!.getElementsByTagNameNS(W_NS, 'sectPr').length).toBe(1);
    // other h1-level titles keep their page break
    const refs = Array.from(doc.getElementsByTagNameNS(W_NS, 'p')).find((x) => x.textContent === 'REFERÊNCIAS')!;
    expect(refs.getElementsByTagNameNS(W_NS, 'pageBreakBefore').length).toBe(1);
  });
  it('is idempotent: converting the output again gives an identical document.xml', async () => {
    const first = await convertDocx(await makeTcc(), OPTS);
    const second = await convertDocx(first.output, OPTS);
    expect(await docXml(second.output)).toBe(await docXml(first.output));
    const third = await convertDocx(second.output, OPTS);
    expect(await docXml(third.output)).toBe(await docXml(second.output));
  });

  it('is idempotent with insertToc on and does not duplicate the toc', async () => {
    const o = { ...OPTS, insertToc: true };
    const first = await convertDocx(await makeTcc(), { ...o });
    // the fixture already has a "Sumário" title, so the toc is still reported as missing the field -> inserted once
    const second = await convertDocx(first.output, o);
    expect(await docXml(second.output)).toBe(await docXml(first.output));
    expect((await docXml(second.output)).match(/TOC \\o/g)?.length).toBe(1);
  });

  it('works on a document with no heading styles at all (Review Focus 1)', async () => {
    const { report, output } = await convertDocx(await makeTcc(), OPTS);
    expect(report.items.find((i) => i.code === 'heading-heuristic')!.kind).toBe('attention');
    const xml = await docXml(output);
    expect(xml).toContain('<w:caps/>');
  });

  it('handles empty, image-only and tracked-change documents (Review Focus 4)', async () => {
    await expect(convertDocx(await makeDocx(''), OPTS)).resolves.toBeDefined();
    await expect(convertDocx(await makeDocx('<w:p><w:r><w:drawing/></w:r></w:p>'), OPTS)).resolves.toBeDefined();
    const png = await withPng(await makeDocx(p('x')));
    const out = (await convertDocx(png, OPTS)).output;
    expect(new Uint8Array(await (await JSZip.loadAsync(out)).file('word/media/a.png')!.async('uint8array'))).toEqual(new Uint8Array([137, 80, 78, 71, 1, 2, 3]));
    const ins = '<w:p><w:ins w:id="1" w:author="a"><w:r><w:t>novo</w:t></w:r></w:ins></w:p>';
    const r = await convertDocx(await makeDocx(ins), OPTS);
    expect(await docXml(r.output)).toContain('<w:ins');
    expect(await textsOf(r.output)).toContain('novo');
  });

  it('propagates DocxError for invalid input', async () => {
    await expect(convertDocx(new TextEncoder().encode('%PDF-1.4'), OPTS)).rejects.toMatchObject({ code: 'not-docx' });
  });
});
