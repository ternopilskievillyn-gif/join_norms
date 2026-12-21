import { describe, it, expect } from 'vitest';
import { openDocx, saveDocx } from '../src/core/docx-package';
import { classifyDocument } from '../src/core/classify';
import { applyPageNumbers } from '../src/core/rules/pagenumber';
import { Report, type ConvertOptions } from '../src/core/types';
import { W_NS, getAttr } from '../src/core/xml';
import { makeDocx, p, parseXml, type Extras } from './helpers/make-docx';

const OPTS: ConvertOptions = { docType: 'tcc', font: 'Times New Roman', insertToc: false };
const B = '<w:b/>';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function apply(pkgOrBytes: Uint8Array, report = new Report()) {
  const pkg = await openDocx(pkgOrBytes);
  await applyPageNumbers(pkg, classifyDocument(pkg), OPTS, report);
  return { pkg, report };
}
const sects = (pkg: Awaited<ReturnType<typeof openDocx>>) => Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'sectPr'));
const headerParts = (pkg: Awaited<ReturnType<typeof openDocx>>) => Object.keys(pkg.zip.files).filter((n) => /^word\/header\d+\.xml$/.test(n));
const hasRef = (s: Element) => s.getElementsByTagNameNS(W_NS, 'headerReference').length > 0;

describe('applyPageNumbers', () => {
  it('cover + body: page number only from the first body section', async () => {
    const { pkg, report } = await apply(await makeDocx(p('UNIVERSIDADE') + p('Autor') + p('1 INTRODUÇÃO', '', B) + p('texto')));
    const s = sects(pkg);
    expect(s.length).toBe(2);
    expect(hasRef(s[0])).toBe(false);
    expect(hasRef(s[1])).toBe(true);
    const parts = headerParts(pkg);
    expect(parts.length).toBe(1);
    const hdr = parseXml(await pkg.zip.file(parts[0])!.async('string'));
    expect(hdr.getElementsByTagNameNS(W_NS, 'instrText')[0].textContent).toContain('PAGE');
    expect(getAttr(hdr.getElementsByTagNameNS(W_NS, 'jc')[0], 'val')).toBe('right');
    expect(getAttr(hdr.getElementsByTagNameNS(W_NS, 'sz')[0], 'val')).toBe('20');
    const ref = s[1].getElementsByTagNameNS(W_NS, 'headerReference')[0];
    const rid = ref.getAttributeNS(R_NS, 'id');
    const rel = Array.from(pkg.documentRels.getElementsByTagName('Relationship')).find((r) => r.getAttribute('Id') === rid)!;
    expect(rel.getAttribute('Target')).toBe(parts[0].replace('word/', ''));
    expect(pkg.contentTypes.documentElement.innerHTML ?? new XMLSerializer().serializeToString(pkg.contentTypes)).toContain(`/${parts[0]}`);
    expect(report.has('page-numbers')).toBe(true);
    expect(report.has('no-body-start')).toBe(false);
  });
  it('body starting at the very first paragraph needs no extra section', async () => {
    const { pkg } = await apply(await makeDocx(p('1 INTRODUÇÃO', '', B) + p('texto')));
    expect(sects(pkg).length).toBe(1);
    expect(hasRef(sects(pkg)[0])).toBe(true);
  });
  it('without a body start, numbers from page 1 and warns', async () => {
    const { pkg, report } = await apply(await makeDocx(p('só texto')));
    expect(sects(pkg).every(hasRef)).toBe(true);
    expect(report.has('no-body-start')).toBe(true);
  });
  it('is idempotent: second run keeps the same sections and header parts (Review Focus 2)', async () => {
    const first = await apply(await makeDocx(p('capa') + p('1 INTRODUÇÃO', '', B) + p('texto')));
    const out = await saveDocx(first.pkg);
    const second = await apply(out);
    expect(sects(second.pkg).length).toBe(2);
    expect(headerParts(second.pkg).length).toBe(1);
    expect(second.report.has('header-replaced')).toBe(false);
    const out2 = await saveDocx(second.pkg);
    const third = await apply(out2);
    expect(sects(third.pkg).length).toBe(2);
    expect(headerParts(third.pkg).length).toBe(1);
  });
  it('removes existing header/footer with text and warns', async () => {
    const sect = '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
    const extras: Extras = { footers: { 'footer1.xml': p('Meu rodapé') }, sectPr: sect };
    const { pkg, report } = await apply(await makeDocx(p('1 INTRODUÇÃO', '', B), extras));
    expect(report.has('header-replaced')).toBe(true);
    expect(Object.keys(pkg.zip.files).some((n) => /footer1\.xml$/.test(n))).toBe(false);
    expect(sects(pkg)[0].getElementsByTagNameNS(W_NS, 'footerReference').length).toBe(0);
  });
});

describe('continuous numbering', () => {
  it('removes page-number restarts so the table of contents and the header agree', async () => {
    const restart = (n: number) => `<w:sectPr><w:pgNumType w:start="${n}"/></w:sectPr>`;
    const body =
      p('UNIVERSIDADE') + `<w:p><w:pPr>${restart(0)}</w:pPr></w:p>` +
      p('1 INTRODUÇÃO', '', B) + p('texto') + `<w:p><w:pPr>${restart(3)}</w:pPr></w:p>` +
      p('2 DESENVOLVIMENTO', '', B) + p('mais texto');
    const { pkg } = await apply(await makeDocx(body, { sectPr: restart(1) }));
    for (const s of sects(pkg)) expect(s.getElementsByTagNameNS(W_NS, 'pgNumType')[0]?.getAttributeNS(W_NS, 'start') ?? null).toBeNull();
  });
  it('keeps the number format (e.g. roman numerals) when only the restart goes away', async () => {
    const s = '<w:sectPr><w:pgNumType w:fmt="lowerRoman" w:start="1"/></w:sectPr>';
    const { pkg } = await apply(await makeDocx(p('UNIVERSIDADE') + p('1 INTRODUÇÃO', '', B) + p('texto'), { sectPr: s }));
    const n = sects(pkg).flatMap((x) => Array.from(x.getElementsByTagNameNS(W_NS, 'pgNumType')))[0];
    expect(getAttr(n, 'fmt')).toBe('lowerRoman');
    expect(getAttr(n, 'start')).toBeNull();
  });
});
