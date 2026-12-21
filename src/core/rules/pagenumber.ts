import { W_NS, wEl, setProp, getPPr } from '../xml';
import { registerPart } from '../parts';
import type { Rule } from './layout';

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const HEADER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';

const partPath = (target: string) => (target.startsWith('/') ? target.slice(1) : `word/${target}`);

function isAfter(ref: Node, other: Node): boolean {
  return (ref.compareDocumentPosition(other) & (Node.DOCUMENT_POSITION_FOLLOWING | Node.DOCUMENT_POSITION_CONTAINED_BY)) !== 0;
}

function headerXml(font: string): string {
  const rPr = `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:eastAsia="${font}"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p><w:pPr><w:jc w:val="right"/></w:pPr>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rPr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rPr}<w:t>1</w:t></w:r><w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r></w:p></w:hdr>`;
}

export const applyPageNumbers: Rule = async (pkg, paras, opts, report) => {
  const doc = pkg.document;
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  const rels = Array.from(pkg.documentRels.getElementsByTagNameNS(REL_NS, 'Relationship'));
  const sectPrs = () => Array.from(doc.getElementsByTagNameNS(W_NS, 'sectPr'));

  // 1. remove existing header/footer references and their parts
  let hadText = false;
  const removedTargets = new Set<string>();
  for (const s of sectPrs()) {
    for (const ref of Array.from(s.children).filter((c) => c.localName === 'headerReference' || c.localName === 'footerReference')) {
      const rid = ref.getAttributeNS(R_NS, 'id');
      const rel = rels.find((r) => r.getAttribute('Id') === rid);
      if (rel) removedTargets.add(rel.getAttribute('Target')!);
      s.removeChild(ref);
    }
    setProp(s, 'titlePg', null);
    // continuous numbering: a restart would make the table of contents disagree with the header
    for (const n of Array.from(s.children).filter((c) => c.localName === 'pgNumType')) {
      n.removeAttributeNS(W_NS, 'start');
      if (n.attributes.length === 0) s.removeChild(n);
    }
  }
  for (const target of removedTargets) {
    const path = partPath(target);
    const file = pkg.zip.file(path);
    if (file) {
      const xml = new DOMParser().parseFromString(await file.async('string'), 'application/xml');
      const texts = Array.from(xml.getElementsByTagNameNS(W_NS, 't')).map((t) => t.textContent ?? '');
      if (texts.some((t) => /[^\d\s]/.test(t))) hadText = true;
    }
    pkg.zip.remove(path);
    pkg.zip.remove(path.replace(/([^/]+)$/, '_rels/$1.rels'));
    rels.filter((r) => r.getAttribute('Target') === target).forEach((r) => r.parentNode!.removeChild(r));
    Array.from(pkg.contentTypes.getElementsByTagNameNS(CT_NS, 'Override'))
      .filter((o) => o.getAttribute('PartName') === `/${path}`)
      .forEach((o) => o.parentNode!.removeChild(o));
  }
  if (hadText) report.attention('header-replaced', 'O cabeçalho ou rodapé existente foi substituído pela numeração de páginas ABNT');

  // 2. find body start and split the section there if needed
  const start = paras.find((x) => x.role === 'h1')?.el ?? null;
  if (start) {
    let top: Element = start;
    while (top.parentNode && top.parentNode !== body) top = top.parentNode as Element;
    const prev = top.previousElementSibling;
    const prevEndsSection = prev?.localName === 'p' && prev.getElementsByTagNameNS(W_NS, 'sectPr').length > 0;
    if (prev && !prevEndsSection) {
      let ending: Element | null = null;
      for (let n: Element | null = top; n; n = n.nextElementSibling) {
        if (n.localName === 'sectPr') { ending = n; break; }
        if (n.localName === 'p') { const s = n.getElementsByTagNameNS(W_NS, 'sectPr')[0]; if (s) { ending = s; break; } }
      }
      if (ending) {
        const clone = ending.cloneNode(true) as Element;
        setProp(clone, 'type', null);
        const br = wEl(doc, 'p');
        const ppr = wEl(doc, 'pPr');
        ppr.appendChild(clone);
        br.appendChild(ppr);
        body.insertBefore(br, top);
        setProp(ending, 'type', { val: 'nextPage' });
      }
    }
    // the section break already starts a new page; an extra page break would leave a blank page
    const before = top.previousElementSibling;
    if (before?.localName === 'p' && before.getElementsByTagNameNS(W_NS, 'sectPr').length > 0) {
      setProp(getPPr(start), 'pageBreakBefore', null);
    }
  } else {
    report.attention('no-body-start', 'Não encontrei o início do texto (primeiro título numerado); a numeração começa na primeira página');
  }

  // 3. add our header part
  let n = 1;
  while (pkg.zip.file(`word/header${n}.xml`)) n++;
  const name = `header${n}.xml`;
  pkg.zip.file(`word/${name}`, headerXml(opts.font));
  const rid = registerPart(pkg, name, 'header', HEADER_CT);

  // 4. reference it from every section at or after the body start
  const all = sectPrs();
  const from = start ? all.findIndex((s) => isAfter(start, s)) : 0;
  all.forEach((s, i) => {
    if (i < Math.max(from, 0)) return;
    const ref = wEl(doc, 'headerReference', { type: 'default' });
    ref.setAttributeNS(R_NS, 'r:id', rid);
    s.insertBefore(ref, s.firstChild);
  });
  report.fixed('page-numbers', 'Numeração de páginas no canto superior direito, a partir da primeira página de texto');
};
