import type { DocxPackage } from '../docx-package';
import type { ParaInfo } from '../classify';
import { normalize } from '../classify';
import type { Report } from '../types';
import { W_NS, getAttr, wEl } from '../xml';
import { paginate } from '../layout/paginate';
import type { Measurer } from '../layout/measure';

export const TOC_ESTIMATED_HINT =
  'Os números de página do sumário foram calculados pelo Join Norms e podem diferir em uma página do que o Word mostrar. Para conferir, clique no sumário no Word e aperte F9 (ou responda Sim se o Word perguntar se deve atualizar os campos).';

const isW = (n: Node | null, name: string): boolean => !!n && n.nodeType === 1 && (n as Element).namespaceURI === W_NS && (n as Element).localName === name;

interface PageRef {
  bookmark: string;
  /** the run holding fldChar=separate */
  separate: Element | null;
  /** runs that sit between separate and end and hold text */
  results: Element[];
  /** w:fldSimple wrapper, when the field is the one-element form */
  simple: Element | null;
}

interface Field { instr: string; phase: 'code' | 'result'; separate: Element | null; results: Element[]; inToc: boolean }

/** Every PAGEREF that lives inside a TOC field, in document order. */
function findTocPageRefs(root: Element): PageRef[] {
  const out: PageRef[] = [];
  const stack: Field[] = [];
  const inToc = () => stack.some((f) => /^\s*TOC\b/.test(f.instr));
  const walk = (node: Element) => {
    for (const c of Array.from(node.children)) {
      if (isW(c, 'fldSimple')) {
        const m = /PAGEREF\s+("?)([^\s"]+)\1/.exec(getAttr(c, 'instr') ?? '');
        if (m && inToc()) out.push({ bookmark: m[2], separate: null, results: Array.from(c.getElementsByTagNameNS(W_NS, 'r')), simple: c });
        continue;
      }
      if (isW(c, 'r')) {
        const top = stack[stack.length - 1];
        for (const k of Array.from(c.children)) {
          if (isW(k, 'fldChar')) {
            const type = getAttr(k, 'fldCharType');
            if (type === 'begin') stack.push({ instr: '', phase: 'code', separate: null, results: [], inToc: false });
            else if (type === 'separate' && top) { top.phase = 'result'; top.separate = c; }
            else if (type === 'end') {
              const f = stack.pop();
              const m = f && /PAGEREF\s+("?)([^\s"]+)\1/.exec(f.instr);
              if (f && m && inToc()) out.push({ bookmark: m[2], separate: f.separate, results: f.results, simple: null });
            }
          } else if (isW(k, 'instrText') && top && top.phase === 'code') top.instr += k.textContent ?? '';
          else if (isW(k, 't') && top && top.phase === 'result' && !top.results.includes(c)) top.results.push(c);
        }
        continue;
      }
      walk(c);
    }
  };
  walk(root);
  return out;
}

function setResult(doc: XMLDocument, ref: PageRef, page: number): void {
  const text = String(page);
  const targets = ref.results.flatMap((r) => Array.from(r.getElementsByTagNameNS(W_NS, 't')));
  if (targets.length > 0) {
    targets[0].textContent = text;
    for (const t of targets.slice(1)) t.textContent = '';
    return;
  }
  if (!ref.separate?.parentNode) return;
  const r = wEl(doc, 'r');
  const rPr = Array.from(ref.separate.children).find((k) => isW(k, 'rPr'));
  if (rPr) r.appendChild(rPr.cloneNode(true));
  const t = wEl(doc, 't');
  t.textContent = text;
  r.appendChild(t);
  ref.separate.parentNode.insertBefore(r, ref.separate.nextSibling);
}

function addPageField(doc: XMLDocument, link: Element, bookmark: string, page: number): void {
  const runs = Array.from(link.children).filter((c) => isW(c, 'r'));
  const last = runs[runs.length - 1];
  const rPr = last ? Array.from(last.children).find((k) => isW(k, 'rPr')) : undefined;
  const mk = (inner: Element) => {
    const r = wEl(doc, 'r');
    if (rPr) r.appendChild(rPr.cloneNode(true));
    r.appendChild(inner);
    return r;
  };
  if (!last || !last.getElementsByTagNameNS(W_NS, 'tab').length) link.appendChild(mk(wEl(doc, 'tab')));
  const instr = wEl(doc, 'instrText');
  instr.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  instr.textContent = ` PAGEREF ${bookmark} \\h `;
  const t = wEl(doc, 't');
  t.textContent = String(page);
  link.appendChild(mk(wEl(doc, 'fldChar', { fldCharType: 'begin' })));
  link.appendChild(mk(instr));
  link.appendChild(mk(wEl(doc, 'fldChar', { fldCharType: 'separate' })));
  link.appendChild(mk(t));
  link.appendChild(mk(wEl(doc, 'fldChar', { fldCharType: 'end' })));
}

const stripNumber = (t: string) => normalize(t.replace(/^\s*\d+(\.\d+)*\.?\s*/, ''));

/** A TOC entry whose target bookmark vanished gets it back on the heading with the same title. */
function repairDeadLinks(pkg: DocxPackage, paras: ParaInfo[], marks: Map<string, Element>): void {
  const doc = pkg.document;
  const headings = paras.filter((x) => /^h[1-5]$/.test(x.role) || x.role === 'title-unnumbered');
  let nextId = Array.from(doc.getElementsByTagNameNS(W_NS, 'bookmarkStart')).reduce((m, b) => Math.max(m, Number(getAttr(b, 'id')) || 0), 0) + 1;
  for (const info of paras) {
    if (info.role !== 'toc') continue;
    const link = Array.from(info.el.children).find((c) => isW(c, 'hyperlink') && getAttr(c, 'anchor'));
    const name = link && getAttr(link, 'anchor');
    if (!link || !name || marks.has(name)) continue;
    const label = stripNumber(Array.from(link.getElementsByTagNameNS(W_NS, 't')).map((t) => t.textContent ?? '').join('').replace(/\d+$/, ''));
    if (label.length < 4) continue;
    const hits = headings.filter((h) => {
      const t = stripNumber(h.text);
      return t.length >= 4 && (t === label || t.startsWith(label) || label.startsWith(t));
    });
    if (hits.length !== 1) continue;
    const p = hits[0].el;
    const start = wEl(doc, 'bookmarkStart', { id: String(nextId), name });
    const end = wEl(doc, 'bookmarkEnd', { id: String(nextId++) });
    const pPr = Array.from(p.children).find((k) => isW(k, 'pPr'));
    p.insertBefore(start, pPr ? pPr.nextSibling : p.firstChild);
    p.appendChild(end);
    marks.set(name, start);
  }
}

const follows = (a: Node, b: Node) => (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;

/** Page the first body title starts on, read from the page breaks Word itself saved. */
function startPageFromMarkers(pkg: DocxPackage, start: Element): number | null {
  const markers = Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'lastRenderedPageBreak'));
  if (markers.length === 0) return null;
  const firstText = start.getElementsByTagNameNS(W_NS, 't')[0] ?? null;
  const before = markers.filter((m) => follows(m, start) || (start.contains(m) && (!firstText || follows(m, firstText))));
  const own = Array.from(start.getElementsByTagNameNS(W_NS, 'lastRenderedPageBreak'));
  // the title must open its page, otherwise we do not know where on the page it sits
  const first = own[0];
  const opensPage = !!first && (!firstText || follows(first, firstText));
  if (!opensPage) return null;
  return 1 + before.length;
}

function hasFloating(el: Element): boolean {
  return ['anchor', 'txbxContent', 'pict'].some((n) => el.getElementsByTagNameNS('*', n).length > 0);
}

/**
 * Writes estimated page numbers into the PAGEREF fields of an existing table of contents.
 * Returns true when it filled any.
 */
export function updateTocPages(pkg: DocxPackage, paras: ParaInfo[], measure: Measurer, report: Report): boolean {
  const body = pkg.document.getElementsByTagNameNS(W_NS, 'body')[0];
  const refs = findTocPageRefs(body);
  if (refs.length === 0) return false;

  const lastRefEl = (() => {
    let el: Element | null = null;
    for (const r of refs) {
      const n = r.simple ?? r.separate;
      if (n) el = n;
    }
    return el;
  })();
  const start = paras.find((x) => (x.role === 'h1' || x.role === 'title-unnumbered') && (!lastRefEl || follows(lastRefEl, x.el)))?.el
    ?? paras.find((x) => x.role === 'h1')?.el;
  if (!start) return false;

  let pages: Map<Element, number>;
  try {
    const startPage = startPageFromMarkers(pkg, start);
    if (startPage !== null) pages = paginate(pkg, measure, { bodyStart: start, startPage }).pages;
    else {
      // no saved page breaks to lean on: only trust a simulation of the whole file when nothing floats before the body
      const pre = paras.filter((x) => follows(x.el, start)).some((x) => hasFloating(x.el));
      if (pre) return false;
      pages = paginate(pkg, measure, {}).pages;
    }
  } catch {
    return false;
  }

  const marks = new Map<string, Element>();
  for (const b of Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'bookmarkStart'))) {
    const name = getAttr(b, 'name');
    if (name) marks.set(name, b);
  }
  repairDeadLinks(pkg, paras, marks);
  const pageOf = (bookmark: string): number | undefined => {
    let el: Node | null = marks.get(bookmark) ?? null;
    while (el && !isW(el, 'p')) el = el.parentNode;
    return el ? pages.get(el as Element) : undefined;
  };
  let filled = 0;
  for (const ref of refs) {
    const page = pageOf(ref.bookmark);
    if (page === undefined) continue;
    setResult(pkg.document, ref, page);
    filled++;
  }
  // entries whose page-number field was lost (a link and a tab, then nothing)
  for (const info of paras) {
    if (info.role !== 'toc') continue;
    const link = Array.from(info.el.children).find((c) => isW(c, 'hyperlink') && getAttr(c, 'anchor'));
    if (!link || info.el.getElementsByTagNameNS(W_NS, 'instrText').length > 0 || info.el.getElementsByTagNameNS(W_NS, 'fldSimple').length > 0) continue;
    const name = getAttr(link, 'anchor')!;
    const page = pageOf(name);
    if (page === undefined) continue;
    addPageField(pkg.document, link, name, page);
    filled++;
  }
  if (filled === 0) return false;
  report.fixed('toc-pages', 'Números de página do sumário preenchidos', filled);
  const hint = report.items.find((i) => i.code === 'toc-update');
  if (hint) hint.message = TOC_ESTIMATED_HINT;
  return true;
}
