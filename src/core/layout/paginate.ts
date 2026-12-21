import type { DocxPackage } from '../docx-package';
import { W_NS } from '../xml';
import { lineFactor, type FontSpec, type Measurer } from './measure';

/**
 * Estimates on which page each paragraph lands, the way Word would paginate it.
 * It is an estimate: text is wrapped with real font metrics and blocks are stacked with Word's own rules
 * (line pitch, spacing, widow/orphan control, keep-with-next, page and section breaks, table rows),
 * but anything exotic (wrapped floating objects, exact hyphenation, ...) is not modelled.
 */

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const EPS = 0.25; // pt of tolerance when deciding whether a line still fits

/* ---------- small XML helpers ---------- */

const kids = (el: Element, tag?: string): Element[] =>
  Array.from(el.children).filter((c) => c.namespaceURI === W_NS && (!tag || c.localName === tag));
const kid = (el: Element | null | undefined, tag: string): Element | undefined => (el ? kids(el, tag)[0] : undefined);
const attr = (el: Element | undefined, name: string): string | null => (el ? el.getAttributeNS(W_NS, name) : null);
const int = (v: string | null | undefined): number | undefined => (v == null || v === '' || Number.isNaN(parseInt(v, 10)) ? undefined : parseInt(v, 10));
const flag = (el: Element | undefined): boolean | undefined => {
  if (!el) return undefined;
  const v = attr(el, 'val');
  return !(v === '0' || v === 'false' || v === 'off');
};

/* ---------- property resolution (styles) ---------- */

interface PProps {
  before: number; after: number; line: number; lineRule: string;
  left: number; right: number; firstLine: number; hanging: number;
  keepNext: boolean; keepLines: boolean; pageBreakBefore: boolean; widow: boolean;
}
interface RProps { family: string; size: number; bold: boolean; italic: boolean; caps: boolean; vanish: boolean }

const newP = (): PProps => ({
  before: 0, after: 0, line: 240, lineRule: 'auto', left: 0, right: 0, firstLine: 0, hanging: 0,
  keepNext: false, keepLines: false, pageBreakBefore: false, widow: true,
});
const newR = (): RProps => ({ family: 'Times New Roman', size: 10, bold: false, italic: false, caps: false, vanish: false });

function applyPPr(P: PProps, pPr: Element | undefined): void {
  if (!pPr) return;
  const sp = kid(pPr, 'spacing');
  if (sp) {
    P.before = int(attr(sp, 'before')) ?? P.before;
    P.after = int(attr(sp, 'after')) ?? P.after;
    P.line = int(attr(sp, 'line')) ?? P.line;
    P.lineRule = attr(sp, 'lineRule') ?? P.lineRule;
  }
  const ind = kid(pPr, 'ind');
  if (ind) {
    P.left = int(attr(ind, 'left') ?? attr(ind, 'start')) ?? P.left;
    P.right = int(attr(ind, 'right') ?? attr(ind, 'end')) ?? P.right;
    const fl = int(attr(ind, 'firstLine'));
    const hg = int(attr(ind, 'hanging'));
    if (fl !== undefined) { P.firstLine = fl; P.hanging = 0; }
    if (hg !== undefined) { P.hanging = hg; P.firstLine = 0; }
  }
  P.keepNext = flag(kid(pPr, 'keepNext')) ?? P.keepNext;
  P.keepLines = flag(kid(pPr, 'keepLines')) ?? P.keepLines;
  P.pageBreakBefore = flag(kid(pPr, 'pageBreakBefore')) ?? P.pageBreakBefore;
  P.widow = flag(kid(pPr, 'widowControl')) ?? P.widow;
}

function applyRPr(R: RProps, rPr: Element | undefined): void {
  if (!rPr) return;
  const f = kid(rPr, 'rFonts');
  R.family = attr(f, 'ascii') ?? attr(f, 'hAnsi') ?? R.family;
  const sz = int(attr(kid(rPr, 'sz'), 'val'));
  if (sz !== undefined) R.size = sz / 2;
  R.bold = flag(kid(rPr, 'b')) ?? R.bold;
  R.italic = flag(kid(rPr, 'i')) ?? R.italic;
  R.caps = flag(kid(rPr, 'caps')) ?? R.caps;
  R.vanish = flag(kid(rPr, 'vanish')) ?? R.vanish;
}

class Resolver {
  private byId = new Map<string, Element>();
  private defaultPara?: Element;
  private ddP?: Element;
  private ddR?: Element;

  constructor(pkg: DocxPackage) {
    const root = pkg.styles?.documentElement;
    if (!root) return;
    for (const s of kids(root, 'style')) {
      const id = attr(s, 'styleId');
      if (id) this.byId.set(id, s);
      if (attr(s, 'type') === 'paragraph' && attr(s, 'default') === '1') this.defaultPara = s;
    }
    const dd = kid(root, 'docDefaults');
    this.ddP = kid(kid(dd, 'pPrDefault'), 'pPr');
    this.ddR = kid(kid(dd, 'rPrDefault'), 'rPr');
  }

  /** Style and its ancestors, base first. */
  private chain(style: Element | undefined): Element[] {
    const out: Element[] = [];
    for (let s = style; s && !out.includes(s) && out.length < 20; ) {
      out.unshift(s);
      const base = attr(kid(s, 'basedOn'), 'val');
      s = base ? this.byId.get(base) : undefined;
    }
    return out;
  }

  private paraChain(p: Element): Element[] {
    const id = attr(kid(kid(p, 'pPr'), 'pStyle'), 'val');
    return this.chain((id ? this.byId.get(id) : undefined) ?? this.defaultPara);
  }

  pProps(p: Element): PProps {
    const P = newP();
    applyPPr(P, this.ddP);
    for (const s of this.paraChain(p)) applyPPr(P, kid(s, 'pPr'));
    applyPPr(P, kid(p, 'pPr'));
    return P;
  }

  /** Character properties the paragraph itself provides to its runs. */
  rBase(p: Element): RProps {
    const R = newR();
    applyRPr(R, this.ddR);
    for (const s of this.paraChain(p)) applyRPr(R, kid(s, 'rPr'));
    return R;
  }

  rProps(run: Element, base: RProps): RProps {
    const R = { ...base };
    const rPr = kid(run, 'rPr');
    const rs = attr(kid(rPr, 'rStyle'), 'val');
    if (rs) for (const s of this.chain(this.byId.get(rs))) applyRPr(R, kid(s, 'rPr'));
    applyRPr(R, rPr);
    return R;
  }

  /** Paragraph-mark properties (what an empty paragraph is measured with). */
  markProps(p: Element): RProps {
    const R = this.rBase(p);
    applyRPr(R, kid(kid(p, 'pPr'), 'rPr'));
    return R;
  }
}

/* ---------- paragraph layout ---------- */

type Tok =
  | { k: 'text'; text: string; f: FontSpec }
  | { k: 'tab' }
  | { k: 'br' }
  | { k: 'pb' }
  | { k: 'img'; w: number; h: number }
  | { k: 'fn'; id: string };

function inlineImage(root: Element): { w: number; h: number } | null {
  const inline = root.getElementsByTagNameNS(WP_NS, 'inline')[0];
  const ext = inline?.getElementsByTagNameNS(WP_NS, 'extent')[0];
  if (!ext) return null;
  const cx = parseInt(ext.getAttribute('cx') ?? '0', 10);
  const cy = parseInt(ext.getAttribute('cy') ?? '0', 10);
  return cx > 0 && cy > 0 ? { w: cx / 12700, h: cy / 12700 } : null;
}

function tokens(p: Element, res: Resolver): Tok[] {
  const out: Tok[] = [];
  const base = res.rBase(p);

  const run = (r: Element): void => {
    const R = res.rProps(r, base);
    if (R.vanish) return;
    const f: FontSpec = { family: R.family, size: R.size, bold: R.bold, italic: R.italic };
    for (const c of Array.from(r.children)) {
      if (c.namespaceURI === MC_NS && c.localName === 'AlternateContent') {
        const choice = Array.from(c.children).find((x) => x.localName === 'Choice');
        const img = choice ? inlineImage(choice) : null;
        if (img) out.push({ k: 'img', ...img });
        continue;
      }
      if (c.namespaceURI !== W_NS) continue;
      switch (c.localName) {
        case 't': out.push({ k: 'text', text: R.caps ? (c.textContent ?? '').toUpperCase() : c.textContent ?? '', f }); break;
        case 'noBreakHyphen': out.push({ k: 'text', text: '-', f }); break;
        case 'tab': out.push({ k: 'tab' }); break;
        case 'cr': out.push({ k: 'br' }); break;
        case 'br': out.push(attr(c, 'type') === 'page' ? { k: 'pb' } : { k: 'br' }); break;
        case 'drawing': { const img = inlineImage(c); if (img) out.push({ k: 'img', ...img }); break; }
        case 'footnoteReference': { const id = attr(c, 'id'); if (id) out.push({ k: 'fn', id }); break; }
        default:
      }
    }
  };

  const walk = (node: Element): void => {
    for (const c of Array.from(node.children)) {
      if (c.namespaceURI !== W_NS) continue;
      switch (c.localName) {
        case 'pPr': case 'del': case 'moveFrom': case 'sdtPr': case 'bookmarkStart': case 'bookmarkEnd': break;
        case 'r': run(c); break;
        default: walk(c); // hyperlink, ins, smartTag, sdtContent, fldSimple...
      }
    }
  };
  walk(p);
  return out;
}

export interface Laid {
  lines: number;
  /** Height of one line, pt. */
  lh: number;
  /** Room the last line on a page really needs: the extra leading of 1.5 spacing may hang below the text area. */
  fitH: number;
  /** Spacing before and after, pt. */
  before: number;
  after: number;
  keepNext: boolean;
  keepLines: boolean;
  pageBreakBefore: boolean;
  widow: boolean;
  /** Line indexes that start a new page because of a page break inside the paragraph. */
  breakBefore: Set<number>;
  /** Footnote ids by the line their reference lands on. */
  fn: Map<number, string[]>;
}

interface Item { w: number; sp: number; br?: boolean; pb?: boolean; fn?: string; h?: number }

function layoutParagraph(p: Element, widthPt: number, res: Resolver, measure: Measurer): Laid {
  const P = res.pProps(p);
  const toks = tokens(p, res);
  const avail = Math.max(widthPt - (P.left + P.right) / 20, 10);
  const first = avail - P.firstLine / 20 + P.hanging / 20;

  // words
  const items: Item[] = [];
  let word = 0;
  let wordFn: string | undefined;
  let singleMax = 0;
  const spaceW = (f: FontSpec) => measure(' ', f);
  const flush = (sp: number) => { items.push({ w: word, sp, fn: wordFn }); word = 0; wordFn = undefined; };
  for (const t of toks) {
    if (t.k === 'text') {
      singleMax = Math.max(singleMax, t.f.size * lineFactor(t.f.family));
      for (const part of t.text.split(/(\s+)/)) {
        if (part === '') continue;
        if (/^\s+$/.test(part)) flush(spaceW(t.f));
        else word += measure(part, t.f);
      }
    } else if (t.k === 'tab') {
      if (word > 0) flush(0);
      items.push({ w: 36, sp: 0 });
    } else if (t.k === 'img') {
      if (word > 0) flush(0);
      items.push({ w: t.w, sp: 0, h: t.h });
    } else if (t.k === 'br') {
      if (word > 0) flush(0);
      items.push({ w: 0, sp: 0, br: true });
    } else if (t.k === 'pb') {
      if (word > 0) flush(0);
      items.push({ w: 0, sp: 0, pb: true });
    } else if (t.k === 'fn') {
      wordFn = t.id;
    }
  }
  if (word > 0 || wordFn) flush(0);

  // greedy line filling
  let lines = 1;
  let x = 0;
  let cur = first;
  const breakBefore = new Set<number>();
  const fn = new Map<number, string[]>();
  const newLine = () => { lines++; x = 0; cur = avail; };
  for (const it of items) {
    if (it.br) { newLine(); continue; }
    if (it.pb) { newLine(); breakBefore.add(lines - 1); continue; }
    if (x > 0 && x + it.w > cur + 0.01) newLine();
    if (it.w > cur) lines += Math.ceil(it.w / cur) - 1;
    x += it.w + it.sp;
    if (it.h) singleMax = Math.max(singleMax, it.h);
    if (it.fn) fn.set(lines - 1, [...(fn.get(lines - 1) ?? []), it.fn]);
  }

  if (singleMax === 0) {
    const m = res.markProps(p);
    singleMax = m.size * lineFactor(m.family);
  }
  const lh =
    P.lineRule === 'exact' ? P.line / 20
    : P.lineRule === 'atLeast' ? Math.max(singleMax, P.line / 20)
    : (singleMax * P.line) / 240;

  return {
    lines, lh, fitH: P.lineRule === 'exact' ? lh : Math.min(lh, singleMax), before: P.before / 20, after: P.after / 20,
    keepNext: P.keepNext, keepLines: P.keepLines, pageBreakBefore: P.pageBreakBefore, widow: P.widow,
    breakBefore, fn,
  };
}

/* ---------- tables ---------- */

interface RowLay { h: number; cantSplit: boolean; header: boolean; paras: Element[] }

function flattenBlocks(container: Element): Element[] {
  const out: Element[] = [];
  for (const c of kids(container)) {
    if (c.localName === 'p' || c.localName === 'tbl') out.push(c);
    else if (c.localName === 'sdt') {
      const content = kid(c, 'sdtContent');
      if (content) out.push(...flattenBlocks(content));
    }
  }
  return out;
}

class Engine {
  private laidCache = new Map<Element, Laid>();
  private rowsCache = new Map<Element, RowLay[]>();
  constructor(private res: Resolver, private measure: Measurer) {}

  laid(p: Element, widthPt: number): Laid {
    let l = this.laidCache.get(p);
    if (!l) { l = layoutParagraph(p, widthPt, this.res, this.measure); this.laidCache.set(p, l); }
    return l;
  }

  paraHeight(p: Element, widthPt: number): number {
    const l = this.laid(p, widthPt);
    return l.before + l.lines * l.lh + l.after;
  }

  /** Height of paragraphs and tables stacked inside a cell. */
  contentHeight(container: Element, widthPt: number, paras: Element[]): number {
    let h = 0;
    for (const b of flattenBlocks(container)) {
      if (b.localName === 'p') { h += this.paraHeight(b, widthPt); paras.push(b); }
      else for (const r of this.rows(b, widthPt)) { h += r.h; paras.push(...r.paras); }
    }
    return h;
  }

  rows(tbl: Element, widthPt: number): RowLay[] {
    const hit = this.rowsCache.get(tbl);
    if (hit) return hit;
    const grid = kids(kid(tbl, 'tblGrid') ?? tbl, 'gridCol').map((g) => (int(attr(g, 'w')) ?? 0) / 20);
    const tblPr = kid(tbl, 'tblPr');
    const cellMar = kid(tblPr, 'tblCellMar');
    const marL = (int(attr(kid(cellMar, 'left') ?? kid(cellMar, 'start'), 'w')) ?? 108) / 20;
    const marR = (int(attr(kid(cellMar, 'right') ?? kid(cellMar, 'end'), 'w')) ?? 108) / 20;
    const marT = (int(attr(kid(cellMar, 'top'), 'w')) ?? 0) / 20;
    const marB = (int(attr(kid(cellMar, 'bottom'), 'w')) ?? 0) / 20;
    const bottomBorder = ((int(attr(kid(kid(tblPr, 'tblBorders'), 'insideH') ?? kid(kid(tblPr, 'tblBorders'), 'bottom'), 'sz')) ?? 0) / 8);

    const out: RowLay[] = [];
    for (const tr of kids(tbl, 'tr')) {
      const trPr = kid(tr, 'trPr');
      let col = 0;
      let rowH = 0;
      let cellBorder = 0;
      const paras: Element[] = [];
      for (const tc of kids(tr, 'tc')) {
        const tcPr = kid(tc, 'tcPr');
        const span = int(attr(kid(tcPr, 'gridSpan'), 'val')) ?? 1;
        const tcW = kid(tcPr, 'tcW');
        let w = attr(tcW, 'type') === 'dxa' && int(attr(tcW, 'w')) ? (int(attr(tcW, 'w')) as number) / 20 : 0;
        if (!w) w = grid.slice(col, col + span).reduce((a, b) => a + b, 0) || widthPt / Math.max(kids(tr, 'tc').length, 1);
        col += span;
        const inner = Math.max(w - marL - marR, 12);
        const h = this.contentHeight(tc, inner, paras) + marT + marB;
        rowH = Math.max(rowH, h);
        const b = kid(kid(tcPr, 'tcBorders'), 'bottom');
        cellBorder = Math.max(cellBorder, (int(attr(b, 'sz')) ?? 0) / 8);
      }
      const trH = kid(trPr, 'trHeight');
      const hv = (int(attr(trH, 'val')) ?? 0) / 20;
      if (trH) rowH = attr(trH, 'hRule') === 'exact' ? hv : Math.max(rowH, hv);
      out.push({
        h: rowH + Math.max(cellBorder, bottomBorder),
        cantSplit: !!kid(trPr, 'cantSplit'),
        header: !!kid(trPr, 'tblHeader'),
        paras,
      });
    }
    this.rowsCache.set(tbl, out);
    return out;
  }
}

/* ---------- pagination ---------- */

interface Geo { pageH: number; top: number; bottom: number; left: number; right: number; contentW: number; type: string }

function geoOf(sectPr: Element | undefined): Geo {
  const sz = kid(sectPr, 'pgSz');
  const mar = kid(sectPr, 'pgMar');
  const pageH = (int(attr(sz, 'h')) ?? 16838) / 20;
  const pageW = (int(attr(sz, 'w')) ?? 11906) / 20;
  const top = (int(attr(mar, 'top')) ?? 1701) / 20;
  const bottom = (int(attr(mar, 'bottom')) ?? 1134) / 20;
  const left = (int(attr(mar, 'left')) ?? 1701) / 20;
  const right = (int(attr(mar, 'right')) ?? 1134) / 20;
  return { pageH, top, bottom: pageH - bottom, left, right, contentW: pageW - left - right, type: attr(kid(sectPr, 'type'), 'val') ?? 'nextPage' };
}

interface Block { el: Element; sect: number }

export interface PaginateOptions {
  /** Paragraph where the numbered text starts; everything before it is skipped. */
  bodyStart?: Element | null;
  /** Page number that `bodyStart` is on. */
  startPage?: number;
}

export function paginate(
  pkg: DocxPackage, measure: Measurer, opts: PaginateOptions = {},
): { pages: Map<Element, number>; pageCount: number; tops: Map<Element, number> } {
  const body = pkg.document.getElementsByTagNameNS(W_NS, 'body')[0];
  const res = new Resolver(pkg);
  const engine = new Engine(res, measure);

  // blocks and the section each one belongs to
  const blocks: Block[] = [];
  const sectPrs: (Element | undefined)[] = [];
  let sect = 0;
  for (const b of flattenBlocks(body)) {
    blocks.push({ el: b, sect });
    const ends = b.localName === 'p' ? kid(kid(b, 'pPr'), 'sectPr') : undefined;
    if (ends) { sectPrs.push(ends); sect++; }
  }
  sectPrs.push(kid(body, 'sectPr'));
  const geos = sectPrs.map(geoOf);

  const pages = new Map<Element, number>();
  const tops = new Map<Element, number>(); // y of the first line on its page, pt (for calibration)
  let i = 0;
  if (opts.bodyStart) {
    const idx = blocks.findIndex((b) => b.el === opts.bodyStart || b.el.contains(opts.bodyStart!));
    if (idx >= 0) i = idx;
  }
  let page = opts.startPage ?? 1;
  let g = geos[blocks[i]?.sect ?? 0] ?? geos[0];
  let y = g.top;
  let atTop = true;
  let suppressBefore = false;

  const newPage = (hard: boolean): void => { page++; y = g.top; atTop = true; suppressBefore = !hard; };

  // minimum height a block needs to start on the current page (used by keep-with-next)
  const startNeed = (idx: number, widthPt: number): number => {
    let need = 0;
    for (let j = idx; j < blocks.length; j++) {
      const b = blocks[j];
      if (b.el.localName === 'tbl') { need += engine.rows(b.el, widthPt)[0]?.h ?? 0; break; }
      const l = engine.laid(b.el, widthPt);
      const chain = l.keepNext && j + 1 < blocks.length;
      const n = chain ? (l.lines <= 4 ? l.lines : 2) : Math.min(l.lines, 2);
      need += l.before + (n - 1) * l.lh + l.fitH + (chain ? l.after : 0);
      if (!chain) break;
    }
    return need;
  };

  for (let prevSect = blocks[i]?.sect ?? 0; i < blocks.length; i++) {
    const { el, sect: s } = blocks[i];
    if (s !== prevSect) {
      // section break between the previous block and this one
      g = geos[s];
      if (g.type !== 'continuous') newPage(true);
      else y = Math.max(y, g.top);
      prevSect = s;
    }

    if (el.localName === 'tbl') {
      const rows = engine.rows(el, g.contentW);
      const firstBody = rows.findIndex((x) => !x.header);
      const headerH = rows.slice(0, firstBody < 0 ? 0 : firstBody).reduce((sum, r) => sum + r.h, 0);
      for (const r of rows) {
        let left = r.h;
        let startedOn = 0;
        while (left > 0) {
          const room = g.bottom - y;
          if (left <= room + EPS) { y += left; if (!startedOn) startedOn = page; left = 0; }
          else if (!r.cantSplit && room > 12 && left > room) { if (!startedOn) startedOn = page; left -= room; newPage(false); y += r.header ? 0 : headerH; }
          else if (!atTop) { newPage(false); y += headerH; }
          else { y += left; if (!startedOn) startedOn = page; left = 0; }
          atTop = false;
        }
        for (const p of r.paras) if (!pages.has(p)) pages.set(p, startedOn || page);
      }
      continue;
    }

    const L = engine.laid(el, g.contentW);
    if (L.pageBreakBefore && !atTop) newPage(true);

    // keep with next: the paragraph and the first lines of what follows must share a page
    if (L.keepNext && !atTop) {
      const need = startNeed(i, g.contentW);
      if (y + need > g.bottom + EPS) newPage(false);
    }

    let placed = 0;
    let markedPage = 0;
    const before = atTop && suppressBefore ? 0 : L.before;
    y += before;
    while (placed < L.lines) {
      if (L.breakBefore.has(placed) && placed > 0) { newPage(true); }
      const nextForced = Math.min(...[...L.breakBefore].filter((b) => b > placed), L.lines);
      const want = nextForced - placed;
      const space = g.bottom - y + EPS;
      const room = space < L.fitH ? 0 : Math.floor((space - L.fitH) / L.lh) + 1;
      if (want <= room) {
        if (!markedPage) { markedPage = page; tops.set(el, y); }
        y += want * L.lh; placed += want; atTop = false;
        continue;
      }
      let take = room;
      if (L.widow) {
        if (placed === 0 && take < 2) take = 0;
        if (want - take === 1) take = want - 2;
        if (take < 2 && placed === 0) take = 0;
        if (take < 0) take = 0;
      }
      if (L.keepLines && placed === 0) take = 0;
      if (take <= 0) {
        if (atTop) take = Math.max(1, room); // nothing fits even on an empty page: place anyway
        else { y -= before; newPage(false); y += 0; continue; }
      }
      if (!markedPage) { markedPage = page; tops.set(el, y); }
      y += take * L.lh; placed += take; atTop = false;
      newPage(false);
    }
    y += L.after;
    pages.set(el, markedPage || page);
  }

  return { pages, pageCount: page, tops };
}
