import type { DocxPackage } from '../docx-package';
import type { ParaInfo, Role } from '../classify';
import type { ConvertOptions, Report } from '../types';
import { W_NS, ensureChild, getAttr, getPPr, getRPr, paragraphs, runsOf, setProp, snapshot, wEl } from '../xml';

export type Rule = (pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report) => void | Promise<void>;

const IMPLICIT_FONT = 'Times New Roman';
const SMALL_ROLES: Role[] = ['quote-long', 'caption', 'source'];

export const applyPageLayout: Rule = (pkg, _paras, _opts, report) => {
  const body = pkg.document.getElementsByTagNameNS(W_NS, 'body')[0];
  let sects = Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'sectPr'));
  if (!Array.from(body.children).some((c) => c.localName === 'sectPr')) {
    const s = wEl(pkg.document, 'sectPr');
    body.appendChild(s);
    sects = [...sects, s];
  }
  let changed = 0;
  for (const s of sects) {
    const before = snapshot(s);
    setProp(s, 'pgSz', { w: '11906', h: '16838' });
    setProp(s, 'pgMar', { top: '1701', right: '1134', bottom: '1134', left: '1701', header: '709', footer: '709', gutter: '0' });
    if (snapshot(s) !== before) changed++;
  }
  if (changed) report.fixed('page-layout', 'Papel A4 e margens ABNT (superior e esquerda 3 cm, inferior e direita 2 cm)', changed);
};

function formatRun(run: Element, font: string, size: number): boolean {
  const rPr = getRPr(run);
  const before = snapshot(rPr);
  setProp(rPr, 'rFonts', { ascii: font, hAnsi: font, cs: font, eastAsia: font });
  setProp(rPr, 'color', null);
  setProp(rPr, 'sz', { val: String(size) });
  setProp(rPr, 'szCs', { val: String(size) });
  return snapshot(rPr) !== before;
}

function formatDefaultRPr(rPr: Element, font: string): void {
  setProp(rPr, 'rFonts', { ascii: font, hAnsi: font, cs: font, eastAsia: font });
  setProp(rPr, 'color', null);
  setProp(rPr, 'sz', { val: '24' });
  setProp(rPr, 'szCs', { val: '24' });
}

/** Font and size a paragraph inherits: its style chain, then the default paragraph style, then docDefaults. */
function inheritedLook(pkg: DocxPackage, p: Element): { fonts: Element | null; sz: Element | null; szCs: Element | null } {
  const result = { fonts: null as Element | null, sz: null as Element | null, szCs: null as Element | null };
  if (!pkg.styles) return result;
  const styles = Array.from(pkg.styles.getElementsByTagNameNS(W_NS, 'style'));
  const byId = new Map(styles.map((s) => [getAttr(s, 'styleId'), s]));
  const own = p.getElementsByTagNameNS(W_NS, 'pStyle')[0];
  const defaultStyle = styles.find((s) => getAttr(s, 'type') === 'paragraph' && getAttr(s, 'default') === '1');
  const chain: Element[] = [];
  for (let s = (own ? byId.get(getAttr(own, 'val')) : defaultStyle) ?? defaultStyle; s && chain.length < 20 && !chain.includes(s); ) {
    chain.push(s);
    const base = s.getElementsByTagNameNS(W_NS, 'basedOn')[0];
    s = base ? byId.get(getAttr(base, 'val')) : undefined;
  }
  const rPrs = chain.map((s) => Array.from(s.children).find((c) => c.localName === 'rPr')).filter((x): x is Element => !!x);
  const dd = pkg.styles.getElementsByTagNameNS(W_NS, 'rPrDefault')[0]?.getElementsByTagNameNS(W_NS, 'rPr')[0];
  if (dd) rPrs.push(dd);
  const pick = (tag: string) => rPrs.map((r) => Array.from(r.children).find((c) => c.localName === tag)).find((x) => !!x) ?? null;
  return { fonts: pick('rFonts'), sz: pick('sz'), szCs: pick('szCs') };
}

/** Write inherited font and size onto the runs, so later changes to the defaults do not alter them. */
function freezeInherited(pkg: DocxPackage, p: Element): void {
  const look = inheritedLook(pkg, p);
  // without any default Word itself uses Times New Roman 10 pt
  const fontAttrs: Record<string, string> = {};
  if (look.fonts) for (const a of Array.from(look.fonts.attributes)) fontAttrs[a.localName] = a.value;
  else Object.assign(fontAttrs, { ascii: IMPLICIT_FONT, hAnsi: IMPLICIT_FONT, cs: IMPLICIT_FONT, eastAsia: IMPLICIT_FONT });
  const sz = (look.sz && getAttr(look.sz, 'val')) || '20';
  const szCs = (look.szCs && getAttr(look.szCs, 'val')) || sz;
  for (const run of runsOf(p)) {
    const rPr = getRPr(run);
    if (Array.from(rPr.children).some((c) => c.localName === 'rStyle')) continue;
    const has = (tag: string) => Array.from(rPr.children).some((c) => c.localName === tag);
    if (!has('rFonts')) setProp(rPr, 'rFonts', fontAttrs);
    if (!has('sz')) setProp(rPr, 'sz', { val: sz });
    if (!has('szCs')) setProp(rPr, 'szCs', { val: szCs });
  }
}

export const applyFonts: Rule = (pkg, paras, opts, report) => {
  let changed = 0;
  // cover and table of contents keep the author's look, also once the document defaults change below
  for (const info of paras) if (info.role === 'cover' || info.role === 'toc') freezeInherited(pkg, info.el);
  for (const info of paras) {
    if (info.role === 'cover' || info.role === 'toc') continue;
    const size = SMALL_ROLES.includes(info.role) ? 20 : 24;
    for (const run of runsOf(info.el)) if (formatRun(run, opts.font, size)) changed++;
  }
  if (pkg.footnotes) {
    for (const note of Array.from(pkg.footnotes.getElementsByTagNameNS(W_NS, 'footnote'))) {
      const type = getAttr(note, 'type');
      if (type === 'separator' || type === 'continuationSeparator') continue;
      for (const p of paragraphs(note)) for (const run of runsOf(p)) if (formatRun(run, opts.font, 20)) changed++;
    }
  }
  if (pkg.styles) {
    const root = pkg.styles.documentElement;
    let dd = Array.from(root.children).find((c) => c.localName === 'docDefaults');
    if (!dd) {
      dd = wEl(pkg.styles, 'docDefaults');
      root.insertBefore(dd, root.firstChild);
    }
    formatDefaultRPr(ensureChild(ensureChild(dd, 'rPrDefault'), 'rPr'), opts.font);
    const normal = Array.from(pkg.styles.getElementsByTagNameNS(W_NS, 'style')).find(
      (s) => getAttr(s, 'type') === 'paragraph' && (getAttr(s, 'default') === '1' || getAttr(s, 'styleId') === 'Normal'),
    );
    if (normal) formatDefaultRPr(ensureChild(normal, 'rPr'), opts.font);
  }
  if (changed) report.fixed('font', `Fonte ${opts.font}, tamanho 12 (10 em citações longas, legendas, fontes e notas), cor preta`, changed);
};

export const applyBodyParagraphs: Rule = (_pkg, paras, _opts, report) => {
  let changed = 0;
  for (const info of paras) {
    if (info.role !== 'body' && info.role !== 'table-cell') continue;
    const ppr = getPPr(info.el);
    const before = snapshot(ppr);
    if (info.role === 'table-cell') {
      // single spacing; the author's own before/after padding stays
      const sp = Array.from(ppr.children).find((c) => c.localName === 'spacing');
      setProp(ppr, 'spacing', {
        line: '240', lineRule: 'auto',
        before: (sp && getAttr(sp, 'before')) || '0', after: (sp && getAttr(sp, 'after')) || '0',
      });
      // explicit 0: removing it would let a paragraph style's first-line indent apply
      const inList = Array.from(ppr.children).some((c) => c.localName === 'numPr');
      const ind = Array.from(ppr.children).find((c) => c.localName === 'ind');
      const indAttrs: Record<string, string> = {};
      if (ind) for (const a of Array.from(ind.attributes)) if (a.localName !== 'firstLine' && a.localName !== 'hanging') indAttrs[a.localName] = a.value;
      if (!inList) setProp(ppr, 'ind', { ...indAttrs, firstLine: '0' }); // list items keep their hanging indent
      // justified text in narrow cells opens wide gaps
      const jc = Array.from(ppr.children).find((c) => c.localName === 'jc');
      const align = jc ? getAttr(jc, 'val') : null;
      if (align !== 'center' && align !== 'right' && align !== 'end') setProp(ppr, 'jc', { val: 'left' });
    } else {
      setProp(ppr, 'spacing', { line: '360', lineRule: 'auto', before: '0', after: '0' });
      if (!Array.from(ppr.children).some((c) => c.localName === 'numPr')) {
        setProp(ppr, 'jc', { val: 'both' });
        setProp(ppr, 'ind', { firstLine: '709' });
      }
    }
    if (snapshot(ppr) !== before) changed++;
  }
  if (changed) report.fixed('body-format', 'Texto com espaçamento 1,5, justificado e recuo de 1,25 cm na primeira linha', changed);
};
