import type { DocxPackage } from './docx-package';
import { W_NS, getAttr, paragraphs, textOf } from './xml';

export type Role =
  | 'cover' | 'body' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'title-unnumbered' | 'quote-long'
  | 'caption' | 'source' | 'reference' | 'toc' | 'table-cell' | 'figure' | 'empty';

export interface ParaInfo {
  el: Element;
  role: Role;
  by: 'style' | 'heuristic' | 'position';
  text: string;
}

export const UNNUMBERED_TITLES = [
  'RESUMO', 'ABSTRACT', 'SUMARIO', 'REFERENCIAS', 'APENDICE', 'ANEXO', 'AGRADECIMENTOS',
  'LISTA DE ILUSTRACOES', 'LISTA DE TABELAS', 'LISTA DE ABREVIATURAS E SIGLAS', 'LISTA DE SIMBOLOS',
];

export const normalize = (s: string): string =>
  s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[\s.:]+$/g, '').replace(/\s+/g, ' ').trim();

export function isUnnumberedTitle(text: string): boolean {
  const n = normalize(text);
  if (n.length === 0 || n.length > 120) return false;
  if (UNNUMBERED_TITLES.includes(n)) return n.length <= 60;
  return /^(APENDICE|ANEXO)(\s+[A-Z])?(\s*[-–—:]\s*.+)?$/.test(n);
}

const CAPTION_RE = /^(figura|quadro|tabela|gr[aá]fico|fotografia|mapa|fluxograma|organograma|esquema)\s+\d+/i;

function styleNames(pkg: DocxPackage): Map<string, string> {
  const map = new Map<string, string>();
  if (!pkg.styles) return map;
  for (const s of Array.from(pkg.styles.getElementsByTagNameNS(W_NS, 'style'))) {
    const id = getAttr(s, 'styleId');
    const name = s.getElementsByTagNameNS(W_NS, 'name')[0];
    if (id) map.set(id, normalize(getAttr(name ?? s, 'val') ?? id));
  }
  return map;
}

function roleFromStyle(name: string): Role | null {
  const h = /^(HEADING|TITULO)\s*([1-5])$/.exec(name);
  if (h) return `h${h[2]}` as Role;
  if (/^(QUOTE|CITACAO|CITACAO LONGA|INTENSE QUOTE)$/.test(name)) return 'quote-long';
  if (/^(CAPTION|LEGENDA)$/.test(name)) return 'caption';
  if (/^(TOC\s*\d*|SUMARIO\s*\d*|TABLE OF CONTENTS)$/.test(name)) return 'toc';
  if (/^(BIBLIOGRAPHY|BIBLIOGRAFIA|REFERENCIAS)$/.test(name)) return 'reference';
  return null;
}

function hasAncestor(el: Element, test: (a: Element) => boolean): boolean {
  for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) if (test(n as Element)) return true;
  return false;
}

function isBold(p: Element): boolean {
  const runs = Array.from(p.getElementsByTagNameNS(W_NS, 'r')).filter((r) => r.getElementsByTagNameNS(W_NS, 't').length > 0);
  if (runs.length === 0) return false;
  return runs.every((r) => {
    const b = r.getElementsByTagNameNS(W_NS, 'rPr')[0]?.getElementsByTagNameNS(W_NS, 'b')[0];
    if (!b) return false;
    const v = getAttr(b, 'val');
    return v !== '0' && v !== 'false';
  });
}

function hasCaps(p: Element): boolean {
  const runs = Array.from(p.getElementsByTagNameNS(W_NS, 'r')).filter((r) => r.getElementsByTagNameNS(W_NS, 't').length > 0);
  return runs.length > 0 && runs.every((r) => {
    const c = r.getElementsByTagNameNS(W_NS, 'rPr')[0]?.getElementsByTagNameNS(W_NS, 'caps')[0];
    return !!c && getAttr(c, 'val') !== '0' && getAttr(c, 'val') !== 'false';
  });
}

const isUpper = (t: string) => /[A-ZÀ-Ý]/.test(t) && t === t.toUpperCase();

function leftIndent(p: Element): number {
  const ind = p.getElementsByTagNameNS(W_NS, 'pPr')[0]?.getElementsByTagNameNS(W_NS, 'ind')[0];
  if (!ind) return 0;
  return parseInt(getAttr(ind, 'left') ?? getAttr(ind, 'start') ?? '0', 10) || 0;
}

export function classifyDocument(pkg: DocxPackage): ParaInfo[] {
  const names = styleNames(pkg);
  const out: ParaInfo[] = [];
  let inReferences = false;

  for (const el of paragraphs(pkg.document)) {
    const text = textOf(el).trim();
    const styleId = el.getElementsByTagNameNS(W_NS, 'pStyle')[0] ? getAttr(el.getElementsByTagNameNS(W_NS, 'pStyle')[0], 'val') : null;
    const styleName = styleId ? names.get(styleId) ?? normalize(styleId) : null;
    const styleRole = styleName ? roleFromStyle(styleName) : null;
    const push = (role: Role, by: ParaInfo['by']) => out.push({ el, role, by, text });

    const inTable = hasAncestor(el, (a) => a.namespaceURI === W_NS && a.localName === 'tbl');
    const inTocSdt = hasAncestor(el, (a) =>
      a.namespaceURI === W_NS && a.localName === 'sdt' &&
      Array.from(a.getElementsByTagNameNS(W_NS, 'docPartGallery')).some((g) => getAttr(g, 'val') === 'Table of Contents'));
    const tocField = Array.from(el.getElementsByTagNameNS(W_NS, 'instrText')).some((i) => /\bTOC\b/.test(i.textContent ?? ''));

    // Text boxes (typically the cover and title page) keep the author's layout: never reformatted.
    if (hasAncestor(el, (a) => a.namespaceURI === W_NS && a.localName === 'txbxContent')) { push('cover', 'position'); continue; }
    if (inTable) { push('table-cell', 'position'); continue; }
    if (inTocSdt || tocField || styleRole === 'toc') { push('toc', inTocSdt || tocField ? 'heuristic' : 'style'); continue; }

    const drawing = el.getElementsByTagNameNS(W_NS, 'drawing').length + el.getElementsByTagNameNS(W_NS, 'pict').length > 0;
    if (!text) { push(drawing ? 'figure' : 'empty', 'position'); continue; }

    const isHeadingStyle = styleRole !== null && /^h[1-5]$/.test(styleRole);
    if (isUnnumberedTitle(text)) {
      inReferences = normalize(text) === 'REFERENCIAS';
      push('title-unnumbered', isHeadingStyle ? 'style' : 'heuristic');
      continue;
    }
    if (isHeadingStyle) { inReferences = false; push(styleRole!, 'style'); continue; }
    if (styleRole) { push(styleRole, 'style'); continue; }

    const num = /^(\d{1,2}(?:\.\d{1,2}){0,4})\.?\s+\S/.exec(text);
    const dotted = !!num && num[1].includes('.');
    const short = text.length <= 100 && text.split(/\s+/).length <= 12;
    if (num && text.length <= 120 && !text.endsWith('.') && ((dotted && short) || isBold(el) || isUpper(text) || hasCaps(el))) {
      inReferences = false;
      push(`h${num[1].split('.').length}` as Role, 'heuristic');
      continue;
    }
    if (CAPTION_RE.test(text) && text.length <= 200) { push('caption', 'heuristic'); continue; }
    if (/^fonte\s*:/i.test(text) && text.length <= 300) { push('source', 'heuristic'); continue; }
    if (leftIndent(el) >= 1134 && text.length > 250) { push('quote-long', 'heuristic'); continue; }
    if (inReferences) { push('reference', 'position'); continue; }
    push('body', 'position');
  }

  const firstTitle = out.findIndex((x) => x.role === 'h1' || x.role === 'title-unnumbered');
  // Before the first title everything is cover / title page; a toc style there is the author's misuse of it.
  for (let i = 0; i < firstTitle; i++) {
    if (out[i].role === 'body' || (out[i].role === 'toc' && out[i].by === 'style')) out[i].role = 'cover';
  }
  return out;
}
