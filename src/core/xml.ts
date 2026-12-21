export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export const PPR_ORDER = [
  'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
  'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
  'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
  'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
  'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
  'sectPr', 'pPrChange',
];

export const RPR_ORDER = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline',
  'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color',
  'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd',
  'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath',
];

export const SECTPR_ORDER = [
  'headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar',
  'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote',
  'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange',
];

const ORDERS: Record<string, string[]> = {
  pPr: PPR_ORDER,
  rPr: RPR_ORDER,
  sectPr: SECTPR_ORDER,
};

export function wEl(doc: XMLDocument, tag: string, attrs: Record<string, string> = {}): Element {
  const el = doc.createElementNS(W_NS, `w:${tag}`);
  for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W_NS, `w:${k}`, v);
  return el;
}

export function getAttr(el: Element, name: string): string | null {
  return el.getAttributeNS(W_NS, name);
}

/** Replace/insert the `w:tag` child of `parent` in schema order; `null` removes it. */
export function setProp(parent: Element, tag: string, attrs: Record<string, string> | null): Element | null {
  const existing = Array.from(parent.children).filter((c) => c.namespaceURI === W_NS && c.localName === tag);
  for (const e of existing) parent.removeChild(e);
  if (attrs === null) return null;
  const el = wEl(parent.ownerDocument, tag, attrs);
  const order = ORDERS[parent.localName] ?? [];
  const idx = order.indexOf(tag);
  let ref: Element | null = null;
  if (idx >= 0) {
    for (const child of Array.from(parent.children)) {
      const ci = order.indexOf(child.localName);
      if (ci > idx || ci === -1) { ref = child; break; }
    }
  }
  parent.insertBefore(el, ref);
  return el;
}

export function paragraphs(root: Document | Element): Element[] {
  return Array.from(root.getElementsByTagNameNS(W_NS, 'p'));
}

/** True when `node` sits inside a text box that is nested in `p` (not one that contains `p` itself). */
export function inNestedTextBox(node: Node, p: Element): boolean {
  for (let n = node.parentNode; n && n !== p; n = n.parentNode) {
    if (n.nodeType === 1 && (n as Element).namespaceURI === W_NS && (n as Element).localName === 'txbxContent') return true;
  }
  return false;
}

/** Text of the paragraph itself; text inside text boxes anchored in it belongs to the boxes' own paragraphs. */
export function textOf(p: Element): string {
  return Array.from(p.getElementsByTagNameNS(W_NS, 't'))
    .filter((t) => !inNestedTextBox(t, p))
    .map((t) => t.textContent ?? '')
    .join('');
}

/** First child `w:tag` of parent, created (as first child when `first`, else appended) if absent. */
export function ensureChild(parent: Element, tag: string, first = false): Element {
  const found = Array.from(parent.children).find((c) => c.namespaceURI === W_NS && c.localName === tag);
  if (found) return found;
  const el = wEl(parent.ownerDocument, tag);
  if (first) parent.insertBefore(el, parent.firstChild);
  else parent.appendChild(el);
  return el;
}

export const getPPr = (p: Element): Element => ensureChild(p, 'pPr', true);
export const getRPr = (r: Element): Element => ensureChild(r, 'rPr', true);

export function snapshot(el: Element): string {
  return new XMLSerializer().serializeToString(el);
}

/** Direct `w:r` descendants of a paragraph (including inside hyperlinks, ins, etc.). */
export function runsOf(p: Element): Element[] {
  return Array.from(p.getElementsByTagNameNS(W_NS, 'r')).filter((r) => !inNestedTextBox(r, p));
}
