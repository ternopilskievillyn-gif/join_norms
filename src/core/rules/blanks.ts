import type { DocxPackage } from '../docx-package';
import type { ParaInfo } from '../classify';
import type { ConvertOptions, Report } from '../types';
import { W_NS } from '../xml';

/** Things that make an empty-looking paragraph meaningful: it must stay. */
const HOLDS_SOMETHING = ['br', 'fldChar', 'instrText', 'sectPr', 'drawing', 'pict', 'object', 'bookmarkStart', 'bookmarkEnd',
  'commentRangeStart', 'commentReference', 'footnoteReference', 'endnoteReference', 'sym', 'numPr'];

function removable(el: Element, body: Element, role: Map<Element, ParaInfo['role']>): boolean {
  if (el.parentNode !== body || el.localName !== 'p' || role.get(el) !== 'empty') return false;
  return !HOLDS_SOMETHING.some((tag) => el.getElementsByTagNameNS(W_NS, tag).length > 0);
}

/**
 * Blank paragraphs used as spacing right before a section break or a heading that starts a new page add nothing,
 * and once the text grows (new margins, font and spacing) they spill onto a page of their own.
 * Only the body is touched, never the cover.
 */
export function removeBlankSpacers(pkg: DocxPackage, paras: ParaInfo[], _opts: ConvertOptions, report: Report): number {
  const body = pkg.document.getElementsByTagNameNS(W_NS, 'body')[0];
  const firstBody = paras.findIndex((x) => x.role === 'h1');
  if (firstBody < 0) return 0;
  const role = new Map(paras.map((x) => [x.el, x.role] as const));
  const bodyEmpties = new Set(paras.slice(firstBody).filter((x) => removable(x.el, body, role)).map((x) => x.el));

  const startsPage = (el: Element | null): boolean => {
    if (!el) return false;
    if (el.localName === 'sectPr') return true;
    if (el.localName !== 'p') return false;
    if (el.getElementsByTagNameNS(W_NS, 'sectPr').length > 0) return true;
    const r = role.get(el);
    return r === 'h1' || r === 'title-unnumbered';
  };

  let removed = 0;
  for (const el of Array.from(bodyEmpties)) {
    if (!el.parentNode) continue;
    if (el.previousElementSibling && bodyEmpties.has(el.previousElementSibling)) continue; // handle each run once, from its start
    const run: Element[] = [];
    let next: Element | null = el;
    while (next && bodyEmpties.has(next)) { run.push(next); next = next.nextElementSibling; }
    if (!startsPage(next)) continue;
    // a table must not be left as the very last thing in the body
    if (next!.localName === 'sectPr' && run[0].previousElementSibling?.localName === 'tbl') continue;
    for (const x of run) x.parentNode!.removeChild(x);
    removed += run.length;
  }
  if (removed) report.fixed('blank-lines', 'Linhas em branco soltas antes de títulos e quebras de seção removidas, para não gerar páginas em branco', removed);
  return removed;
}
