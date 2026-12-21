import { W_NS, getAttr, getPPr, paragraphs, setProp, snapshot } from '../xml';
import type { ParaInfo, Role } from '../classify';
import type { Rule } from './layout';

const OPEN = /^["“«‘']/;
const CLOSE = /["”»’']\.?$/;
const NON_TEXT: Role[] = ['empty'];

function apply(el: Element, spacing: Record<string, string>, ind: Record<string, string>, jc: string): boolean {
  const ppr = getPPr(el);
  const before = snapshot(ppr);
  setProp(ppr, 'spacing', spacing);
  setProp(ppr, 'ind', ind);
  setProp(ppr, 'jc', { val: jc });
  return snapshot(ppr) !== before;
}

const single = (before = '0', after = '0') => ({ line: '240', lineRule: 'auto', before, after });

export const applyBlocks: Rule = (pkg, paras, _opts, report) => {
  const count: Record<string, number> = { quotes: 0, captions: 0, references: 0, footnotes: 0 };
  let heuristicQuotes = 0;
  let quoteMarks = 0;

  paras.forEach((info, i) => {
    switch (info.role) {
      case 'quote-long':
        if (apply(info.el, single('240', '240'), { left: '2268' }, 'both')) count.quotes++;
        if (info.by === 'heuristic') heuristicQuotes++;
        if (OPEN.test(info.text) && CLOSE.test(info.text)) quoteMarks++;
        break;
      case 'caption':
      case 'source':
        if (apply(info.el, single(), { left: '0', firstLine: '0' }, 'center')) count.captions++;
        if (info.role === 'caption' && captionBelow(paras, i)) {
          report.attention('caption-position', `A legenda "${info.text.slice(0, 40)}" parece estar abaixo da figura ou tabela; a ABNT pede a legenda acima`);
        }
        break;
      case 'reference':
        if (apply(info.el, single('0', '240'), { left: '0', firstLine: '0' }, 'left')) count.references++;
        break;
      default:
    }
  });

  if (pkg.footnotes) {
    for (const note of Array.from(pkg.footnotes.getElementsByTagNameNS(W_NS, 'footnote'))) {
      const type = getAttr(note, 'type');
      if (type === 'separator' || type === 'continuationSeparator') continue;
      for (const p of paragraphs(note)) if (apply(p, single(), { left: '0', firstLine: '0' }, 'both')) count.footnotes++;
    }
  }

  if (count.quotes) report.fixed('quotes', 'Citações longas com recuo de 4 cm, fonte 10 e espaçamento simples', count.quotes);
  if (count.captions) report.fixed('captions', 'Legendas e fontes de figuras e tabelas centralizadas, fonte 10, espaçamento simples', count.captions);
  if (count.references) report.fixed('references', 'Referências alinhadas à esquerda, espaçamento simples e linha em branco entre elas', count.references);
  if (count.footnotes) report.fixed('footnotes', 'Notas de rodapé com fonte 10 e espaçamento simples', count.footnotes);
  if (heuristicQuotes) report.attention('quote-heuristic', 'Citações longas detectadas pelo recuo do texto, não por estilo; confira', heuristicQuotes);
  if (quoteMarks) report.attention('quote-marks', 'Citações longas começam e terminam com aspas; a ABNT pede citação longa sem aspas', quoteMarks);
};

function captionBelow(paras: ParaInfo[], i: number): boolean {
  const visual: Role[] = ['figure', 'table-cell'];
  let prev: ParaInfo | undefined;
  for (let k = i - 1; k >= 0; k--) if (!NON_TEXT.includes(paras[k].role)) { prev = paras[k]; break; }
  let next: ParaInfo | undefined;
  for (let k = i + 1; k < paras.length; k++) if (!NON_TEXT.includes(paras[k].role)) { next = paras[k]; break; }
  return !!prev && visual.includes(prev.role) && !(next && visual.includes(next.role));
}
