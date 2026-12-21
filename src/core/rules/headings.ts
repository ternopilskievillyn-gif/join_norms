import type { Role } from '../classify';
import { getPPr, getRPr, runsOf, setProp, snapshot } from '../xml';
import type { Rule } from './layout';

interface Style { caps: boolean; bold: boolean; italic: boolean }

const STYLES: Partial<Record<Role, Style>> = {
  h1: { caps: true, bold: true, italic: false },
  h2: { caps: true, bold: false, italic: false },
  h3: { caps: false, bold: true, italic: false },
  h4: { caps: false, bold: false, italic: true },
  h5: { caps: false, bold: false, italic: false },
  'title-unnumbered': { caps: true, bold: true, italic: false },
};

const flag = (on: boolean): Record<string, string> => (on ? {} : { val: '0' });

export const applyHeadings: Rule = (_pkg, paras, _opts, report) => {
  let changed = 0;
  let heuristic = 0;
  for (const info of paras) {
    const st = STYLES[info.role];
    if (!st) continue;
    if (info.by === 'heuristic') heuristic++;
    const ppr = getPPr(info.el);
    const before = snapshot(info.el);
    setProp(ppr, 'keepNext', {});
    setProp(ppr, 'pageBreakBefore', info.role === 'h1' || info.role === 'title-unnumbered' ? {} : null);
    setProp(ppr, 'spacing', { line: '360', lineRule: 'auto', before: info.role === 'h1' || info.role === 'title-unnumbered' ? '0' : '360', after: '360' });
    setProp(ppr, 'ind', { left: '0', firstLine: '0' });
    setProp(ppr, 'jc', { val: info.role === 'title-unnumbered' ? 'center' : 'left' });
    for (const run of runsOf(info.el)) {
      const rPr = getRPr(run);
      setProp(rPr, 'caps', flag(st.caps));
      setProp(rPr, 'b', flag(st.bold));
      setProp(rPr, 'bCs', flag(st.bold));
      setProp(rPr, 'i', flag(st.italic));
      setProp(rPr, 'iCs', flag(st.italic));
    }
    if (snapshot(info.el) !== before) changed++;
  }
  if (changed) report.fixed('headings', 'Títulos e seções formatados (maiúsculas, negrito, alinhamento e quebra de página)', changed);
  if (heuristic) report.attention('heading-heuristic', 'Títulos detectados pelo texto, não por estilo do Word; confira se estão corretos', heuristic);
};
