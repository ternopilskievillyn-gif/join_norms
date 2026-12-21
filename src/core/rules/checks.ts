import { normalize } from '../classify';
import { W_NS } from '../xml';
import type { DocType } from '../types';
import type { Rule } from './layout';

const EXPECTED: Record<DocType, string[]> = {
  tcc: ['capa', 'folha-rosto', 'resumo', 'sumario', 'referencias'],
  trabalho: ['capa', 'folha-rosto', 'sumario', 'referencias'],
  relatorio: ['capa', 'sumario', 'referencias'],
};

const LABEL: Record<string, string> = {
  capa: 'capa',
  'folha-rosto': 'folha de rosto',
  resumo: 'resumo',
  sumario: 'sumário',
  referencias: 'referências',
};

export const checkCompleteness: Rule = (pkg, paras, opts, report) => {
  const cover = paras.filter((x) => x.role === 'cover');
  const coverText = normalize(cover.map((x) => x.text).join(' '));
  const titles = new Set(paras.filter((x) => x.role === 'title-unnumbered').map((x) => normalize(x.text)));
  const present: Record<string, boolean> = {
    capa: cover.filter((x) => x.text.length > 0).length >= 3,
    'folha-rosto': /APRESENTAD|TRABALHO DE CONCLUSAO/.test(coverText),
    resumo: titles.has('RESUMO'),
    sumario: titles.has('SUMARIO') || paras.some((x) => x.role === 'toc'),
    referencias: titles.has('REFERENCIAS'),
  };
  for (const item of EXPECTED[opts.docType]) {
    if (!present[item]) report.attention(`missing-${item}`, `Não encontrei ${LABEL[item]}; este tipo de documento normalmente precisa dela`);
  }

  const hasHeadings = paras.some((x) => /^h[1-5]$/.test(x.role) || x.role === 'title-unnumbered');
  if (!hasHeadings) report.attention('no-headings', 'Não identifiquei nenhum título no documento; os títulos ficam sem a formatação ABNT');

  const d = pkg.document;
  if (d.getElementsByTagNameNS(W_NS, 'ins').length + d.getElementsByTagNameNS(W_NS, 'del').length > 0) {
    report.attention('tracked-changes', 'O documento tem alterações rastreadas (revisões) não resolvidas; aceite ou rejeite antes de entregar');
  }
  if (d.getElementsByTagNameNS(W_NS, 'txbxContent').length > 0) {
    report.attention(
      'textbox-kept',
      'Capa ou folha de rosto feitas com caixas de texto foram mantidas como estão. A pré-visualização pode mostrá-las empilhadas ou sobrepostas; confira no Word.',
    );
  }
  if (pkg.hasComments) report.attention('comments', 'O documento tem comentários; remova-os antes de entregar');
};
