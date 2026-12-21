import JSZip from 'jszip';
import { p, makeDocx, type Extras } from './make-docx';

const B = '<w:b/>';
const LONG = 'Esta é uma citação longa que ultrapassa três linhas de texto e deve receber o recuo de quatro centímetros da margem esquerda. '.repeat(3);

export const tccBody = (): string =>
  p('UNIVERSIDADE FEDERAL DE EXEMPLO', '<w:jc w:val="center"/>') +
  p('Fulano de Tal', '<w:jc w:val="center"/>') +
  p('A importância do formato', '<w:jc w:val="center"/>', B) +
  p('Trabalho de Conclusão de Curso apresentado ao curso de Exemplo.') +
  p('Resumo', '', B) + p('Este trabalho trata de formatação.') +
  p('Sumário', '', B) +
  p('1 Introdução', '', B) +
  p('Texto da introdução com nota.', '<w:jc w:val="left"/>', '<w:color w:val="FF0000"/><w:sz w:val="28"/>') +
  p('1.1 Contexto', '', B) +
  p(LONG, '<w:ind w:left="2268"/>') +
  p('Tabela 1 – Dados') +
  `<w:tbl><w:tr><w:tc>${p('célula A')}</w:tc><w:tc>${p('célula B')}</w:tc></w:tr></w:tbl>` +
  p('Fonte: autor (2024).') +
  p('REFERÊNCIAS', '', B) +
  p('SILVA, A. Livro de exemplo. São Paulo: Editora, 2020.', '<w:jc w:val="both"/>') +
  p('SOUZA, B. Outro livro. Rio de Janeiro: Editora, 2019.');

export const tccExtras = (): Extras => ({
  footnotes: `<w:footnote w:id="1">${p('Nota de rodapé de exemplo.')}</w:footnote>`,
  styles: '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
});

export const makeTcc = (): Promise<Uint8Array> => makeDocx(tccBody(), tccExtras());

export async function withPng(docx: Uint8Array): Promise<Uint8Array> {
  const z = await JSZip.loadAsync(docx);
  z.file('word/media/a.png', new Uint8Array([137, 80, 78, 71, 1, 2, 3]));
  return z.generateAsync({ type: 'uint8array' });
}
