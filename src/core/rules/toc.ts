import type { DocxPackage } from '../docx-package';
import type { ParaInfo } from '../classify';
import { normalize } from '../classify';
import type { ConvertOptions, Report } from '../types';
import { W_NS, getPPr, setProp, wEl } from '../xml';
import { registerPart } from '../parts';

const SETTINGS_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml';
const TOC_UPDATE_HINT =
  'O sumário só mostra as páginas certas depois de atualizado no Word: clique nele, aperte F9 e escolha "Atualizar o índice inteiro". Se o Word perguntar ao abrir se deve atualizar os campos, responda Sim (arquivos baixados abrem em Modo Protegido: clique em Habilitar edição antes).';
const AFTER_UPDATE_FIELDS = [
  'hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr', 'attachedSchema',
  'themeFontLang', 'clrSchemeMapping', 'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade',
  'captions', 'readModeInkLockDown', 'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags',
  'decimalSymbol', 'listSeparator',
];

function ensureSettings(pkg: DocxPackage): XMLDocument {
  if (pkg.settings) return pkg.settings;
  pkg.settings = new DOMParser().parseFromString(`<w:settings xmlns:w="${W_NS}"/>`, 'application/xml');
  registerPart(pkg, 'settings.xml', 'settings', SETTINGS_CT);
  return pkg.settings;
}

function setUpdateFields(pkg: DocxPackage): void {
  const settings = ensureSettings(pkg);
  const root = settings.documentElement;
  let el = Array.from(root.children).find((c) => c.localName === 'updateFields');
  if (!el) {
    el = wEl(settings, 'updateFields');
    const ref = Array.from(root.children).find((c) => AFTER_UPDATE_FIELDS.includes(c.localName)) ?? null;
    root.insertBefore(el, ref);
  }
  el.setAttributeNS(W_NS, 'w:val', 'true');
}

function run(doc: XMLDocument, inner: Element): Element {
  const r = wEl(doc, 'r');
  r.appendChild(inner);
  return r;
}

function fldChar(doc: XMLDocument, type: string): Element {
  return run(doc, wEl(doc, 'fldChar', { fldCharType: type }));
}

export const insertToc = async (pkg: DocxPackage, paras: ParaInfo[], opts: ConvertOptions, report: Report): Promise<boolean> => {
  // an existing table of contents keeps its old page numbers until Word refreshes it
  const hasTocField = Array.from(pkg.document.getElementsByTagNameNS(W_NS, 'instrText')).some((i) => /^\s*TOC\b/.test(i.textContent ?? ''));
  if (hasTocField) {
    setUpdateFields(pkg);
    report.attention('toc-update', TOC_UPDATE_HINT);
    return false;
  }
  if (!opts.insertToc || paras.some((x) => x.role === 'toc')) return false;
  const start = paras.find((x) => x.role === 'h1')?.el;
  if (!start) {
    report.attention('toc-not-inserted', 'Não consegui inserir o sumário porque não identifiquei nenhum título numerado');
    return false;
  }
  const doc = pkg.document;
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  let top: Element = start;
  while (top.parentNode && top.parentNode !== body) top = top.parentNode as Element;

  // outline levels so the TOC field finds headings that have no Word heading style
  for (const info of paras) {
    if (info.by !== 'heuristic') continue;
    const m = /^h([1-5])$/.exec(info.role);
    if (m) setProp(getPPr(info.el), 'outlineLvl', { val: String(Number(m[1]) - 1) });
    else if (info.role === 'title-unnumbered' && /^(REFERENCIAS|APENDICE|ANEXO)/.test(normalize(info.text))) {
      setProp(getPPr(info.el), 'outlineLvl', { val: '0' });
    }
  }

  const title = wEl(doc, 'p');
  const tr = wEl(doc, 'r');
  const t = wEl(doc, 't');
  t.textContent = 'SUMÁRIO';
  tr.appendChild(t);
  title.appendChild(tr);

  const field = wEl(doc, 'p');
  field.appendChild(fldChar(doc, 'begin'));
  const instr = wEl(doc, 'instrText');
  instr.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  instr.textContent = ' TOC \\o "1-5" \\h \\z \\u ';
  field.appendChild(run(doc, instr));
  field.appendChild(fldChar(doc, 'separate'));
  const ph = wEl(doc, 't');
  ph.textContent = 'Atualize o campo para ver o sumário.';
  field.appendChild(run(doc, ph));
  field.appendChild(fldChar(doc, 'end'));

  body.insertBefore(title, top);
  body.insertBefore(field, top);
  setUpdateFields(pkg);
  report.fixed('toc-inserted', 'Sumário inserido antes da introdução');
  report.attention('toc-update', TOC_UPDATE_HINT);
  return true;
};
