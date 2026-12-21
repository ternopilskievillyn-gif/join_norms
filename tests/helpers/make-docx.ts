import JSZip from 'jszip';
import { W_NS } from '../../src/core/xml';

export function parseXml(xml: string): XMLDocument {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** One paragraph with a single run. pPr/rPr are inner XML (without the wrapper tags). */
export function p(text: string, pPr = '', rPr = ''): string {
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`;
}

export interface Extras {
  styles?: string;
  footnotes?: string;
  comments?: boolean;
  headers?: Record<string, string>;
  footers?: Record<string, string>;
  sectPr?: string;
}

export async function makeDocx(bodyXml: string, extras: Extras = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  const ns = `xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const sect = extras.sectPr ?? '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  zip.file('word/document.xml', `${head}<w:document ${ns}><w:body>${bodyXml}${sect}</w:body></w:document>`);

  let overrides = '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>';
  let rels = '';
  let n = 1;
  const addPart = (path: string, ct: string, relType: string, xml: string) => {
    zip.file(`word/${path}`, xml);
    overrides += `<Override PartName="/word/${path}" ContentType="${ct}"/>`;
    rels += `<Relationship Id="rId${n++}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${relType}" Target="${path}"/>`;
  };
  if (extras.styles) addPart('styles.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml', 'styles', `${head}<w:styles ${ns}>${extras.styles}</w:styles>`);
  if (extras.footnotes) addPart('footnotes.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml', 'footnotes', `${head}<w:footnotes ${ns}>${extras.footnotes}</w:footnotes>`);
  if (extras.comments) addPart('comments.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml', 'comments', `${head}<w:comments ${ns}/>`);
  for (const [name, inner] of Object.entries(extras.headers ?? {})) {
    addPart(name, 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml', 'header', `${head}<w:hdr ${ns}>${inner}</w:hdr>`);
  }

  for (const [name, inner] of Object.entries(extras.footers ?? {})) {
    addPart(name, 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml', 'footer', `${head}<w:ftr ${ns}>${inner}</w:ftr>`);
  }

  zip.file('[Content_Types].xml', `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${overrides}</Types>`);
  zip.file('_rels/.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`);
  return zip.generateAsync({ type: 'uint8array' });
}
