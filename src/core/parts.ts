import type { DocxPackage } from './docx-package';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const REL_TYPE_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

/** Registers `word/<name>` in document.xml.rels and [Content_Types].xml; returns the new relationship id. */
export function registerPart(pkg: DocxPackage, name: string, relType: string, contentType: string): string {
  const rels = Array.from(pkg.documentRels.getElementsByTagNameNS(REL_NS, 'Relationship'));
  const maxId = rels.reduce((m, r) => Math.max(m, parseInt((r.getAttribute('Id') ?? '').replace(/\D/g, ''), 10) || 0), 0);
  const rid = `rId${maxId + 1}`;
  const rel = pkg.documentRels.createElementNS(REL_NS, 'Relationship');
  rel.setAttribute('Id', rid);
  rel.setAttribute('Type', REL_TYPE_BASE + relType);
  rel.setAttribute('Target', name);
  pkg.documentRels.documentElement.appendChild(rel);
  const ov = pkg.contentTypes.createElementNS(CT_NS, 'Override');
  ov.setAttribute('PartName', `/word/${name}`);
  ov.setAttribute('ContentType', contentType);
  pkg.contentTypes.documentElement.appendChild(ov);
  return rid;
}
