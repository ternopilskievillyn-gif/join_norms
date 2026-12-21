import JSZip from 'jszip';
import { DocxError } from './types';

export const MAX_BYTES = 25 * 1024 * 1024;

export interface DocxPackage {
  zip: JSZip;
  document: XMLDocument;
  styles: XMLDocument | null;
  footnotes: XMLDocument | null;
  settings: XMLDocument | null;
  contentTypes: XMLDocument;
  documentRels: XMLDocument;
  hasComments: boolean;
}

const PART_PATHS = {
  document: 'word/document.xml',
  styles: 'word/styles.xml',
  footnotes: 'word/footnotes.xml',
  settings: 'word/settings.xml',
  contentTypes: '[Content_Types].xml',
  documentRels: 'word/_rels/document.xml.rels',
} as const;

function hasSequence(data: Uint8Array, seq: Uint8Array): boolean {
  outer: for (let i = 0; i <= data.length - seq.length; i++) {
    for (let j = 0; j < seq.length; j++) if (data[i + j] !== seq[j]) continue outer;
    return true;
  }
  return false;
}

const utf16le = (s: string) => new Uint8Array(Array.from(s).flatMap((c) => [c.charCodeAt(0), 0]));

function parse(xml: string): XMLDocument {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0) throw new DocxError('corrupt');
  return doc;
}

export async function openDocx(input: ArrayBuffer | Uint8Array): Promise<DocxPackage> {
  const data = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (data.length > MAX_BYTES) throw new DocxError('too-large');

  if (data[0] === 0xd0 && data[1] === 0xcf && data[2] === 0x11 && data[3] === 0xe0) {
    throw new DocxError(hasSequence(data, utf16le('EncryptedPackage')) ? 'encrypted' : 'legacy-doc');
  }
  if (data[0] === 0x25 && data[1] === 0x50 && data[2] === 0x44 && data[3] === 0x46) throw new DocxError('not-docx');
  if (!(data[0] === 0x50 && data[1] === 0x4b)) throw new DocxError('corrupt');

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    throw new DocxError('corrupt');
  }
  if (!zip.file(PART_PATHS.document)) throw new DocxError('not-docx');

  const load = async (path: string, required: boolean): Promise<XMLDocument | null> => {
    const f = zip.file(path);
    if (!f) {
      if (required) throw new DocxError('not-docx');
      return null;
    }
    try {
      return parse(await f.async('string'));
    } catch (e) {
      if (e instanceof DocxError) throw e;
      throw new DocxError('corrupt');
    }
  };

  return {
    zip,
    document: (await load(PART_PATHS.document, true))!,
    styles: await load(PART_PATHS.styles, false),
    footnotes: await load(PART_PATHS.footnotes, false),
    settings: await load(PART_PATHS.settings, false),
    contentTypes: (await load(PART_PATHS.contentTypes, true))!,
    documentRels: (await load(PART_PATHS.documentRels, false)) ?? parse(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
    ),
    hasComments: zip.file('word/comments.xml') !== null,
  };
}

export async function saveDocx(pkg: DocxPackage): Promise<Uint8Array> {
  const ser = new XMLSerializer();
  const write = (path: string, doc: XMLDocument | null) => {
    if (!doc) return;
    let xml = ser.serializeToString(doc);
    if (!xml.startsWith('<?xml')) xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml}`;
    pkg.zip.file(path, xml);
  };
  for (const [key, path] of Object.entries(PART_PATHS)) {
    write(path, pkg[key as keyof typeof PART_PATHS]);
  }
  return pkg.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
