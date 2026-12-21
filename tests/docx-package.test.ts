import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { openDocx, saveDocx, MAX_BYTES } from '../src/core/docx-package';
import { makeDocx, p } from './helpers/make-docx';

const bytes = (...n: number[]) => new Uint8Array(n);
const utf16 = (s: string) => new Uint8Array(Array.from(s).flatMap((c) => [c.charCodeAt(0), 0]));
const cat = (...a: Uint8Array[]) => { const o = new Uint8Array(a.reduce((s, x) => s + x.length, 0)); let i = 0; for (const x of a) { o.set(x, i); i += x.length; } return o; };

async function code(data: Uint8Array | ArrayBuffer) {
  try { await openDocx(data); } catch (e: any) { return e.code; }
  return 'no-error';
}

describe('openDocx validation', () => {
  it('legacy .doc (CFB header)', async () => {
    expect(await code(cat(bytes(0xd0, 0xcf, 0x11, 0xe0), new Uint8Array(100)))).toBe('legacy-doc');
  });
  it('encrypted docx (CFB with EncryptedPackage)', async () => {
    expect(await code(cat(bytes(0xd0, 0xcf, 0x11, 0xe0), new Uint8Array(20), utf16('EncryptedPackage')))).toBe('encrypted');
  });
  it('pdf renamed', async () => {
    expect(await code(new TextEncoder().encode('%PDF-1.7 ...'))).toBe('not-docx');
  });
  it('zip without word/document.xml (odt-like)', async () => {
    const z = new JSZip(); z.file('mimetype', 'application/vnd.oasis.opendocument.text');
    expect(await code(await z.generateAsync({ type: 'uint8array' }))).toBe('not-docx');
  });
  it('random bytes are corrupt', async () => {
    expect(await code(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]))).toBe('corrupt');
  });
  it('truncated zip is corrupt', async () => {
    const d = await makeDocx(p('x'));
    expect(await code(d.slice(0, Math.floor(d.length / 2)))).toBe('corrupt');
  });
  it('over MAX_BYTES is too-large before parsing', async () => {
    expect(await code(new Uint8Array(MAX_BYTES + 1))).toBe('too-large');
  });
});

describe('openDocx / saveDocx', () => {
  it('loads optional parts as null and detects comments', async () => {
    const a = await openDocx(await makeDocx(p('x')));
    expect(a.styles).toBeNull(); expect(a.footnotes).toBeNull(); expect(a.hasComments).toBe(false);
    const b = await openDocx(await makeDocx(p('x'), { comments: true, styles: '<w:docDefaults/>' }));
    expect(b.hasComments).toBe(true); expect(b.styles).not.toBeNull();
  });
  it('round-trips and preserves extra binary parts byte for byte', async () => {
    const d = await makeDocx(p('x'));
    const z = await JSZip.loadAsync(d);
    const png = new Uint8Array([137, 80, 78, 71, 0, 255, 1, 2]);
    z.file('word/media/a.png', png);
    const withPng = await z.generateAsync({ type: 'uint8array' });
    const out = await saveDocx(await openDocx(withPng));
    const re = await JSZip.loadAsync(out);
    expect(new Uint8Array(await re.file('word/media/a.png')!.async('uint8array'))).toEqual(png);
    await openDocx(out);
  });
});
