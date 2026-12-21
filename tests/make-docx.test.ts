import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { makeDocx, p, parseXml } from './helpers/make-docx';

describe('makeDocx', () => {
  it('produces a zip with the required docx parts and the body text', async () => {
    const data = await makeDocx(p('Olá'));
    const zip = await JSZip.loadAsync(data);
    expect(zip.file('[Content_Types].xml')).not.toBeNull();
    expect(zip.file('word/_rels/document.xml.rels')).not.toBeNull();
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('Olá');
    expect(parseXml(xml).getElementsByTagName('parsererror').length).toBe(0);
  });
});
