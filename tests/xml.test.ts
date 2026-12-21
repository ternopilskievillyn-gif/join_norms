import { describe, it, expect } from 'vitest';
import { W_NS, setProp, paragraphs, textOf } from '../src/core/xml';
import { parseXml } from './helpers/make-docx';

const doc = (inner: string) =>
  parseXml(`<w:document xmlns:w="${W_NS}"><w:body>${inner}</w:body></w:document>`);

describe('setProp', () => {
  it('inserts ind between spacing and jc (schema order)', () => {
    const d = doc('<w:p><w:pPr><w:spacing w:line="240"/><w:jc w:val="left"/></w:pPr></w:p>');
    const ppr = d.getElementsByTagNameNS(W_NS, 'pPr')[0];
    setProp(ppr, 'ind', { firstLine: '709' });
    const names = Array.from(ppr.children).map((c) => c.localName);
    expect(names).toEqual(['spacing', 'ind', 'jc']);
  });
  it('removes with null', () => {
    const d = doc('<w:p><w:pPr><w:jc w:val="left"/></w:pPr></w:p>');
    const ppr = d.getElementsByTagNameNS(W_NS, 'pPr')[0];
    setProp(ppr, 'jc', null);
    expect(ppr.children.length).toBe(0);
  });
  it('replaces instead of duplicating', () => {
    const d = doc('<w:p><w:pPr><w:jc w:val="left"/></w:pPr></w:p>');
    const ppr = d.getElementsByTagNameNS(W_NS, 'pPr')[0];
    setProp(ppr, 'jc', { val: 'both' });
    setProp(ppr, 'jc', { val: 'both' });
    expect(ppr.getElementsByTagNameNS(W_NS, 'jc').length).toBe(1);
    expect(ppr.firstElementChild!.getAttributeNS(W_NS, 'val')).toBe('both');
  });
});

describe('paragraph helpers', () => {
  it('lists paragraphs and concatenates text', () => {
    const d = doc('<w:p><w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r></w:p><w:p/>');
    const ps = paragraphs(d);
    expect(ps.length).toBe(2);
    expect(textOf(ps[0])).toBe('AB');
  });
});
