import { describe, it, expect } from 'vitest';
import { outputName } from '../src/core/filename';

describe('outputName', () => {
  it.each([
    ['relatório final.docx', 'relatório final_ABNT.docx'],
    ['TCC.DOCX', 'TCC_ABNT.docx'],
    ['a.b.docx', 'a.b_ABNT.docx'],
    ['semextensao', 'semextensao_ABNT.docx'],
    ['.docx', 'documento_ABNT.docx'],
    ['a/b:c.docx', 'a_b_c_ABNT.docx'],
  ])('%s -> %s', (input, expected) => {
    expect(outputName(input)).toBe(expected);
  });
});
