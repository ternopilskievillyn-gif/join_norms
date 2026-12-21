export function outputName(original: string): string {
  const base = original.replace(/\.docx$/i, '').replace(/[\\/:*?"<>|]/g, '_').trim();
  return `${base || 'documento'}_ABNT.docx`;
}
