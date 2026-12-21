export type DocType = 'tcc' | 'trabalho' | 'relatorio';
export type FontFamily = 'Times New Roman' | 'Arial';

export interface ConvertOptions {
  docType: DocType;
  font: FontFamily;
  insertToc: boolean;
}

export type ErrorCode = 'not-docx' | 'legacy-doc' | 'encrypted' | 'corrupt' | 'too-large';
export const ERROR_CODES: ErrorCode[] = ['not-docx', 'legacy-doc', 'encrypted', 'corrupt', 'too-large'];

export class DocxError extends Error {
  constructor(public code: ErrorCode) {
    super(code);
    this.name = 'DocxError';
  }
}

export interface ReportItem {
  kind: 'fixed' | 'attention';
  code: string;
  message: string;
  count?: number;
}

export class Report {
  items: ReportItem[] = [];
  fixed(code: string, message: string, count?: number): void {
    this.items.push({ kind: 'fixed', code, message, count });
  }
  attention(code: string, message: string, count?: number): void {
    this.items.push({ kind: 'attention', code, message, count });
  }
  has(code: string): boolean {
    return this.items.some((i) => i.code === code);
  }
}
