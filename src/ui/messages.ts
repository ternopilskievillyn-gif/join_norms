import type { ErrorCode } from '../core/types';

const MESSAGES: Record<ErrorCode, string> = {
  'not-docx': 'Este arquivo não é um documento do Word (.docx). Abra-o no Word, escolha "Salvar como" e selecione "Documento do Word (.docx)".',
  'legacy-doc': 'Este é um arquivo antigo do Word (.doc). Abra-o no Word, escolha "Salvar como" e selecione "Documento do Word (.docx)".',
  encrypted: 'Este documento está protegido por senha. Remova a senha no Word e envie novamente.',
  corrupt: 'Não consegui abrir este arquivo; ele parece estar danificado. Tente abri-lo no Word e salvá-lo de novo como .docx.',
  'too-large': 'O arquivo é maior que 25 MB. Reduza o tamanho das imagens e tente novamente.',
};

export const errorMessage = (code: ErrorCode): string => MESSAGES[code];
export const UNKNOWN_ERROR = 'Algo deu errado ao converter o documento. Tente novamente ou use outro arquivo.';
