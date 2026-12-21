# Join Norms

Envie um documento do Word (`.docx`) e baixe-o formatado nas normas da ABNT, junto com um relatório do que foi corrigido e do que ainda precisa da sua atenção.

Feito para TCC, trabalhos acadêmicos e relatórios. A interface é em tons de marrom; o documento gerado segue o padrão ABNT (texto preto sobre fundo branco).

## Privacidade

Tudo roda no navegador. O arquivo não é enviado a nenhum servidor e nada é armazenado.

## O que ele faz

- **Página:** A4, margens de 3 cm (superior e esquerda) e 2 cm (inferior e direita).
- **Texto:** Times New Roman ou Arial 12, espaçamento 1,5, justificado, recuo de 1,25 cm na primeira linha.
- **Títulos:** numeração e hierarquia (maiúsculas, negrito, tamanhos) conforme o nível; títulos sem número (resumo, referências etc.) centralizados.
- **Blocos especiais:** citações longas (recuo de 4 cm, fonte 10, espaçamento simples), legendas, fontes, referências e tabelas.
- **Numeração de páginas:** contínua, no canto superior direito, a partir da primeira página de texto.
- **Sumário:** insere um quando não existe e preenche os números de página. Em sumários que já existem, recoloca os números certos e reconecta entradas que perderam o vínculo com o título.
- **Páginas em branco:** remove linhas vazias que empurram o texto para uma página em branco.
- **Capa e folha de rosto:** não são alteradas (incluindo as feitas com caixas de texto), apenas verificadas.
- **Relatório:** lista o que foi corrigido e o que precisa de conferência manual.

## Limites

- Só `.docx`, até 25 MB. `.doc`, PDF e `.odt` precisam ser salvos como `.docx` no Word.
- Os números de página do sumário são calculados pelo próprio app, simulando a paginação do Word. Podem errar por uma página em documentos complexos ou com notas de rodapé. Para conferir, clique no sumário no Word e aperte F9.
- Capa e folha de rosto não são geradas.
- Não gera PDF: abra o `.docx` convertido no Word e use "Salvar como PDF".
- Títulos, citações longas e legendas sem estilo do Word são detectados pelo texto e listados no relatório para conferência.
- A pré-visualização no site pode mostrar capas feitas com caixas de texto empilhadas; o arquivo baixado fica correto no Word.

## Desenvolvimento

Vite + TypeScript, JSZip para ler e gravar o `.docx`, docx-preview para a pré-visualização e Vitest para os testes.

```bash
npm install
npm run dev      # servidor local
npm test         # testes
npm run build    # gera dist/
```

A conversão edita o XML do documento (nunca reescreve o texto). Código principal em `src/core/` (classificação dos parágrafos, regras de formatação e simulador de paginação em `src/core/layout/`). Desenho e plano em `docs/superpowers/`.

## Publicar no Firebase Hosting

```bash
npm install -g firebase-tools
firebase login
firebase init hosting     # public directory: dist; não reescrever index.html
npm run build
firebase deploy --only hosting
```

O plano gratuito (Spark) basta; não há Cloud Functions.
