# Conversor ABNT — Design

Data: 2026-12-21 · Status: aguardando aprovação

## 1. Intenção

Um site aberto a qualquer pessoa em que se envia um documento Word (`.docx`) — TCC, trabalho de disciplina, relatório, artigo etc. — e se baixa o mesmo documento com a formatação corrigida segundo as normas da ABNT, junto com um relatório do que foi corrigido e do que precisa de atenção humana.

**Por quê:** formatar na ABNT é trabalhoso e cheio de detalhes pequenos (margens, recuos, numeração, citações longas, legendas). A pessoa quer o documento pronto sem refazer tudo à mão.

## 2. Objetivos, não-objetivos, anti-objetivos

**Objetivos (fase 1)**
- Receber `.docx`, devolver `.docx` corrigido (`nome_ABNT.docx`).
- Corrigir automaticamente tudo que é determinístico (ver §5).
- Relatório claro: "corrigido automaticamente" × "precisa da sua atenção".
- Pré-visualização antes do download.
- Interface em tons de marrom, em português.

**Não-objetivos (fase 1)**
- PDF de saída (fase 2, ver §6).
- Entrada em PDF, `.doc`, `.odt`, Google Docs (mensagem pedindo para salvar como `.docx`).
- Gerar capa e folha de rosto a partir de formulário (ideia futura; na fase 1 só se detecta a ausência).
- Reescrever referências ou citações; checar conteúdo.
- Contas de usuário, histórico, armazenamento de documentos.

**Anti-objetivos (seria falha mesmo "funcionando")**
- Perder ou alterar o *texto* do documento, ou corromper o arquivo (imagens, tabelas, equações, notas de rodapé devem sobreviver).
- Adivinhar em silêncio: toda decisão por heurística aparece no relatório.
- Enviar o documento do usuário para qualquer servidor na fase 1.

## 3. Restrições

- Hospedagem: Firebase Hosting, plano gratuito (Spark). Sem Cloud Functions na fase 1.
- Nenhum armazenamento de documentos; nada de upload. Processamento 100% no navegador.
- Tema do **sistema** em marrom; o **documento gerado** segue a ABNT (texto preto, fundo branco).

## 4. Abordagens consideradas

| | Descrição | Prós | Contras |
|---|---|---|---|
| A | Tudo no navegador | Grátis, privado, sem servidor | Sem PDF fiel |
| B | Servidor (Cloud Functions) | PDF via LibreOffice | Plano pago (Blaze), documento passa pelo servidor, mais complexo |
| **C (escolhida)** | A primeiro; PDF no servidor depois, só se fizer falta | Entrega rápida e privada; arquitetura não impede o PDF | PDF só na fase 2 |

**Dentro de A**, alternativa descartada: regenerar o documento do zero (ex.: com a lib `docx`). Perderia imagens, tabelas, equações e estilos do autor. Escolhido: **editar o XML do próprio `.docx`** (um `.docx` é um zip de XML), preservando o conteúdo e alterando só a formatação.

## 5. Como funciona

**Fluxo:** escolher tipo de documento → soltar o `.docx` → processar → ver pré-visualização + relatório → baixar.

**Tipo de documento** (lista simples, padrão "Trabalho acadêmico / TCC"): muda só quais elementos pré-textuais são esperados no relatório (capa, folha de rosto, resumo, sumário...). Relatório e trabalho de disciplina esperam menos itens que TCC.

**Correções automáticas (regras ABNT NBR 14724, 6024, 10520, 6023, 6027):**
- Papel A4; margens: superior e esquerda 3 cm, inferior e direita 2 cm.
- Fonte única (Times New Roman ou Arial, escolha do usuário), tamanho 12, cor preta.
- Corpo: espaçamento 1,5, justificado, recuo de primeira linha 1,25 cm.
- Títulos: seção primária em maiúsculas e negrito; secundária, terciária etc. com destaque gradual; numeração alinhada à esquerda; elementos sem numeração (resumo, sumário, referências, apêndices, anexos) centralizados, negrito, maiúsculas.
- Citações longas (> 3 linhas): recuo de 4 cm, fonte 10, espaçamento simples, sem aspas.
- Notas de rodapé, legendas, fontes de figuras/tabelas: fonte 10, espaçamento simples.
- Legendas de figuras e tabelas acima do elemento; fonte da imagem/tabela abaixo.
- Referências: alinhadas à esquerda, espaçamento simples, uma linha em branco entre elas.
- Numeração de páginas no canto superior direito, visível a partir da primeira página de texto.

**Detecção (como o sistema sabe o que é o quê):**
1. Prioriza estilos do Word (Título 1/2/3, Citação, Legenda).
2. Se o documento não usa estilos, recorre a heurísticas (linha curta em maiúsculas/negrito, começo "1.", "1.1"; texto começando com "Figura N", "Tabela N"; parágrafo já recuado ≥ 2 cm para citação longa).
3. **Tudo que vier de heurística entra no relatório** como "detectado como X — confira".

**Só sinaliza no relatório (não corrige):** ausência de capa, folha de rosto, sumário ou resumo; referências com formato duvidoso; documento com revisões rastreadas ou comentários; seções não identificadas.

**Sumário:** se ausente, o relatório avisa e oferece inserir um campo de sumário do Word (o Word o atualiza ao abrir).

**Arquivos inválidos:** `.doc`, `.odt`, `.pdf`, protegido por senha ou corrompido → mensagem clara, nada processado. Limite de tamanho 25 MB.

## 6. Fase 2 (fora do plano atual)

PDF: uma Cloud Function converte o `.docx` já corrigido com LibreOffice, apaga o arquivo logo após responder e exige o plano Blaze. Decidir apenas depois de a fase 1 estar em uso.

## 7. Tela (esboço)

```
┌──────────────────────────────────────────────┐
│  [logo]  Conversor ABNT                      │  fundo creme
├──────────────────────────────────────────────┤
│  Seu documento, nas normas da ABNT.          │
│                                              │
│  Tipo: [TCC / Trabalho ▾]  Fonte: [Times ▾]  │
│  ┌────────────────────────────────────────┐  │
│  │  Solte seu .docx aqui ou clique        │  │  borda tracejada
│  │  Seu arquivo não sai do seu computador │  │  caramelo
│  └────────────────────────────────────────┘  │
├──────────────────────────────────────────────┤
│  Pré-visualização   │  Relatório             │
│  ┌─────────────┐    │  ✔ Margens ajustadas   │
│  │ página      │    │  ✔ Fonte 12, 1,5       │
│  └─────────────┘    │  ⚠ Sem sumário         │
│                     │  ⚠ Título detectado… │
│            [ Baixar nome_ABNT.docx ]         │
└──────────────────────────────────────────────┘
```

**Paleta (minha proposta):** espresso `#2B1D14` (texto), café `#6F4E37` (botões, cabeçalho), caramelo `#B07A4A` (destaques), areia `#E8D9C5` (bordas), creme `#F6EFE6` (fundo). Títulos em serifa de caráter; texto em sans limpa. Avisos em âmbar, sucesso em verde-oliva, ambos dessaturados para combinar.

## 8. Escolhas técnicas (minhas, não discutidas)

- Vite + TypeScript, sem framework de interface (a tela é pequena).
- JSZip para abrir/gravar o `.docx`; manipulação do XML com DOMParser.
- `docx-preview` para a pré-visualização.
- Vitest para testes das regras, com `.docx` de exemplo.
- Firebase Hosting para publicar (config incluída; o deploy fica com você).
- Interface em português; sem analytics nem rastreadores.

## 9. Fica para quem constrói

Detalhes finos das regras (ex.: formato exato dos títulos quaternários e quinários, caso de seções com quebra de página, numeração de páginas com seções do Word), nomes de arquivos e estrutura de pastas, textos das mensagens.
