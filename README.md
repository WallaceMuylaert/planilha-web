# planilha

Visualizador (e, no futuro, editor) de planilhas `.xlsx` no navegador, em TypeScript, desenhado em canvas.
Meta: ser o mais fiel possível ao Excel, sem instalar programa.

> Projeto separado do Levi e do oasis-editor. Inspirado no gridcraft (Rust), de storytold, licença MIT ou
> Apache-2.0. Ainda não há código copiado de lá: se algum trecho for portado, manter o aviso de licença.
> Nome e logotipo do ArtCraft não entram na licença: não usar.

## Uso

```ts
import { VisualizadorPlanilha } from "planilha";
const v = new VisualizadorPlanilha(document.getElementById("grade")!);
v.abrir(await arquivo.arrayBuffer());
```

`npm run dev` abre a demo (escolha um .xlsx). `npm test` e `npm run typecheck` conferem.

## Já funciona (leitura)

- Abas (as ocultas ficam de fora), células, texto rico, números, booleanos e erros.
- Formatos numéricos do Excel: geral, milhar, casas decimais, %, moeda, seções (positivo;negativo;zero), datas e horas. Região pt-BR ou en-US.
- Estilo: fonte, tamanho, negrito, itálico, sublinhado, tachado, cor, fundo (inclusive cores de tema e tint), bordas, alinhamento, quebra de texto.
- Larguras de coluna, alturas de linha, linhas e colunas ocultas, mesclagens, painéis congelados, grade ligada/desligada.
- Rolagem nativa, texto que se espalha pelas células vazias, seleção com endereço e conteúdo.

## Ainda não

- **Fórmulas**: mostra só o valor salvo no arquivo (arquivo gerado por script sem cache fica com a célula vazia).
- Gráficos, imagens, formatação condicional, sparklines, comentários, hiperlinks, filtros, tabelas dinâmicas.
- Edição, copiar/colar, teclado (setas), zoom, seleção de intervalo.
- Fonte Calibri não vem com o navegador no Linux: o texto fica um pouco mais largo e pode ser cortado.
- Teste automático do canvas (só o leitor e os formatos têm teste; o desenho foi conferido por captura de tela).
