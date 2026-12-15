# planilha

Visualizador de planilhas `.xlsx` no navegador, em TypeScript, desenhado em canvas e com a cara do Excel.
Sem instalar programa, sem servidor: o arquivo é lido e desenhado na própria página.

**Playground:** https://wallacemuylaert.github.io/planilha-web/ (arraste um `.xlsx` para a página ou use o exemplo).

![Planilha aberta no visualizador](docs/tela.png)

> Projeto em fase inicial (versão 0.x): hoje é um **visualizador**. Edição, fórmulas e gráficos estão no roteiro abaixo.

## Redimensionar como no Excel

Passe o mouse na divisa entre as letras das colunas (ou entre os números das linhas): o cursor muda.
Arraste para mudar o tamanho. Com **duplo clique** na divisa, a coluna (ou a linha) se ajusta ao conteúdo.

![Cursor de redimensionar na divisa](docs/redimensionar-cursor.png)

Se a coluna fica estreita demais para um número, aparece `###`, como no Excel, em vez de dígitos cortados:

![Coluna estreita mostrando ###](docs/coluna-estreita.png)

## Uso

```ts
import { VisualizadorPlanilha } from "planilha";

const v = new VisualizadorPlanilha(document.getElementById("grade")!);
v.abrir(await arquivo.arrayBuffer()); // bytes de um .xlsx
```

Só precisa de uma `div` com altura definida. Opções: `barraDeFormula` e `abas` (ambas ligadas por padrão),
`regiao` (`PT_BR` ou `EN_US`, para separador decimal, meses e dias) e `maxCelulas`.

Para só ler os dados, sem tela: `lerXlsx(bytes)` devolve as abas, as células (valor e texto já formatado) e os estilos.

## Desenvolvimento

```bash
npm install
npm run dev        # playground local
npm test           # testes
npm run typecheck
npm run build:demo # gera ./site (o que vai para o GitHub Pages)
```

O playground é publicado pelo GitHub Actions a cada push na `main` (`.github/workflows/pages.yml`).
Para ligar: no repositório, **Settings → Pages → Source: GitHub Actions**.

## O que já funciona

- Abas (as ocultas ficam de fora), texto, números, datas, booleanos e erros.
- Formatos numéricos do Excel: geral, milhar, casas decimais, %, moeda, seções (positivo;negativo;zero), datas e horas.
- Estilo: fonte, tamanho, negrito, itálico, sublinhado, tachado, cor, fundo (inclusive cores de tema), bordas, alinhamento, quebra de texto.
- Larguras, alturas, linhas e colunas ocultas, mesclagens, painéis congelados, grade ligada/desligada.
- Rolagem, texto que se espalha pelas células vazias, seleção com endereço e conteúdo.
- Redimensionar colunas e linhas, com ajuste automático por duplo clique.

## Roteiro (ainda não)

- **Fórmulas**: mostra só o valor salvo no arquivo. Planilha gerada por script, sem esse valor, fica com a célula vazia.
- Gráficos, imagens, formatação condicional, sparklines, comentários, hiperlinks, filtros, tabelas dinâmicas.
- Edição, copiar/colar, teclado (setas), zoom, seleção de intervalo.
- A fonte Calibri não vem com o Linux: lá o texto fica um pouco mais largo e pode ser cortado.
- O desenho no canvas não tem teste automático (leitor, formatos, texto e redimensionamento têm); foi conferido por captura de tela.

## Licença

MIT. Veja `LICENSE` e `NOTICE`. Inspirado no gridcraft (storytold), sem uso do código dele; as marcas
ArtCraft/GridCraft não são usadas aqui.
