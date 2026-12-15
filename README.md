# planilha

Visualizador de planilhas `.xlsx` no navegador, em TypeScript, desenhado em canvas e com a cara do Excel.
Sem instalar programa, sem servidor: o arquivo é lido e desenhado na própria página.

**Playground:** https://wallacemuylaert.github.io/planilha-web/ (abre com um exemplo; arraste um `.xlsx` para a página para ver o seu).

![Planilha aberta no visualizador](docs/tela.png)

> Projeto em fase inicial (versão 0.x): visualiza e **edita** (digitar, formatar, desfazer, colar, salvar `.xlsx`). Fórmulas e gráficos estão no roteiro abaixo.

## Redimensionar como no Excel

Passe o mouse na divisa entre as letras das colunas (ou entre os números das linhas): o cursor muda.
Arraste para mudar o tamanho. Com **duplo clique** na divisa, a coluna (ou a linha) se ajusta ao conteúdo.

![Cursor de redimensionar na divisa](docs/redimensionar-cursor.png)

Se a coluna fica estreita demais para um número, aparece `###`, como no Excel, em vez de dígitos cortados:

![Coluna estreita mostrando ###](docs/coluna-estreita.png)

## Edição

Com `editavel: true` o visualizador vira um editor básico (por padrão continua só para ver):

- **Selecionar:** clique, arraste, Shift + clique/setas, clique na letra/número para coluna/linha inteira, Ctrl+A. Ctrl+setas pula para a borda dos dados; Home, Ctrl+Home, Ctrl+End, PageUp/PageDown.
- **Digitar:** comece a digitar numa célula (ou F2 / duplo clique). Enter desce, Tab vai à direita, Esc cancela. Números, datas (`01/02/2024`), porcentagens (`25%`) e verdadeiro/falso são entendidos como no Excel; o formato (pt-BR ou en-US) vem da opção `regiao`.
- **Desfazer/refazer:** Ctrl+Z / Ctrl+Y, também na faixa. Colar ou formatar muitas células é um passo só.
- **Copiar, recortar e colar:** Ctrl+C / X / V, com texto separado por tabulações (cola no Excel e vem do Excel).
- **Formatar:** negrito, itálico, sublinhado, tachado, tamanho, cor da fonte e do fundo, alinhamento, quebra de texto, mesclar, bordas e formato do número (moeda, %, data…).
- **Estrutura:** inserir e excluir linhas e colunas; limpar.
- **Salvar:** `salvar()` baixa um `.xlsx` (ou chama `aoSalvar(bytes, nome)`); `exportar()` devolve os bytes. O arquivo gravado abre no Excel/LibreOffice (conferido com openpyxl).

![Edição: seleção de várias células e a faixa de edição](docs/edicao.png)

Limites desta fase (ficam no roteiro): fórmulas digitadas são **guardadas e salvas, mas ainda não calculadas** (a célula mostra `#NOME?`; as fórmulas que já vinham no arquivo mostram o valor salvo); inserir/excluir linhas não reescreve as referências dentro das fórmulas; ao salvar, o que o leitor ainda não entende (gráficos, imagens, formatação condicional, validação de dados) **não é gravado**. Por isso o `salvar` é para planilhas feitas aqui ou simples.

API: `editavel`, `aoAlterar`, `aoSalvar`, `nomeDoArquivo`; métodos `definirCelula`, `colarTexto`, `desfazer`, `refazer`, `salvar`, `exportar`, `selecao`.

## Testes

- `npm test`: 65 testes de lógica (formatos, leitura e gravação do xlsx, edição, histórico, seleção, colar).
- `npm run e2e`: 42 verificações no navegador de verdade (teclado, mouse, área de transferência, faixa, salvar, só leitura, redimensionar, tema). Precisa do `npm run dev` ligado e de `PLAYWRIGHT_CHROMIUM=/caminho/do/chrome`.

## Faixa de ferramentas

Com `faixa: true`, o visualizador mostra uma faixa como a do Excel, com as abas **Início** e **Exibir**:

- **Início:** copiar o conteúdo da célula; ajustar a largura de todas as colunas e a altura de todas as linhas ao conteúdo.
- **Exibir:** zoom (25% a 400%), mostrar ou esconder linhas de grade, cabeçalhos e barra de fórmulas; congelar e descongelar painéis na célula selecionada.

![Faixa de ferramentas, aba Exibir](docs/faixa-exibir.png)

Tudo também está disponível por código: `definirZoom`, `alternarGrade`, `alternarCabecalhos`,
`alternarBarraDeFormula`, `alternarCongelar`, `copiarSelecao`, `ajustarColunas` e `ajustarLinhas`.

## Tema escuro e tela de carregamento

`tema: "claro" | "escuro" | "auto"` (o `auto` segue o sistema). Na faixa, **Exibir → Aparência → Tema escuro** alterna na hora.
No escuro, o texto "automático" do arquivo fica claro, textos de cor escura são clareados até ficarem legíveis, e as
células com fundo colorido mantêm o texto que contrasta com o fundo.

![Tema escuro](docs/tema-escuro.png)

Ao abrir um arquivo aparece uma tela de carregamento (logo, texto e barra), no estilo do oasis-editor, e dá para personalizar:

```ts
new VisualizadorPlanilha(div, {
  carregando: { rotulo: "Abrindo a planilha…", logo: "/meu-logo.svg", classe: "minha-classe", estilo: { background: "#000" } },
});               // carregando: false desliga
v.mostrarCarregando("Baixando…", 0.4); // 0 a 1; sem número, a barra anda sem fim
v.ocultarCarregando();
```

![Tela de carregamento](docs/carregando.png)

## Uso

```ts
import { VisualizadorPlanilha } from "planilha";

const v = new VisualizadorPlanilha(document.getElementById("grade")!);
await v.abrir(await arquivo.arrayBuffer()); // bytes de um .xlsx (assíncrono: mostra o carregamento)
```

Só precisa de uma `div` com altura definida. Opções: `barraDeFormula` e `abas` (ligadas por padrão), `faixa` (desligada por padrão), `tema`, `carregando`,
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
- Faixa de ferramentas (Início e Exibir): zoom, grade, cabeçalhos, barra de fórmulas, congelar painéis, copiar.
- Edição básica: seleção de intervalo, teclado, digitar, desfazer/refazer, copiar/colar, formatação, mesclar, bordas, inserir/excluir linhas e colunas, salvar `.xlsx`.

## Roteiro (ainda não)

- **Fórmulas**: ainda sem motor de cálculo; mostra só o valor salvo no arquivo (planilha gerada por script, sem esse valor, fica com a célula vazia) e as digitadas aparecem como `#NOME?`. É a próxima fase.
- Gráficos, imagens, formatação condicional, sparklines, comentários, hiperlinks, filtros, tabelas dinâmicas.
- Editar pela barra de fórmulas, preencher arrastando a alça, localizar e substituir, ordenar, filtros e as demais abas da faixa (Inserir, Dados, Fórmulas…).
- Ao salvar, preservar o que o leitor ainda não entende (gráficos, imagens, formatação condicional).
- A fonte Calibri não vem com o Linux: lá o texto fica um pouco mais largo e pode ser cortado.
- O desenho no canvas não tem teste automático (leitor, formatos, texto e redimensionamento têm); foi conferido por captura de tela.

## Licença

MIT. Veja `LICENSE` e `NOTICE`. Inspirado no gridcraft (storytold), sem uso do código dele; as marcas
ArtCraft/GridCraft não são usadas aqui.
