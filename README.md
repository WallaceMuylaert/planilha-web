# U2 Sheet

**U2** (pacote `u2-sheet`): visualizador e editor de planilhas no navegador, em TypeScript, desenhado em canvas e com a cara do Excel.
Sem instalar programa, sem servidor: o arquivo é lido e desenhado na própria página. Código aberto (MIT).

**Playground:** https://wallacemuylaert.github.io/u2-sheet/ (abre com um exemplo; arraste um arquivo de planilha para a página para ver o seu).

![Planilha aberta no visualizador](docs/tela.png)

> Versão 0.x. Visualiza e **edita**: digitar, fórmulas, formatar, gráficos, imagens, tabelas, validação de dados, notas, links, filtro, classificação, impressão e salvar `.xlsx`. Os formatos que abre estão em [Formatos](#formatos-que-abre).

## Sumário

[Uso](#uso) · [Edição](#edição) · [Fórmulas](#fórmulas) · [Tabelas, validação, notas e links](#tabelas-validação-notas-e-links) · [Gráficos e imagens](#gráficos-e-imagens) · [Imprimir e PDF](#imprimir-e-pdf) · [Formatos](#formatos-que-abre) · [Arquivos grandes](#arquivos-grandes-e-desempenho) · [Celular e acessibilidade](#celular-e-acessibilidade) · [Faixa, tema e carregamento](#faixa-de-ferramentas-tema-e-tela-de-carregamento) · [API](#api) · [Desenvolvimento](#desenvolvimento) · [Limites](#o-que-ainda-não-tem)

## Instalação

```bash
npm install u2-sheet
```

Pacote ESM com tipos; a única dependência é o `fflate`. A tela precisa de um navegador. A leitura e a gravação (`lerArquivo`, `escreverXlsx`) também rodam no Node 18+.

## Uso

```ts
import { VisualizadorPlanilha } from "u2-sheet";

const v = new VisualizadorPlanilha(document.getElementById("grade")!);
await v.abrir(await arquivo.arrayBuffer(), arquivo.name); // assíncrono: mostra o carregamento
```

Só precisa de uma `div` com altura definida. Para editar:

```ts
const v = new VisualizadorPlanilha(div, {
  editavel: true,
  faixa: true,
  nomeDoArquivo: "vendas.xlsx",
  autor: "Maria",                                  // autor das notas novas
  aoAlterar: () => marcarComoNaoSalvo(),
  aoSalvar: (bytes, nome) => enviar(bytes, nome),  // sem isso, o navegador baixa o arquivo
  aoAbrirLink: (url) => abrirNoMeuApp(url),        // sem isso, abre numa nova aba
});
```

Ao tirar da tela, chame `v.destruir()`. Para só ler os dados, sem tela: `lerArquivo(bytes, { nome })` devolve as abas, as células (valor e texto já formatado) e os estilos.

### Opções

| Opção | Para que serve | Padrão |
| --- | --- | --- |
| `editavel` | permite editar | `false` (só visualiza) |
| `faixa` | faixa de ferramentas no alto | `false` |
| `barraDeFormula`, `abas` | barra de fórmula e abas embaixo | `true` |
| `tema` | `"claro"`, `"escuro"` ou `"auto"` (segue o sistema) | `"claro"` |
| `carregando` | tela de carregamento; `false` desliga, objeto personaliza | ligada |
| `regiao` | `PT_BR` ou `EN_US` (decimal, separador, meses e dias) | `PT_BR` |
| `maxCelulas` | teto de células lidas por aba | 2 milhões |
| `fontesDaWeb` | baixa fontes gratuitas que faltarem (Google Fonts) | `true` |
| `nomeDoArquivo`, `autor` | nome ao salvar; autor das notas | — |
| `aoAlterar`, `aoSalvar`, `aoAbrirLink` | ganchos | — |

## Edição

- **Selecionar:** clique, arraste, Shift + clique/setas, clique na letra/número para a coluna/linha inteira, Ctrl+A. Ctrl+setas pula para a borda dos dados; Home, Ctrl+Home, Ctrl+End, PageUp/PageDown.
- **Digitar:** comece a digitar numa célula (ou F2 / duplo clique). Enter desce, Tab vai à direita, Esc cancela. Números, datas (`01/02/2024`), porcentagens (`25%`) e verdadeiro/falso são entendidos como no Excel, conforme a `regiao`.
- **Desfazer/refazer:** Ctrl+Z / Ctrl+Y. Colar ou formatar muitas células é um passo só.
- **Copiar, recortar e colar:** Ctrl+C / X / V. Dentro da planilha a cola leva **fórmulas (com as referências deslocadas) e formatos**; para fora, vai como texto separado por tabulações (cola no Excel e vem do Excel). **Colar especial** (só valores, só fórmulas, só formatos) e `colarEspecial(modo)` na API.
- **Menu de botão direito** na célula: recortar, copiar, colar, colar especial, inserir e excluir linha ou coluna, limpar, nota e link.
- **Formatar:** negrito, itálico, sublinhado, tachado, fonte, tamanho, cores, alinhamento, **recuo e orientação do texto** (inclinado, vertical, empilhado), quebra de texto, mesclar, bordas, formato do número (moeda, %, data…) e pincel.
- **Estrutura:** inserir, excluir, ocultar e reexibir linhas e colunas; redimensionar arrastando a divisa (duplo clique ajusta ao conteúdo); congelar painéis.
- **Abas:** `+` cria; duplo clique renomeia; **arrastar muda a aba de lugar** (ou botão direito → mover para a esquerda/direita; Ctrl+Z desfaz); botão direito também **duplica**, renomeia, oculta, reexibe e exclui. As fórmulas acompanham o nome novo.
- **Alça de preenchimento:** arraste o quadradinho da seleção para continuar números, datas, "Item 1", dias e meses, ou copiar fórmulas; duplo clique preenche até o fim dos dados vizinhos. Ctrl+D e Ctrl+R repetem para baixo e para a direita.
- **Localizar e substituir:** Ctrl+F e Ctrl+H.
- **Agrupar linhas e colunas** (guia Dados): selecione e use Agrupar; o quadradinho **−/+** no cabeçalho, logo depois do grupo, recolhe e expande; **Nível** mostra só até um nível. Até 7 níveis, lido e gravado no `.xlsx`; o resumo fica sempre depois do grupo (padrão do Excel).
- **Filtro** (Ctrl+Shift+L) e **classificação** de A a Z, de Z a A ou **personalizada** (até 3 critérios). Notas e links acompanham a linha ao classificar.
- **Salvar:** `salvar()` baixa um `.xlsx` (ou chama `aoSalvar(bytes, nome)`); `exportar()` devolve os bytes. O arquivo gravado abre no Excel e no LibreOffice (conferido com openpyxl).

![Edição: seleção de várias células e a faixa de edição](docs/edicao.png)

## Fórmulas

Digite `=` numa célula. Funciona com **nomes em português ou inglês** (`=SOMA(A1:A3)`, `=SUM(A1:A3)`) e com o separador da região. No arquivo fica sempre no formato do Excel (inglês, com o prefixo `_xlfn.` das funções novas) e volta ao idioma da região ao editar.

- **Operadores:** `+ - * / ^ & = <> < > <= >=`, `%`, parênteses; intervalos (`A1:B5`, `A:A`, `1:3`), outras abas (`Aba2!A1`, `'Minha aba'!A1`), `$` absoluto.
- **Constantes de matriz:** `{1,2;3,4}` (na tela em português: `{1\2;3\4}`), por exemplo `=SOMA({1,2,3}*{10,20,30})`.
- **Nomes definidos:** `=SOMA(Vendas)`, `=Total*Taxa`. Digite um nome novo na **caixa de nome** (ao lado da barra de fórmula) com um intervalo selecionado para dar nome a ele; digitar um nome existente leva até ele. Valem para a pasta toda ou só para uma aba, acompanham inserir/excluir linhas e colunas e renomear abas, e são lidos e gravados no `.xlsx`. O **gerenciador de nomes** (guia Dados → Nomes, ou Ctrl+F3) lista, cria, troca a referência e exclui; cada passo entra no histórico (`definirNome`, `excluirNome`, `gerenciarNomes` e `nomes` na API).
- **Tabelas:** `Tabela1[Coluna]`, `Tabela1[[#This Row],[Coluna]]`, `[@Coluna]`, `[#All]`, `[#Headers]`, `[#Totals]`, `[[Col1]:[Col2]]`.
- **211 funções:** matemática, texto, lógica, procura (`PROCV`, `PROCX`, `ÍNDICE`, `CORRESP`, `LOOKUP`…), data e hora (`DATADIF`, `DIATRABALHO`, `FIMMÊS`, `NÚMSEMANA`…), estatística (`MÉDIASES`, `MÁXIMOSES`, `DESVPAD`, `VAR`, `PERCENTIL`, `QUARTIL`, `CORREL`, `INCLINAÇÃO`, `PREVISÃO`…), matrizes (`CLASSIFICARPOR`, `PEGAR`, `EMPILHARV`, `MATRIZ.MULT`…), financeiras (`PGTO`, `VF`, `VP`, `NPER`, `VPL`, `TIR`, `TAXA`, `IPGTO`, `PPGTO`) e informação (`É.NÚM`, `ÉERRO`…). `DESLOC` e `INDIRETO` devolvem referências (servem em `SOMA`, `LIN`, `COLS`…); `INDIRETO` só aceita referências e nomes (nunca executa o texto) e não suporta o estilo L1C1.
- **Erros** como no Excel (`#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#N/A`, `#NUM!`); referência circular vira erro em vez de travar.
- **Recalcula só o que depende** do que mudou (inclusive ao desfazer). **Inserir ou excluir linhas e colunas reescreve as referências**, em todas as abas.
- **Ao abrir**, o que o Excel já calculou não é tocado; só as fórmulas que vieram sem valor são calculadas. Fórmulas compartilhadas do Excel são expandidas.
- **Função que o motor ainda não conhece** mantém o valor guardado no arquivo, em vez de virar erro.

## Tabelas, validação, notas e links

- **Tabelas** (Ctrl+T): cabeçalho, filtro, linhas em faixas, estilos do Excel (claro, médio, escuro), linha de totais com `SUBTOTAL`. Gravadas como tabela de verdade: abrem no Excel como tabela.
- **Validação de dados:** lista (digitada ou de um intervalo, com a seta ▼ na célula e Alt+↓), número inteiro e decimal, data, hora, tamanho do texto e fórmula personalizada. Mensagem de entrada e de erro, nos três estilos do Excel (parar, aviso, informação).
- **Notas** (Shift+F2): triângulo vermelho na célula e balão ao passar o mouse; gravadas como notas do Excel.
- **Links** (Ctrl+K): externos (`http`, `https`, `mailto`, `tel`) ou para um lugar da planilha. Ctrl+clique abre (no modo só leitura, o clique simples). `javascript:`, `file:` e `data:` são bloqueados.
- **Abas ocultas** continuam no arquivo, ainda ocultas.

## Gráficos e imagens

Colunas, barras, linhas, áreas, pizza e dispersão aparecem no lugar certo, nos temas claro e escuro, e acompanham as edições. Na aba **Inserir** dá para criar um gráfico com os dados selecionados; clique para selecionar, arraste para mover, use as alças para redimensionar e Delete para apagar. Imagens (PNG, JPEG, GIF, WebP…) são exibidas e podem ser inseridas. Gráficos e imagens são gravados no `.xlsx`.

**Formatação condicional:** realce de células por regra (maior que, texto, duplicados, top N, acima da média…), escalas de cores, barras de dados e conjuntos de ícones, no estilo do Excel.

## Imprimir e PDF

**Ctrl+P** ou o botão **Imprimir** (guia Layout, também no modo só leitura) abre o diálogo do navegador, onde dá para escolher **Salvar como PDF**. Sai a aba atual com estilos, bordas, mesclagens, efeitos de tabela e de formatação condicional, gráficos e imagens; linhas e colunas ocultas ficam de fora.

Na guia Layout (ao editar): **orientação** (retrato/paisagem), **margens e papel** (A4, A3, A5, Carta, Legal; margens em centímetros), **ajustar à largura**, **área de impressão**, **repetir linhas** no alto de cada página e **cabeçalho e rodapé** (esquerda, centro e direita, com opção de primeira página e páginas pares diferentes; `&P` página, `&N` total de páginas, `&D` data, `&A` aba, `&F` arquivo). Tudo isso é lido e gravado no `.xlsx` (`pageSetup`, `pageMargins`, `headerFooter`, `Print_Area`, `Print_Titles`). O cabeçalho e o rodapé saem no Chrome e no Edge; o Firefox ainda não desenha texto nas margens da página.

Um gráfico na divisa de duas páginas pode ser cortado pelo navegador.

## Formatos que abre

`abrir(bytes, nome)` (ou `lerArquivo(bytes, { nome })`) olha o **conteúdo**, não só a extensão:

- **.xlsx / .xlsm / .xltx / .xltm**: completo (estilos, fórmulas, gráficos, imagens, condicional, filtro, tabelas, validação, notas, links, impressão).
- **.xlsb** (pasta de trabalho binária do Excel): valores, textos, estilos (fonte, cores e tema, preenchimento, bordas, alinhamento, formato), mesclagens, larguras, alturas, linhas, colunas e abas ocultas, painéis congelados. Fórmulas simples (operadores, referências, funções comuns, outras abas, nomes definidos, compartilhadas) são lidas como fórmula; as com matrizes literais vêm com o resultado salvo; imagens, gráficos e links também; formatação condicional, validação e tabelas ainda não.
- **.xls** (Excel 97–2003): valores, fórmulas simples, nomes definidos, estilos, bordas, mesclagens, larguras, painéis congelados, links (externos, internos e e-mail) e imagens PNG/JPEG. Gráficos, formatação condicional, validação e imagens em outros formatos ainda não.
- **.ods** (LibreOffice/OpenOffice): valores, fórmulas, formatos, estilos, mesclagens, tamanhos, painéis.
- **.csv / .tsv / .txt**: separador e codificação (UTF-8, UTF-16, Windows-1252) descobertos sozinhos; linha `sep=`; zero à esquerda e números longos (CPF, processo) ficam como texto.
- **HTML com tabela** e **Planilha XML 2003** (o "xls" que muitos sistemas exportam).

Salvar: CSV/TSV voltam como CSV/TSV (UTF-8 com BOM, para o Excel ler os acentos); os outros formatos são salvos como `.xlsx`. Ainda não abre `.xls` do Excel 95 e arquivos com senha (a mensagem diz o que fazer).

## Arquivos grandes e desempenho

Medido com 100 mil linhas × 8 colunas (800 mil células, com fórmulas):

| | |
| --- | --- |
| Rolagem | ~33 ms por passo |
| Editar uma célula | ~5 ms (só recalcula as fórmulas que dependem dela) |
| Abrir | a página não trava: arquivos acima de 256 KB são lidos num Worker |

Se o arquivo passar de `maxCelulas`, só uma parte é carregada e aparece um aviso amarelo. Sem Worker (Node, testes), a leitura acontece na própria página.

## Celular e acessibilidade

- **Toque:** um toque seleciona; dois toques seguidos editam; arrastar rola; **segurar e arrastar** seleciona um intervalo; a **pinça** muda o zoom.
- **Leitor de tela:** como a grade é um canvas, uma região invisível anuncia a célula ativa (endereço, valor, fórmula, nota, link, lista suspensa e intervalo selecionado). Testado pelo texto anunciado; falta testar com NVDA ou VoiceOver.
- Tudo funciona pelo teclado.

## Faixa de ferramentas, tema e tela de carregamento

Com `faixa: true` aparece uma faixa como a do Excel: **Início**, **Inserir** (gráficos, imagem, tabela, link, nota), **Dados** (classificar, filtro, validação, localizar), **Layout** (impressão, congelar, ocultar) e **Exibir** (zoom de 25% a 400%, grade, cabeçalhos, barra de fórmulas, tema).

![Faixa de ferramentas, aba Exibir](docs/faixa-exibir.png)

`tema: "claro" | "escuro" | "auto"`. No escuro, o texto "automático" do arquivo fica claro, textos de cor escura são clareados até ficarem legíveis, e as células com fundo colorido mantêm o texto que contrasta.

![Tema escuro](docs/tema-escuro.png)

A tela de carregamento (logo, texto e barra) é personalizável:

```ts
new VisualizadorPlanilha(div, {
  carregando: { rotulo: "Abrindo a planilha…", logo: "/meu-logo.svg", classe: "minha-classe", estilo: { background: "#000" } },
});               // carregando: false desliga
v.mostrarCarregando("Baixando…", 0.4); // 0 a 1; sem número, a barra anda sem fim
v.ocultarCarregando();
```

![Tela de carregamento](docs/carregando.png)

**Fontes:** as do Office têm equivalentes gratuitas (Calibri → Carlito, Arial → Arimo…), baixadas do Google Fonts quando faltam. Com a permissão da pessoa, a lista também mostra as fontes instaladas no computador (`usarFontesDoComputador`).

## API

Métodos mais usados do `VisualizadorPlanilha` (todos documentados nos tipos):

- **Arquivo:** `abrir`, `definirPlanilha`, `salvar`, `exportar`, `imprimir`, `destruir`.
- **Células:** `definirCelula`, `colarTexto`, `editarCelula`, `selecao`, `desfazer`, `refazer`.
- **Visual:** `definirZoom`, `definirTema`, `alternarGrade`, `alternarCabecalhos`, `alternarBarraDeFormula`, `alternarCongelar`, `ajustarColunas`, `ajustarLinhas`.
- **Recursos:** `tabela`, `editarValidacao`, `editarComentario`, `editarLink`, `classificarPersonalizado`, `alternarFiltro`, `inserirGrafico`, `inserirImagem`, `formatarCondicional`, `configurarImpressao`, `ocultarAba`.

Funções soltas (rodam sem tela): `lerArquivo`, `lerXlsx`, `escreverXlsx`, `lerEmSegundoPlano`, `recalcular`, `analisar`, `avaliar`, `htmlDeImpressao`, `localizar`.

## Desenvolvimento

```bash
npm install
npm run dev        # playground local
npm test           # 334 testes de lógica
npm run typecheck
npm run build      # gera ./dist (o que vai para o npm)
npm run build:demo # gera ./site (o que vai para o GitHub Pages)
npm run e2e        # 286 verificações no navegador de verdade
```

O `e2e` precisa do `npm run dev` ligado e de `PLAYWRIGHT_CHROMIUM=/caminho/do/chrome`. O playground é publicado pelo GitHub Actions a cada push na `main` (`.github/workflows/pages.yml`; em **Settings → Pages → Source: GitHub Actions**).

## O que ainda não tem

- `.xls` do Excel 95 e arquivos com senha; nos `.xls` e `.xlsb`, as matrizes literais (e nomes definidos cuja definição não é uma referência simples); no `.xls`, os gráficos, as imagens e os links; no `.xlsb`, a formatação condicional, a validação e as tabelas (o `.xlsx` lê tudo isso).
- Matriz dinâmica só quando a fórmula **começa** com `CLASSIFICAR`, `FILTRAR`, `ÚNICO`, `SEQUÊNCIA` ou `TRANSPOR` (ex.: `=CLASSIFICAR(FILTRAR(...))` espalha; `=TRANSPOR(A1:C3)*2` não). Faltam `CLASSIFICARPOR`, `ESCOLHERCOLS` e afins; constantes de matriz só com números, textos, lógicos e erros.
- Formas e caixas de texto, sparklines, tabelas dinâmicas, filtros por condição ("maior que…") de outros programas.
- Editar séries, eixos e cores de um gráfico pela tela.
- Estilos de célula com **nome** gravado no arquivo (os prontos "Bom", "Ruim", "Título" existem, mas aplicam só o formato) e as guias Fórmulas e Revisão.
- Notas em conversa (comentários encadeados): o texto é lido, mas gravado como nota simples.
- Em Linux sem a Calibri, é usada a Carlito (de mesma medida), se houver acesso ao Google Fonts.

O que o leitor ainda não entende (formas, por exemplo) **não é gravado** ao salvar; por isso, com arquivos muito elaborados, prefira salvar uma cópia.

## Licença

MIT. Veja `LICENSE` e `NOTICE`. Inspirado no gridcraft (storytold), sem uso do código dele; as marcas ArtCraft/GridCraft não são usadas aqui.
