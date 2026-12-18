# Histórico de mudanças do U2 Sheet

Segue [Versionamento Semântico](https://semver.org/lang/pt-BR/). Enquanto a versão começa com `0.`, a API pode mudar entre versões.

## [Não publicada]

### Novo

- **Formatos:** abre `.xlsb` (pasta de trabalho binária do Excel, com valores, estilos, mesclagens, tamanhos, ocultos, painéis, links, imagens e gráficos; fórmulas simples lidas como fórmula; as com nomes ou matrizes literais, só com o resultado salvo), `.xls` (Excel 97–2003, com as fórmulas simples lidas como fórmula), `.ods`, `.csv`/`.tsv`/`.txt`, HTML com tabela e Planilha XML 2003, além de `.xlsx`/`.xlsm`. O formato é descoberto pelo conteúdo. CSV e TSV são salvos de volta como CSV e TSV.
- **Validação de dados:** lista (com seta ▼ e Alt+↓), número, data, hora, tamanho do texto e fórmula; mensagens de entrada e de erro.
- **Tabelas** (Ctrl+T): estilos do Excel, linhas em faixas, linha de totais, filtro; gravadas como tabelas de verdade.
- **Notas e links:** notas com balão e triângulo, links externos e internos (com bloqueio de `javascript:`, `file:` e `data:`); acompanham a linha ao classificar.
- **Abas ocultas** (ocultar e reexibir); continuam no arquivo.
- **Recuo e orientação do texto:** aumentar e diminuir recuo; texto inclinado (±45°), girado (±90°) e empilhado; a linha cresce para o texto inclinado caber. Lido e gravado no `.xlsx` e lido no `.xlsb`; na impressão saem o recuo, o texto de lado e o empilhado.
- **Colar com fórmulas e formatos** dentro da planilha, **colar especial** (valores, fórmulas, formatos) e **menu de botão direito** nas células.
- **Cabeçalho e rodapé de impressão** (guia Layout): esquerda, centro e direita, com número da página, total, data, aba e arquivo, e opção de primeira página e páginas pares diferentes; lidos e gravados no `.xlsx`.
- **Nomes definidos:** `=SOMA(Vendas)`; criados pela caixa de nome ou pelo **gerenciador de nomes** (Ctrl+F3: lista, cria, renomeia atualizando as fórmulas, troca a referência e exclui), globais ou de uma aba, lidos e gravados no `.xlsx`, acompanham inserir/excluir e renomear aba; também lidos do `.xls` e do `.xlsb`.
- **Matrizes dinâmicas:** `CLASSIFICAR`, `FILTRAR`, `ÚNICO`, `SEQUÊNCIA` e `TRANSPOR` espalham o resultado nas células de baixo e da direita; `#SPILL!` quando uma célula ocupada atrapalha; gravadas no `.xlsx` como fórmula de matriz e lidas de volta.
- **Estilos de célula** (Início → Formatar → Estilos de célula…): Bom, Ruim, Neutro, Entrada, Saída, Cálculo, Nota, Títulos, Total, Moeda e outros, desfazíveis; aplicam o formato direto na seleção (não criam estilo com nome no arquivo).
- **54 funções novas:** `PERCENTIL`, `QUARTIL`, `ORDEM.EQ/MÉD`, `MODO`, `CORREL`, `INCLINAÇÃO`, `INTERCEPÇÃO`, `RQUAD`, `PREVISÃO`, `COVARIAÇÃO`, médias geométrica e harmônica, `DESV.MÉDIO`, `DESVQ`, `COMBIN`, `PERMUT`, hiperbólicas, `IPGTO`, `PPGTO`, `DPD`, `SDA`, `EFETIVA`, `NOMINAL`, `CORRESPX`, `DEF.NÚM.DEC`, `MATRIZ.MULT`, `CLASSIFICARPOR`, `PEGAR`, `DESCARTAR`, `ESCOLHERCOLS/LINS`, `EMPILHARH/V`, `PARACOL`, `PARALIN`, `DIVIDIRTEXTO`. As de matriz espalham o resultado.
- **Correção:** `CLASSIFICAR` e `FILTRAR` (e as funções novas de 2010 em diante) agora vão para o `.xlsx` com o prefixo `_xlfn.` que o Excel exige; sem ele o Excel mostrava `#NOME?`.
- **.xls:** lê links (externos, internos, e-mail, com dica) e imagens PNG/JPEG com a posição entre células. Gráficos do `.xls` ainda não.
- **`DESLOC` (OFFSET) e `INDIRETO` (INDIRECT):** recalculam sempre que algo muda; `#REF!` para fora da planilha ou texto que não é referência.
- **Margens e papel** (guia Layout): margens em centímetros (Normal, Larga, Estreita ou personalizadas) e tamanho do papel (A4, A3, A5, Carta, Legal); a impressão e o ajuste à largura usam o papel escolhido; lido e gravado no `.xlsx`.
- **Agrupar linhas e colunas** (guia Dados → Agrupar, Desagrupar, Nível): até 7 níveis, quadradinho de + e − no cabeçalho do resumo do grupo para recolher e expandir, desfazível; acompanha inserir e excluir linhas; lido e gravado no `.xlsx` (`outlineLevel`, `collapsed`).
- **Duplicar aba** (menu da aba): fórmulas, gráficos e tabelas da cópia ficam independentes da original.
- **Foco na grade** depois de escolher uma aba (Ctrl+Z e as setas funcionam logo em seguida).
- **Mover abas** arrastando ou pelo menu da aba; desfazível.
- **Classificação personalizada** com até 3 critérios.
- **Fórmulas:** de ~90 para 155 funções (data, estatística, financeiras, texto, informação); constantes de matriz (`{1,2;3,4}`); referências de tabela (`Tabela1[Coluna]`, `[@Coluna]`); prefixo `_xlfn.` do Excel; fórmulas compartilhadas.
- **Impressão e PDF** (Ctrl+P): estilos, mesclagens, tabelas, condicional, gráficos e imagens; orientação, ajustar à largura, área de impressão e linhas repetidas, lidas e gravadas no `.xlsx`.
- **Celular:** toque, rolar, segurar e arrastar para selecionar, pinça para o zoom.
- **Leitor de tela:** anúncio da célula ativa.
- **Faixa de ferramentas** com as guias Início, Inserir, Dados, Layout e Exibir.
- **Gráficos** (colunas, barras, linhas, áreas, pizza e dispersão), **imagens** e **formatação condicional** (regras, escalas, barras, ícones).
- **Fontes:** equivalentes gratuitas das fontes do Office e, com permissão, as fontes do computador.
- **Tema escuro** e tela de carregamento personalizável.
- **Desempenho:** recálculo só do que depende da célula editada (edição em 100 mil linhas: de ~460 ms para ~5 ms); leitura de arquivos grandes em Worker (a página não trava); limite de células de 500 mil para 2 milhões.

### Corrigido

- Células seguintes de uma fórmula compartilhada do Excel perdiam a fórmula.
- Arquivos com mais de 500 mil células eram cortados sem aviso; agora aparece um aviso.
- `CHAR(128)` e CSVs em Windows-1252 saíam errados no intervalo 128–159.
- Lista de validação vinda de um intervalo (`=$A$1:$A$5`) era recusada.
- Salvar apagava os dados das abas ocultas.

## [0.1.0]

Primeira versão: visualizador de `.xlsx` em canvas, edição básica, fórmulas, gráficos, salvar `.xlsx`.
