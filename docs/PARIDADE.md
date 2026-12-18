# Paridade: ArtCraft × U2 Sheet

Lista para ir riscando. **Estado no U2** foi conferido no código e nos testes (estado em 17/12/2026, commit `21719b0`).
A coluna **ArtCraft** (o GridCraft) foi preenchida em 18/12/2026 a partir do **README público** do projeto
(https://github.com/storytold/gridcraft). São **alegações do próprio projeto, não testadas**: ninguém abriu o programa. `não citado` quer
dizer que o README não menciona o recurso, **não** que ele não exista. O README se declara em alpha e "cerca de 50% pronto".

Legenda do U2: ✅ feito · 🟡 parcial · ❌ falta. Caixinha: `[x]` quando o U2 já cobre ou a diferença foi decidida.

## O que o ArtCraft cita e não está na lista abaixo

- **Preenchimento relâmpago** (Flash Fill) e **subtotais**.
- **LET, LAMBDA, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY** e mais de 500 funções (o U2 tem 211).
- **Entrada de fórmula clicando nas células**, com as referências coloridas.
- **Imagem dentro da célula**, que acompanha os dados.
- **MCP, CLI e canal de controle** para agentes de IA rodarem qualquer comando da faixa.
- **Idioma da interface** (espanhol) com nomes de função, vírgula decimal e `;` como separador.
- **Teclas de acesso da faixa** (Alt ou F10, como `H A C`) e atalhos de colar especial.
- **Sparklines, formas, caixas de texto, tabela dinâmica** (o U2 ainda não tem).

## Como usar

1. A coluna do ArtCraft vem do README dele. Quem puder, confira no programa o que estiver como `sim` e corrija.
2. Onde o ArtCraft tem e o U2 está 🟡 ou ❌, vira tarefa: marque a prioridade na última coluna (A alta, M média, B baixa).
3. Ao entregar, troque o estado, marque a caixinha e anote o commit.

## Formatos

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Abrir `.xlsx` / `.xlsm` / `.xltx` | sim | ✅ | completo | [x] |
| Abrir `.xlsb` | parcial (só valores salvos) | 🟡 | valores, estilos, fórmulas simples, imagens, gráficos e links; falta condicional, validação e tabelas | [ ] |
| Abrir `.xls` (97–2003) | parcial (valores, fórmulas, formato de número; sem estilos e objetos) | 🟡 | valores, fórmulas simples, nomes, estilos, links e imagens PNG/JPEG (só com arquivos montados por nós); faltam gráficos, condicional, validação | [ ] |
| Abrir `.xls` do Excel 95 | não citado | ❌ | mensagem pede para salvar como `.xlsx` | [ ] |
| Abrir `.ods` | parcial (só valores salvos) | ✅ | valores, fórmulas, estilos, mesclagens | [x] |
| Abrir `.csv` / `.tsv` / `.txt` | sim | ✅ | separador e codificação descobertos | [x] |
| Abrir HTML com tabela e XML 2003 | não citado | ✅ | | [x] |
| Arquivo com senha | não citado | ❌ | | [ ] |
| Salvar `.xlsx` | sim | ✅ | conferido com openpyxl | [x] |
| Salvar `.csv` / `.tsv` | sim | ✅ | UTF-8 com BOM | [x] |
| Salvar `.xlsb`, `.xls`, `.ods` | não citado | ❌ | os outros formatos saem como `.xlsx` | [ ] |
| Arquivo grande sem travar a página | parcial (grade virtual; arquivos enormes são prioridade futura) | ✅ | Worker acima de 256 KB | [x] |

## Edição

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Selecionar (clique, arrastar, linha, coluna, tudo) | não citado | ✅ | | [x] |
| Digitar e interpretar número, data, %, lógico | não citado | ✅ | conforme a região | [x] |
| Desfazer e refazer | sim | ✅ | colar/formatar é um passo | [x] |
| Copiar, recortar e colar (com o Excel) | sim | ✅ | texto por tabulação | [x] |
| Alça de preenchimento (séries, datas, dias, meses) | sim | ✅ | duplo clique preenche até o fim | [x] |
| Ctrl+D e Ctrl+R | não citado | ✅ | | [x] |
| Localizar e substituir | não citado | ✅ | | [x] |
| Inserir, excluir, ocultar linhas e colunas | não citado | ✅ | fórmulas reescritas | [x] |
| Redimensionar e ajustar ao conteúdo | sim (ajuste automático) | ✅ | | [x] |
| Congelar painéis | sim | ✅ | | [x] |
| Abas: criar, renomear, ocultar, excluir | sim | ✅ | | [x] |
| Mover abas (arrastar) | não citado | ✅ | também pelo menu da aba; desfazível | [x] |
| Duplicar aba | não citado | ✅ | tabelas ganham nome novo; gráficos apontam para a cópia | [x] |
| Colar especial (só valores, fórmulas, formatos) | sim | ✅ | por menu; copiar dentro da planilha leva fórmula deslocada e formato | [x] |
| Pincel de formatação | não citado | ✅ | | [x] |
| Autoajuste inteligente ao colar | não citado | ❌ | | [ ] |
| Várias seleções (Ctrl + clique) | não citado | ❌ | | [ ] |
| Proteger planilha / células | não citado | ❌ | | [ ] |

## Formatação

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Negrito, itálico, sublinhado, tachado | sim (Formatar células) | ✅ | | [x] |
| Fonte, tamanho, cor do texto e do fundo | sim (Formatar células) | ✅ | fontes do Office com equivalentes gratuitas | [x] |
| Alinhamento, quebra de texto, mesclar | sim (Formatar células) | ✅ | | [x] |
| Recuo e orientação do texto | não citado | ✅ | inclinado, vertical, empilhado | [x] |
| Bordas | sim (Formatar células) | ✅ | | [x] |
| Formato do número (moeda, %, data, hora) | sim | ✅ | | [x] |
| Formatação condicional (regras, escalas, barras, ícones) | sim (regras, escalas, barras, ícones) | ✅ | | [x] |
| Estilos de célula ("Bom", "Ruim", "Título") | sim | 🟡 | 18 prontos em Formatar → Estilos de célula…; aplicam o formato direto, sem gravar o nome do estilo no arquivo nem criar estilos próprios | [ ] |
| Temas de cor do documento | sim | 🟡 | lê o tema do arquivo; não troca | [ ] |
| Tema claro e escuro da tela | sim | ✅ | `claro`, `escuro`, `auto` | [x] |

## Fórmulas

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Funções em português e inglês | parcial (inglês e espanhol; não cita português) | ✅ | 155 funções | [x] |
| Recalcular só o que depende | sim | ✅ | | [x] |
| Referências entre abas | não citado | ✅ | | [x] |
| Referências de tabela (`Tabela1[Col]`, `[@Col]`) | sim | ✅ | | [x] |
| Constantes de matriz `{1,2;3,4}` | não citado | ✅ | só números, textos, lógicos e erros | [x] |
| Nomes definidos | não citado | ✅ | caixa de nome, gerenciador (Ctrl+F3), escopo de aba, gravar no `.xlsx`; lê também nos `.xls`/`.xlsb` (só com arquivos montados por nós); renomear pelo gerenciador (atualiza as fórmulas) | [ ] |
| Matriz dinâmica (`FILTRAR`, `CLASSIFICAR`, `ÚNICO`, `SEQUÊNCIA`, `TRANSPOR`) | sim (e LET, LAMBDA, MAP, REDUCE…) | 🟡 | espalha nas células vizinhas, `#SPILL!` se algo atrapalha; só quando a fórmula começa com a função; gravada como fórmula de matriz | [ ] |
| Fórmulas matriciais (Ctrl+Shift+Enter) | não citado | ❌ | | [ ] |
| Referência circular sem travar | não citado | ✅ | vira erro | [x] |
| Auditoria (precedentes e dependentes) | não citado | ❌ | | [ ] |

## Dados

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Filtro por valores | sim | ✅ | | [x] |
| Filtro por condição ("maior que…") | não citado | ❌ | | [ ] |
| Classificar (A–Z, Z–A, personalizada até 3 critérios) | sim | ✅ | notas e links acompanham | [x] |
| Tabelas (estilos, totais, filtro) | sim | ✅ | gravadas como tabela de verdade | [x] |
| Validação de dados (lista, número, data, fórmula) | sim | ✅ | | [x] |
| Tabela dinâmica | sim | ❌ | | [ ] |
| Remover duplicados | não citado | ❌ | | [ ] |
| Texto para colunas | não citado | ❌ | | [ ] |
| Agrupar linhas e colunas (estrutura de tópicos) | sim (tópicos e subtotais) | ✅ | guia Dados → Agrupar/Desagrupar/Nível; quadradinho + e − no resumo; até 7 níveis; lido e gravado no `.xlsx`; o resumo fica sempre depois do grupo; `.xls`, `.xlsb` e `.ods` ainda não leem os níveis | [x] |

## Objetos

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Gráficos: colunas, barras, linhas, áreas, pizza, dispersão | sim (17 tipos) | ✅ | | [x] |
| Inserir gráfico pela faixa | sim | ✅ | | [x] |
| Editar séries, eixos e cores do gráfico | parcial (painel de formato; profundidade é prioridade futura) | ❌ | | [ ] |
| Combinação, radar, bolhas, cascata | não citado (cita 17 tipos, sem a lista) | ❌ | | [ ] |
| Imagens (inserir, mover, redimensionar) | sim (e imagem dentro da célula) | ✅ | | [x] |
| Formas e caixas de texto | sim | ❌ | | [ ] |
| Sparklines | sim | ❌ | | [ ] |
| Notas (comentários simples) | sim (comentários) | ✅ | | [x] |
| Comentários em conversa (threads) | não citado | ❌ | | [ ] |
| Links externos e internos | sim | ✅ | `javascript:`, `file:`, `data:` bloqueados | [x] |

## Impressão

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Imprimir e salvar em PDF | sim | ✅ | diálogo do navegador | [x] |
| Orientação, ajustar à largura, área, linhas repetidas | sim (configurações de impressão) | ✅ | lido e gravado no `.xlsx` | [x] |
| Margens e tamanho do papel pela tela | sim (configurações de impressão) | ✅ | Layout → Margens e papel: margens em cm (Normal, Larga, Estreita ou as suas) e papel A4, A3, A5, Carta ou Legal; no `.xlsx` | [x] |
| Cabeçalho e rodapé, numeração de páginas | não citado | ✅ | esquerda/centro/direita, &P &N &D &A &F, no `.xlsx`; sai no Chrome/Edge (Firefox ignora); primeira página e páginas pares diferentes também | [x] |
| Quebras de página manuais e visualização | sim (visualização de quebras) | ❌ | | [ ] |

## Tela, celular e acessibilidade

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Faixa de ferramentas (Início, Inserir, Dados, Layout, Exibir) | sim | ✅ | | [x] |
| Barra de fórmula, zoom, grade, cabeçalhos | sim | ✅ | | [x] |
| Tela de carregamento personalizável | não citado | ✅ | | [x] |
| Toque: rolar, selecionar, pinça de zoom | não citado | 🟡 | testado só com toque simulado, não em aparelho | [ ] |
| Leitor de tela | não citado | 🟡 | anuncia a célula ativa; falta testar com NVDA ou VoiceOver | [ ] |
| Teclado completo | parcial (teclas de acesso da faixa, só Início) | ✅ | | [x] |
| Menu de contexto (botão direito) nas células | não citado | ✅ | copiar, colar, colar especial, estrutura, limpar, nota, link | [x] |

## Colaboração e integração

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Edição em tempo real com várias pessoas | não citado | ❌ | | [ ] |
| Histórico de versões | não citado | ❌ | | [ ] |
| API para embutir (opções, ganchos, métodos) | outro modelo (MCP, CLI e canal de controle) | ✅ | `aoAlterar`, `aoSalvar`, `aoAbrirLink` | [x] |
| Uso sem tela (ler e gravar no Node) | sim (CLI e MCP sem tela) | ✅ | Node 18+ | [x] |
| Macros (VBA) | não citado (terceiros dizem que não) | ❌ | `.xlsm` abre, a macro é ignorada | [ ] |

## Pendências de validação (vale para qualquer linha acima)

- Abrir arquivos **reais do Excel** (`.xlsb` e `.xls` com fórmulas, imagens e links): hoje só temos arquivos montados por nós e um gerado pelo SheetJS.
- Testar em aparelho de toque de verdade e com leitor de tela.
- Confirmar que `u2-sheet` está livre no npmjs.com antes do `npm publish`.
