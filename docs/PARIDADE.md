# Paridade: ArtCraft × U2 Sheet

Lista para ir riscando. **Estado no U2** foi conferido no código e nos testes (estado em 17/12/2026, commit `21719b0`).
A coluna **ArtCraft** nasce com `?` (não conferido): o que sabemos dele vem só do comportamento observado, sem acesso ao código,
e não queremos afirmar o que não vimos. Quem abrir o ArtCraft preenche com `sim`, `parcial` ou `não`.

Legenda do U2: ✅ feito · 🟡 parcial · ❌ falta. Caixinha: `[x]` quando o U2 já cobre ou a diferença foi decidida.

## Como usar

1. Percorra uma área por vez no ArtCraft e preencha a coluna dele.
2. Onde o ArtCraft tem e o U2 está 🟡 ou ❌, vira tarefa: marque a prioridade na última coluna (A alta, M média, B baixa).
3. Ao entregar, troque o estado, marque a caixinha e anote o commit.

## Formatos

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Abrir `.xlsx` / `.xlsm` / `.xltx` | ? | ✅ | completo | [x] |
| Abrir `.xlsb` | ? | 🟡 | valores, estilos, fórmulas simples, imagens, gráficos e links; falta condicional, validação e tabelas | [ ] |
| Abrir `.xls` (97–2003) | ? | 🟡 | valores, fórmulas simples, nomes, estilos, links e imagens PNG/JPEG (só com arquivos montados por nós); faltam gráficos, condicional, validação | [ ] |
| Abrir `.xls` do Excel 95 | ? | ❌ | mensagem pede para salvar como `.xlsx` | [ ] |
| Abrir `.ods` | ? | ✅ | valores, fórmulas, estilos, mesclagens | [x] |
| Abrir `.csv` / `.tsv` / `.txt` | ? | ✅ | separador e codificação descobertos | [x] |
| Abrir HTML com tabela e XML 2003 | ? | ✅ | | [x] |
| Arquivo com senha | ? | ❌ | | [ ] |
| Salvar `.xlsx` | ? | ✅ | conferido com openpyxl | [x] |
| Salvar `.csv` / `.tsv` | ? | ✅ | UTF-8 com BOM | [x] |
| Salvar `.xlsb`, `.xls`, `.ods` | ? | ❌ | os outros formatos saem como `.xlsx` | [ ] |
| Arquivo grande sem travar a página | ? | ✅ | Worker acima de 256 KB | [x] |

## Edição

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Selecionar (clique, arrastar, linha, coluna, tudo) | ? | ✅ | | [x] |
| Digitar e interpretar número, data, %, lógico | ? | ✅ | conforme a região | [x] |
| Desfazer e refazer | ? | ✅ | colar/formatar é um passo | [x] |
| Copiar, recortar e colar (com o Excel) | ? | ✅ | texto por tabulação | [x] |
| Alça de preenchimento (séries, datas, dias, meses) | ? | ✅ | duplo clique preenche até o fim | [x] |
| Ctrl+D e Ctrl+R | ? | ✅ | | [x] |
| Localizar e substituir | ? | ✅ | | [x] |
| Inserir, excluir, ocultar linhas e colunas | ? | ✅ | fórmulas reescritas | [x] |
| Redimensionar e ajustar ao conteúdo | ? | ✅ | | [x] |
| Congelar painéis | ? | ✅ | | [x] |
| Abas: criar, renomear, ocultar, excluir | ? | ✅ | | [x] |
| Mover abas (arrastar) | ? | ✅ | também pelo menu da aba; desfazível | [x] |
| Duplicar aba | ? | ✅ | tabelas ganham nome novo; gráficos apontam para a cópia | [x] |
| Colar especial (só valores, fórmulas, formatos) | ? | ✅ | por menu; copiar dentro da planilha leva fórmula deslocada e formato | [x] |
| Pincel de formatação | ? | ✅ | | [x] |
| Autoajuste inteligente ao colar | ? | ❌ | | [ ] |
| Várias seleções (Ctrl + clique) | ? | ❌ | | [ ] |
| Proteger planilha / células | ? | ❌ | | [ ] |

## Formatação

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Negrito, itálico, sublinhado, tachado | ? | ✅ | | [x] |
| Fonte, tamanho, cor do texto e do fundo | ? | ✅ | fontes do Office com equivalentes gratuitas | [x] |
| Alinhamento, quebra de texto, mesclar | ? | ✅ | | [x] |
| Recuo e orientação do texto | ? | ✅ | inclinado, vertical, empilhado | [x] |
| Bordas | ? | ✅ | | [x] |
| Formato do número (moeda, %, data, hora) | ? | ✅ | | [x] |
| Formatação condicional (regras, escalas, barras, ícones) | ? | ✅ | | [x] |
| Estilos de célula ("Bom", "Ruim", "Título") | ? | 🟡 | 18 prontos em Formatar → Estilos de célula…; aplicam o formato direto, sem gravar o nome do estilo no arquivo nem criar estilos próprios | [ ] |
| Temas de cor do documento | ? | 🟡 | lê o tema do arquivo; não troca | [ ] |
| Tema claro e escuro da tela | ? | ✅ | `claro`, `escuro`, `auto` | [x] |

## Fórmulas

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Funções em português e inglês | ? | ✅ | 155 funções | [x] |
| Recalcular só o que depende | ? | ✅ | | [x] |
| Referências entre abas | ? | ✅ | | [x] |
| Referências de tabela (`Tabela1[Col]`, `[@Col]`) | ? | ✅ | | [x] |
| Constantes de matriz `{1,2;3,4}` | ? | ✅ | só números, textos, lógicos e erros | [x] |
| Nomes definidos | ? | ✅ | caixa de nome, gerenciador (Ctrl+F3), escopo de aba, gravar no `.xlsx`; lê também nos `.xls`/`.xlsb` (só com arquivos montados por nós); renomear pelo gerenciador (atualiza as fórmulas) | [ ] |
| Matriz dinâmica (`FILTRAR`, `CLASSIFICAR`, `ÚNICO`, `SEQUÊNCIA`, `TRANSPOR`) | ? | 🟡 | espalha nas células vizinhas, `#SPILL!` se algo atrapalha; só quando a fórmula começa com a função; gravada como fórmula de matriz | [ ] |
| Fórmulas matriciais (Ctrl+Shift+Enter) | ? | ❌ | | [ ] |
| Referência circular sem travar | ? | ✅ | vira erro | [x] |
| Auditoria (precedentes e dependentes) | ? | ❌ | | [ ] |

## Dados

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Filtro por valores | ? | ✅ | | [x] |
| Filtro por condição ("maior que…") | ? | ❌ | | [ ] |
| Classificar (A–Z, Z–A, personalizada até 3 critérios) | ? | ✅ | notas e links acompanham | [x] |
| Tabelas (estilos, totais, filtro) | ? | ✅ | gravadas como tabela de verdade | [x] |
| Validação de dados (lista, número, data, fórmula) | ? | ✅ | | [x] |
| Tabela dinâmica | ? | ❌ | | [ ] |
| Remover duplicados | ? | ❌ | | [ ] |
| Texto para colunas | ? | ❌ | | [ ] |
| Agrupar linhas e colunas (estrutura de tópicos) | ? | ❌ | | [ ] |

## Objetos

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Gráficos: colunas, barras, linhas, áreas, pizza, dispersão | ? | ✅ | | [x] |
| Inserir gráfico pela faixa | ? | ✅ | | [x] |
| Editar séries, eixos e cores do gráfico | ? | ❌ | | [ ] |
| Combinação, radar, bolhas, cascata | ? | ❌ | | [ ] |
| Imagens (inserir, mover, redimensionar) | ? | ✅ | | [x] |
| Formas e caixas de texto | ? | ❌ | | [ ] |
| Sparklines | ? | ❌ | | [ ] |
| Notas (comentários simples) | ? | ✅ | | [x] |
| Comentários em conversa (threads) | ? | ❌ | | [ ] |
| Links externos e internos | ? | ✅ | `javascript:`, `file:`, `data:` bloqueados | [x] |

## Impressão

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Imprimir e salvar em PDF | ? | ✅ | diálogo do navegador | [x] |
| Orientação, ajustar à largura, área, linhas repetidas | ? | ✅ | lido e gravado no `.xlsx` | [x] |
| Margens e tamanho do papel pela tela | ? | 🟡 | lê e grava as margens; sem tela para mudar | [ ] |
| Cabeçalho e rodapé, numeração de páginas | ? | ✅ | esquerda/centro/direita, &P &N &D &A &F, no `.xlsx`; sai no Chrome/Edge (Firefox ignora); primeira página e páginas pares diferentes também | [x] |
| Quebras de página manuais e visualização | ? | ❌ | | [ ] |

## Tela, celular e acessibilidade

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Faixa de ferramentas (Início, Inserir, Dados, Layout, Exibir) | ? | ✅ | | [x] |
| Barra de fórmula, zoom, grade, cabeçalhos | ? | ✅ | | [x] |
| Tela de carregamento personalizável | ? | ✅ | | [x] |
| Toque: rolar, selecionar, pinça de zoom | ? | 🟡 | testado só com toque simulado, não em aparelho | [ ] |
| Leitor de tela | ? | 🟡 | anuncia a célula ativa; falta testar com NVDA ou VoiceOver | [ ] |
| Teclado completo | ? | ✅ | | [x] |
| Menu de contexto (botão direito) nas células | ? | ✅ | copiar, colar, colar especial, estrutura, limpar, nota, link | [x] |

## Colaboração e integração

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Edição em tempo real com várias pessoas | ? | ❌ | | [ ] |
| Histórico de versões | ? | ❌ | | [ ] |
| API para embutir (opções, ganchos, métodos) | ? | ✅ | `aoAlterar`, `aoSalvar`, `aoAbrirLink` | [x] |
| Uso sem tela (ler e gravar no Node) | ? | ✅ | Node 18+ | [x] |
| Macros (VBA) | ? | ❌ | `.xlsm` abre, a macro é ignorada | [ ] |

## Pendências de validação (vale para qualquer linha acima)

- Abrir arquivos **reais do Excel** (`.xlsb` e `.xls` com fórmulas, imagens e links): hoje só temos arquivos montados por nós e um gerado pelo SheetJS.
- Testar em aparelho de toque de verdade e com leitor de tela.
- Confirmar que `u2-sheet` está livre no npmjs.com antes do `npm publish`.
