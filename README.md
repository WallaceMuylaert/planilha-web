# planilha

Visualizador de planilhas `.xlsx` no navegador, em TypeScript, desenhado em canvas e com a cara do Excel.
Sem instalar programa, sem servidor: o arquivo é lido e desenhado na própria página.

**Playground:** https://wallacemuylaert.github.io/planilha-web/ (abre com um exemplo; arraste um `.xlsx` para a página para ver o seu).

![Planilha aberta no visualizador](docs/tela.png)

> Projeto em fase inicial (versão 0.x): visualiza e **edita** (digitar, formatar, desfazer, colar, salvar `.xlsx`). Fórmulas e gráficos (colunas, barras, linhas, áreas, pizza e dispersão) já funcionam.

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

## Fórmulas

Digite `=` numa célula. Funciona com **nomes em português ou inglês** (`=SOMA(A1:A3)`, `=SUM(A1:A3)`) e com o separador da região (`;` e vírgula decimal em pt-BR). Guardado no arquivo sempre no formato do Excel (inglês), e mostrado de volta no idioma da região ao editar.

- **Operadores:** `+ - * / ^ & = <> < > <= >=`, `%`, parênteses; intervalos (`A1:B5`, `A:A`, `1:3`), outras abas (`Aba2!A1`, `'Minha aba'!A1`), `$` absoluto.
- **~90 funções:** SOMA, MÉDIA, MÍNIMO, MÁXIMO, MED, CONT.NÚM, CONT.VALORES, CONTAR.VAZIO, MAIOR, MENOR, ORDEM, SE, SEERRO, SES, E, OU, NÃO, ESCOLHER, ARRED (e para cima/baixo), TRUNCAR, INT, MOD, POTÊNCIA, RAIZ, ABS, LN, LOG, EXP, SOMASE(S), CONT.SE(S), MÉDIASE, SOMARPRODUTO, PROCV, PROCH, PROCX, ÍNDICE, CORRESP, ESQUERDA, DIREITA, EXT.TEXTO, NÚM.CARACT, MAIÚSCULA, MINÚSCULA, PRI.MAIÚSCULA, ARRUMAR, CONCATENAR, CONCAT, UNIRTEXTO, SUBSTITUIR, MUDAR, LOCALIZAR, PROCURAR, REPT, EXATO, TEXTO, VALOR, É.NÚM, É.TEXTO, ÉCÉL.VAZIA, ÉERRO, É.NÃO.DISP, HOJE, AGORA, DATA, ANO, MÊS, DIA, DIA.DA.SEMANA…
- **Erros** como no Excel: `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#N/A`, `#NUM!`; referência circular vira erro em vez de travar.
- **Recalcula sozinho** quando algo muda (inclusive ao desfazer). **Inserir/excluir linhas e colunas reescreve as referências** das fórmulas, em todas as abas.
- **Ao abrir** um arquivo, o que o Excel já calculou **não é tocado**; só as fórmulas que vieram sem valor (comum em arquivos gerados por script) são calculadas.
- **Função que o motor ainda não conhece** mantém o valor guardado no arquivo, em vez de virar erro.
- Limites: sem fórmulas de matriz dinâmicas (`FILTRAR`, `CLASSIFICAR`…), sem `INDIRETO`/`DESLOC`, sem funções financeiras e estatísticas avançadas; `TEXTO` usa os códigos de formato em inglês (`dd/mm/yyyy`).

Limites do salvar: ao salvar, o que o leitor ainda não entende (formas e caixas de texto, validação de dados, comentários) **não é gravado**. Por isso o `salvar` é para planilhas feitas aqui ou simples.

API: `editavel`, `aoAlterar`, `aoSalvar`, `nomeDoArquivo`; métodos `definirCelula`, `colarTexto`, `desfazer`, `refazer`, `salvar`, `exportar`, `selecao`.

## Testes

- `npm test`: ~152 testes de lógica (formatos, leitura e gravação do xlsx, edição, fórmulas, gráficos, histórico, seleção, colar).
- `npm run e2e`: 132 verificações no navegador de verdade (teclado, mouse, área de transferência, faixa, gráficos, salvar, só leitura, redimensionar, tema). Precisa do `npm run dev` ligado e de `PLAYWRIGHT_CHROMIUM=/caminho/do/chrome`.

## Gráficos

O arquivo aberto mostra os gráficos de **colunas, barras, linhas, áreas, pizza e dispersão** no lugar certo, nos temas claro e escuro, e eles acompanham as edições nas células. No modo de edição, a aba **Inserir** cria um gráfico com os dados selecionados; clique nele para selecionar, arraste para mover, use as alças para redimensionar e **Delete** para apagar (tudo com Ctrl+Z). Ao salvar, os gráficos são gravados e abrem no Excel. Ainda não há edição das séries, eixos e cores pela tela.

## Imagens e formatação condicional

As **imagens** do arquivo aparecem no lugar; na edição, **Inserir → Imagem** coloca uma nova, que dá para mover, redimensionar (o canto mantém a proporção) e apagar.

A **formatação condicional** é mostrada e gravada: comparação com valores, texto, duplicados, maiores/menores, acima da média, fórmula, barras de dados, escala de cores e conjuntos de ícones. Na edição há um menu na aba **Início** para criar e limpar regras. Os ícones são desenhados de forma simplificada (setas ou bolinhas) e as extensões do Excel 2010+ para barras de dados são ignoradas.

## Fontes

- **Do computador:** na lista de fontes, **Usar fontes deste computador…** lê as instaladas (o navegador pede permissão). Só no Chrome/Edge de computador e em página HTTPS ou `localhost`. Os nomes e arquivos não saem do navegador.
- **Gratuitas:** a lista traz fontes do Google Fonts, baixadas quando usadas. Calibri, Cambria, Arial, Times New Roman e Courier New têm equivalentes de mesma medida (Carlito, Caladea, Arimo, Tinos, Cousine) para o texto ocupar o mesmo espaço onde a original não existe.
- **Privacidade:** baixar do Google Fonts envia o IP da pessoa ao Google. Só os nomes da lista fixa são pedidos, nunca um nome qualquer vindo do arquivo. Para não acessar a internet: `fontesDaWeb: false`.

## Formatos que abre

`abrir(bytes, nome)` (ou `lerArquivo(bytes, { nome })`) olha o **conteúdo**, não só a extensão:

- **.xlsx / .xlsm / .xltx / .xltm**: completo (estilos, fórmulas, gráficos, imagens, condicional, filtro).
- **.xls** (Excel 97–2003, BIFF8): valores, fórmulas (resultado salvo), estilos, bordas, mesclagens, larguras, painéis congelados.
- **.ods** (LibreOffice/OpenOffice): valores, fórmulas, formatos de número, estilos, mesclagens, tamanhos, painéis.
- **.csv / .tsv / .txt**: separador e codificação (UTF-8, UTF-16, Windows-1252) descobertos sozinhos; linha `sep=`; vírgula ou ponto decimal pelo arquivo; zero à esquerda e números longos (CPF, processo) ficam como texto.
- **HTML com tabela** e **Planilha XML 2003** (o "xls" que muitos sistemas exportam).

Salvar: CSV/TSV voltam como CSV/TSV (UTF-8 com BOM, para o Excel ler os acentos); os outros formatos são salvos como `.xlsx`. Ainda não abre: `.xlsb`, `.xls` do Excel 95 e arquivos com senha (a mensagem diz o que fazer).

## Abas, localizar, filtro e alça

- **Abas:** `+` cria; duplo clique renomeia; botão direito exclui. As fórmulas acompanham o nome novo (ou viram `#REF!`), e tudo se desfaz.
- **Localizar e substituir:** Ctrl+F e Ctrl+H (ou a aba Dados). Na leitura, só localizar.
- **Filtro:** Ctrl+Shift+L ou Dados → Filtro; o ▼ no cabeçalho escolhe os valores e classifica. É gravado no `.xlsx`. Filtros por condição ("maior que…") de outros programas não são lidos.
- **Alça de preenchimento:** arraste o quadradinho da seleção para continuar números, datas, "Item 1", dias e meses, ou copiar fórmulas; duplo clique preenche até o fim dos dados vizinhos.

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

## Instalação

```bash
npm install planilha
```

Pacote ESM com tipos; a única dependência é o `fflate`. A tela precisa de um navegador; `lerXlsx` e `escreverXlsx` também rodam no Node 18+.

## Uso

```ts
import { VisualizadorPlanilha } from "planilha";

const v = new VisualizadorPlanilha(document.getElementById("grade")!);
await v.abrir(await arquivo.arrayBuffer()); // bytes de um .xlsx (assíncrono: mostra o carregamento)
```

Só precisa de uma `div` com altura definida. Opções: `barraDeFormula` e `abas` (ligadas por padrão), `faixa` (desligada por padrão), `tema`, `carregando`,
`regiao` (`PT_BR` ou `EN_US`, para separador decimal, meses e dias) e `maxCelulas`.

Para editar:

```ts
const v = new VisualizadorPlanilha(div, {
  editavel: true,
  faixa: true,
  nomeDoArquivo: "vendas.xlsx",
  aoAlterar: () => marcarComoNaoSalvo(),
  aoSalvar: (bytes, nome) => enviar(bytes, nome), // sem isso, o navegador baixa o arquivo
});
```

Ao tirar da tela, chame `v.destruir()`.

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

- **Fórmulas**: faltam as de matriz dinâmica, `INDIRETO`/`DESLOC`, financeiras, estatísticas e de data avançadas (`DATADIF`, `DIATRABALHO`…).
- Formas, sparklines, comentários, hiperlinks, filtros por condição, tabelas dinâmicas, validação de dados, imprimir.
- Formatar como tabela, estilos de célula, recuo e orientação do texto, e as abas Fórmulas e Revisão.
- Ao salvar, preservar o que o leitor ainda não entende (formas, validação, comentários).
- A Calibri não vem com o Linux: lá é usada a Carlito, de mesma medida, se houver acesso ao Google Fonts.
- A aparência do desenho no canvas é conferida por captura de tela; o teste no navegador confere o comportamento e algumas cores.

## Licença

MIT. Veja `LICENSE` e `NOTICE`. Inspirado no gridcraft (storytold), sem uso do código dele; as marcas
ArtCraft/GridCraft não são usadas aqui.
