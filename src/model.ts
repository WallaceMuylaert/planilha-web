/** Modelo em memória de uma planilha. Só o que o visualizador precisa por enquanto. */

export interface Borda {
  estilo: string; // thin, medium, thick, dashed, dotted, double, hair...
  cor: string;
}

export interface Estilo {
  negrito: boolean;
  italico: boolean;
  sublinhado: boolean;
  tachado: boolean;
  fonte: string;
  tamanho: number; // pontos
  cor: string; // #rrggbb
  /** O arquivo não definiu cor para a fonte ("automática"): o tema escolhe. */
  corAutomatica: boolean;
  fundo: string | null;
  alinhamentoH: "general" | "left" | "center" | "right" | "justify" | "fill";
  alinhamentoV: "top" | "center" | "bottom";
  quebra: boolean;
  /** Recuo do texto (níveis do Excel, de 1 a 15), à esquerda ou à direita. */
  recuo?: number | undefined;
  /** Orientação do texto em graus: de -90 a 90 (positivo sobe); 255 = letras empilhadas. */
  rotacao?: number | undefined;
  formato: string; // código de formato numérico
  bordas: { esq?: Borda | undefined; dir?: Borda | undefined; cima?: Borda | undefined; baixo?: Borda | undefined };
}

export type Valor = string | number | boolean | null;

export interface Celula {
  valor: Valor;
  /** Texto já formatado pelo código de formato. */
  texto: string;
  estilo: number; // índice em Planilha.estilos
  erro?: boolean;
  /** Fórmula como está no arquivo, sem o "=" (guardada para não se perder ao salvar). */
  formula?: string;
  /** Só na célula de origem de um resultado que se espalha (`=CLASSIFICAR(...)`): quantas linhas e colunas ele ocupa. */
  derrame?: { filas: number; cols: number };
  /** Só nas células preenchidas por um derrame: a origem. Não é dado do usuário; some e volta a cada cálculo. */
  deOrigem?: { l: number; c: number };
}

/** Planilhas que têm resultados derramados: nelas todo recálculo é completo (a ordem e as células vizinhas importam). */
export const PLANILHAS_COM_DERRAME = new WeakSet<object>();

/** Depois de ler um arquivo: marca as células cobertas por fórmulas de matriz (`t="array" ref=...`) como derramadas. */
export function marcarDerrames(p: { abas: Aba[] }): void {
  for (const aba of p.abas) {
    for (const [k, cel] of aba.celulas) {
      const d = cel.derrame;
      if (!d) continue;
      const i = k.indexOf(",");
      const l0 = +k.slice(0, i);
      const c0 = +k.slice(i + 1);
      PLANILHAS_COM_DERRAME.add(p);
      for (let l = l0; l < l0 + d.filas; l++) {
        for (let c = c0; c < c0 + d.cols; c++) {
          if (l === l0 && c === c0) continue;
          const x = aba.celulas.get(`${l},${c}`);
          if (x && x.formula === undefined) x.deOrigem = { l: l0, c: c0 };
        }
      }
    }
  }
}

export interface Intervalo {
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}

export interface Mesclagem {
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}

export type TipoGrafico = "coluna" | "barra" | "linha" | "area" | "pizza" | "dispersao";

export interface SerieGrafico {
  /** Nome fixo (quando não vem de uma célula). */
  nome?: string | undefined;
  /** Referência da célula com o nome, ex.: 'Vendas'!$B$1 */
  nomeRef?: string | undefined;
  /** Referência dos rótulos (categorias), ex.: 'Vendas'!$A$2:$A$5 */
  categorias?: string | undefined;
  /** Referência dos valores (no de dispersão, o eixo Y). */
  valores: string;
  /** Só na dispersão: referência do eixo X. */
  x?: string | undefined;
  cor?: string | undefined;
  /** Valores guardados no arquivo, usados se a referência não puder ser lida. */
  cacheValores?: Array<number | null> | undefined;
  cacheCategorias?: string[] | undefined;
}

export interface Grafico {
  tipo: TipoGrafico;
  titulo: string | null;
  series: SerieGrafico[];
  /** "r" direita, "b" embaixo, "t" em cima, "l" esquerda; null sem legenda. */
  legenda: "r" | "b" | "t" | "l" | null;
  empilhado: boolean;
  /** Canto superior esquerdo: célula + deslocamento em px dentro dela. */
  l: number;
  c: number;
  dx: number;
  dy: number;
  /** Tamanho em px. */
  largura: number;
  altura: number;
  /** XML original do arquivo: se o gráfico não foi alterado na estrutura, é gravado como veio (preserva o estilo do Excel). */
  xmlOriginal?: string | undefined;
}

export interface Aba {
  nome: string;
  /** Aba oculta: não aparece na barra de abas, mas os dados continuam (e são gravados). */
  oculta?: "hidden" | "veryHidden" | undefined;
  /** O arquivo tinha mais células que o limite da leitura: só uma parte foi carregada. */
  cortada?: boolean | undefined;
  linhas: number; // quantidade usada
  colunas: number;
  celulas: Map<string, Celula>; // chave "l,c" (0-based)
  largurasColunas: Map<number, number>; // px
  alturasLinhas: Map<number, number>; // px
  larguraPadrao: number;
  alturaPadrao: number;
  mesclagens: Mesclagem[];
  congelarLinhas: number;
  congelarColunas: number;
  ocultaLinhas: Set<number>;
  ocultaColunas: Set<number>;
  /** Nível de agrupamento de cada linha e coluna (1 a 7); o que não está no mapa está fora de grupos. */
  nivelLinhas?: Map<number, number> | undefined;
  nivelColunas?: Map<number, number> | undefined;
  mostrarGrade: boolean;
  graficos?: Grafico[] | undefined;
  imagens?: Imagem[] | undefined;
  condicionais?: RegraCondicional[] | undefined;
  filtro?: Filtro | undefined;
  validacoes?: Validacao[] | undefined;
  tabelas?: Tabela[] | undefined;
  /** Notas (comentários) por célula, chave "l,c". */
  comentarios?: Map<string, Comentario> | undefined;
  /** Hiperlinks por célula, chave "l,c". */
  links?: Map<string, Link> | undefined;
  /** Configuração de página (orientação, ajuste, área de impressão, linhas repetidas). */
  impressao?: ConfigImpressao | undefined;
  /** Nomes definidos só desta aba (escopo local). */
  nomes?: NomeDefinido[] | undefined;
}

/** Nome definido: `ref` é a fórmula do Excel que ele representa (ex.: Dados!$A$1:$B$5, ou 1.21), sem o "=". */
export interface NomeDefinido {
  nome: string;
  ref: string;
}

import type { Papel } from "./papel";

export interface ConfigImpressao {
  paisagem?: boolean | undefined;
  /** Encolhe para caber na largura de uma página. */
  ajustarLargura?: boolean | undefined;
  /** Só este intervalo é impresso. */
  area?: Intervalo | undefined;
  /** Linhas repetidas no alto de cada página (0-based, inclusivas). */
  repetirLinhas?: { l1: number; l2: number } | undefined;
  /** Cabeçalho e rodapé no formato do Excel (`&LEsq&CCentro&RDir`, `&P` página, `&N` total, `&D` data, `&A` aba, `&F` arquivo). */
  cabecalho?: string | undefined;
  rodape?: string | undefined;
  /** Primeira página com cabeçalho e rodapé próprios (podem ficar vazios). */
  primeiraDiferente?: boolean | undefined;
  cabecalhoPrimeira?: string | undefined;
  rodapePrimeira?: string | undefined;
  /** Páginas pares com cabeçalho e rodapé próprios (podem ficar vazios). */
  paresDiferentes?: boolean | undefined;
  cabecalhoPar?: string | undefined;
  rodapePar?: string | undefined;
  /** Tamanho do papel (o padrão é A4). */
  papel?: Papel | undefined;
  /** Margens em polegadas, como no .xlsx. */
  margens?: { esq: number; dir: number; cima: number; baixo: number } | undefined;
}

export interface Planilha {
  abas: Aba[];
  /** Nomes definidos da pasta de trabalho (escopo global). */
  nomes?: NomeDefinido[] | undefined;
  estilos: Estilo[];
  /** Cores do tema do arquivo (12, na ordem do .xlsx: escuro 1, claro 1, escuro 2, claro 2, destaque 1 a 6...). */
  tema?: string[] | undefined;
}

/** Quantas células a leitura carrega por padrão (cerca de 250 mil linhas de 8 colunas). */
export const LIMITE_DE_CELULAS = 2_000_000;

export const chave = (l: number, c: number): string => `${l},${c}`;

/** Imagem solta sobre a planilha (mesma ancoragem dos gráficos). */
export interface Imagem {
  tipo: "imagem";
  mime: string;
  dados: Uint8Array;
  nome?: string | undefined;
  l: number;
  c: number;
  dx: number;
  dy: number;
  largura: number;
  altura: number;
}

/** Objeto que flutua sobre as células: gráfico ou imagem. */
export type Flutuante = Grafico | Imagem;

/** O que uma regra condicional muda na aparência da célula ("dxf" do Excel). */
export interface EstiloCondicional {
  cor?: string | undefined;
  fundo?: string | undefined;
  negrito?: boolean | undefined;
  italico?: boolean | undefined;
  sublinhado?: boolean | undefined;
  tachado?: boolean | undefined;
  formato?: string | undefined;
  bordas?: Estilo["bordas"] | undefined;
}

/** Ponto de referência das escalas, barras e ícones: min, max, num, percent, percentile ou formula. */
export interface Cfvo {
  tipo: string;
  valor?: string | undefined;
  /** false = "maior que" em vez de "maior ou igual" (conjuntos de ícones). */
  gte?: boolean | undefined;
}

/** Regra de formatação condicional. `tipo` usa os nomes do .xlsx (cellIs, expression, colorScale...). */
export interface RegraCondicional {
  intervalos: Intervalo[];
  tipo: string;
  prioridade: number;
  pararSeVerdadeiro?: boolean | undefined;
  operador?: string | undefined;
  formulas?: string[] | undefined;
  estilo?: EstiloCondicional | undefined;
  texto?: string | undefined;
  periodo?: string | undefined;
  rank?: number | undefined;
  percentual?: boolean | undefined;
  inferior?: boolean | undefined;
  acima?: boolean | undefined;
  igual?: boolean | undefined;
  desvio?: number | undefined;
  cfvo?: Cfvo[] | undefined;
  cores?: string[] | undefined;
  icones?: string | undefined;
  inverter?: boolean | undefined;
  mostrarValor?: boolean | undefined;
}

/** Filtro da aba: a primeira linha do intervalo é o cabeçalho. Em cada coluna, os textos que continuam visíveis. */
export interface Filtro {
  intervalo: Intervalo;
  /** Filtro do cabeçalho de uma tabela (gravado dentro dela, não na aba). */
  tabela?: string | undefined;
  colunas: Map<number, Set<string>>;
}

/** Validação de dados (lista suspensa, número inteiro, data...). Nomes de `tipo` e `operador` iguais aos do .xlsx. */
export interface Validacao {
  intervalos: Intervalo[];
  tipo: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom" | "any";
  /** between (padrão), notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual. */
  operador?: string | undefined;
  /** Sem o "=". Na lista: `"Sim,Não"` (itens entre aspas) ou uma referência como `$A$1:$A$5`. */
  formula1?: string | undefined;
  formula2?: string | undefined;
  permitirVazio: boolean;
  /** Mostrar a seta da lista suspensa (no arquivo é o contrário: showDropDown="1" esconde). */
  mostrarSeta: boolean;
  mostrarErro: boolean;
  estiloErro?: "stop" | "warning" | "information" | undefined;
  tituloErro?: string | undefined;
  mensagemErro?: string | undefined;
  mostrarEntrada: boolean;
  tituloEntrada?: string | undefined;
  mensagemEntrada?: string | undefined;
}

/** Tabela do Excel ("Formatar como tabela"): intervalo com cabeçalho, nome, estilo e faixas. */
export interface Tabela {
  /** Nome usado nas fórmulas (displayName), ex.: Tabela1. */
  nome: string;
  intervalo: Intervalo;
  /** Estilo do Excel, ex.: TableStyleMedium2; null = sem estilo. */
  estilo: string | null;
  cabecalho: boolean;
  totais: boolean;
  linhasZebradas: boolean;
  colunasZebradas: boolean;
  primeiraColuna: boolean;
  ultimaColuna: boolean;
  /** Na linha de totais: função (sum, average...) ou rótulo, por coluna. */
  totaisColunas?: Array<{ funcao?: string | undefined; rotulo?: string | undefined }> | undefined;
}

/** Nota presa a uma célula (o "comentário" clássico do Excel). */
export interface Comentario {
  autor: string;
  texto: string;
}

/** Hiperlink: endereço externo (https, mailto) ou lugar da própria planilha ("Aba!A1"). */
export interface Link {
  url?: string | undefined;
  local?: string | undefined;
  dica?: string | undefined;
}
