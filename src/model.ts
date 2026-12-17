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
  mostrarGrade: boolean;
  graficos?: Grafico[] | undefined;
  imagens?: Imagem[] | undefined;
  condicionais?: RegraCondicional[] | undefined;
  filtro?: Filtro | undefined;
}

export interface Planilha {
  abas: Aba[];
  estilos: Estilo[];
}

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
  colunas: Map<number, Set<string>>;
}
