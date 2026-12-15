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
}

export interface Planilha {
  abas: Aba[];
  estilos: Estilo[];
}

export const chave = (l: number, c: number): string => `${l},${c}`;
