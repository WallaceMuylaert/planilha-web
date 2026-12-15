/** Lógica pura de redimensionar colunas e linhas pelo cabeçalho (sem DOM, para testar). */

export interface Divisa {
  /** Índice da coluna ou linha que fica à esquerda/acima da divisa. */
  indice: number;
}

/**
 * Acha a divisa (borda direita da coluna, ou borda de baixo da linha) mais perto do ponteiro.
 * `bordas` traz a posição na tela de cada divisa visível; `tolerancia` é a distância aceita em px.
 */
export function divisaProxima(bordas: Array<{ indice: number; pos: number; tamanho: number }>, ponteiro: number, tolerancia = 4): Divisa | null {
  let melhor: { indice: number; dist: number } | null = null;
  for (const b of bordas) {
    if (b.tamanho <= 0) continue; // colunas ocultas não têm divisa própria
    const dist = Math.abs(b.pos - ponteiro);
    if (dist <= tolerancia && (!melhor || dist < melhor.dist)) melhor = { indice: b.indice, dist };
  }
  return melhor ? { indice: melhor.indice } : null;
}

/** Novo tamanho ao arrastar: tamanho inicial + deslocamento, nunca abaixo do mínimo. */
export function tamanhoArrastado(inicial: number, deslocamento: number, minimo = 4): number {
  return Math.max(minimo, Math.round(inicial + deslocamento));
}

/** Largura ideal da coluna: a maior medida de texto mais a folga, com piso. */
export function larguraIdeal(medidas: number[], folga = 8, minimo = 20): number {
  const maior = medidas.reduce((a, b) => Math.max(a, b), 0);
  return Math.max(minimo, Math.ceil(maior + folga));
}
