import type { Aba, Intervalo } from "./model";

export interface Posicao {
  l: number;
  c: number;
}

export const MAX_LINHAS = 1_048_576;
export const MAX_COLUNAS = 16_384;

export function intervaloEntre(a: Posicao, b: Posicao): Intervalo {
  return { l1: Math.min(a.l, b.l), c1: Math.min(a.c, b.c), l2: Math.max(a.l, b.l), c2: Math.max(a.c, b.c) };
}

/** Aumenta o intervalo até conter por inteiro as células mescladas que ele toca (o Excel faz o mesmo). */
export function expandirMesclagens(aba: Aba, i: Intervalo): Intervalo {
  let r = { ...i };
  let mudou = true;
  while (mudou) {
    mudou = false;
    for (const m of aba.mesclagens) {
      const toca = m.l1 <= r.l2 && m.l2 >= r.l1 && m.c1 <= r.c2 && m.c2 >= r.c1;
      if (!toca) continue;
      const n = { l1: Math.min(r.l1, m.l1), c1: Math.min(r.c1, m.c1), l2: Math.max(r.l2, m.l2), c2: Math.max(r.c2, m.c2) };
      if (n.l1 !== r.l1 || n.c1 !== r.c1 || n.l2 !== r.l2 || n.c2 !== r.c2) {
        r = n;
        mudou = true;
      }
    }
  }
  return r;
}

const vazia = (aba: Aba, l: number, c: number): boolean => {
  const cel = aba.celulas.get(`${l},${c}`);
  return !cel || cel.valor === null || cel.valor === "";
};

/** Ctrl + seta: anda até a borda do bloco de dados (ou até a próxima ilha de dados, ou até o fim da planilha). */
export function irParaBorda(aba: Aba, p: Posicao, dl: number, dc: number): Posicao {
  const dentro = (l: number, c: number): boolean => l >= 0 && c >= 0 && l < MAX_LINHAS && c < MAX_COLUNAS;
  let { l, c } = p;
  const proxima = (): Posicao => ({ l: l + dl, c: c + dc });
  let n = proxima();
  if (!dentro(n.l, n.c)) return p;
  if (!vazia(aba, p.l, p.c) && !vazia(aba, n.l, n.c)) {
    while (dentro(l + dl, c + dc) && !vazia(aba, l + dl, c + dc)) {
      l += dl;
      c += dc;
    }
    return { l, c };
  }
  l = n.l;
  c = n.c;
  const limiteL = Math.max(aba.linhas, 1);
  const limiteC = Math.max(aba.colunas, 1);
  while (vazia(aba, l, c)) {
    n = { l: l + dl, c: c + dc };
    if (!dentro(n.l, n.c)) return { l, c };
    // além dos dados não há nada a achar: vai direto à borda
    if ((dl > 0 && l >= limiteL) || (dc > 0 && c >= limiteC)) return dl > 0 ? { l: MAX_LINHAS - 1, c } : { l, c: MAX_COLUNAS - 1 };
    l = n.l;
    c = n.c;
  }
  return { l, c };
}

export type Tecla = "ArrowUp" | "ArrowDown" | "ArrowLeft" | "ArrowRight";

const DIRECAO: Record<Tecla, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

/** Posição depois de apertar uma seta (com ou sem Ctrl). Nunca sai da planilha. */
export function moverSeta(aba: Aba, p: Posicao, tecla: Tecla, ctrl: boolean): Posicao {
  const [dl, dc] = DIRECAO[tecla];
  if (ctrl) return irParaBorda(aba, p, dl, dc);
  return { l: Math.min(MAX_LINHAS - 1, Math.max(0, p.l + dl)), c: Math.min(MAX_COLUNAS - 1, Math.max(0, p.c + dc)) };
}
