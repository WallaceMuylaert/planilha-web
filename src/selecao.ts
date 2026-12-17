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

/** Bloco de dados ao redor de uma célula (como Ctrl+* no Excel): cresce enquanto houver conteúdo encostado. */
export function regiaoAtual(aba: Aba, p: Posicao): Intervalo {
  let r: Intervalo = { l1: p.l, c1: p.c, l2: p.l, c2: p.c };
  const cheia = (l: number, c: number): boolean => !vazia(aba, l, c);
  for (let volta = 0; volta < 10_000; volta++) {
    const n = { ...r };
    const ativa = (l: number, c: number): boolean => l >= 0 && c >= 0 && cheia(l, c);
    for (let c = r.c1 - 1; c <= r.c2 + 1; c++) {
      if (ativa(r.l1 - 1, c)) n.l1 = r.l1 - 1;
      if (ativa(r.l2 + 1, c)) n.l2 = r.l2 + 1;
    }
    for (let l = r.l1 - 1; l <= r.l2 + 1; l++) {
      if (ativa(l, r.c1 - 1)) n.c1 = r.c1 - 1;
      if (ativa(l, r.c2 + 1)) n.c2 = r.c2 + 1;
    }
    if (n.l1 === r.l1 && n.l2 === r.l2 && n.c1 === r.c1 && n.c2 === r.c2) break;
    r = n;
  }
  return r;
}

/** Se a primeira linha parece título (texto sobre uma coluna de números), devolve o intervalo sem ela. */
/**
 * A 1ª linha do intervalo parece cabeçalho? (palpite parecido com o do Excel): em alguma coluna, texto em cima
 * e número embaixo; ou a 1ª linha em negrito e a 2ª não.
 */
export function pareceCabecalho(aba: Aba, i: Intervalo, negrito: (estilo: number) => boolean): boolean {
  if (i.l2 <= i.l1) return false;
  let negritoEmCima = true;
  let negritoEmbaixo = false;
  for (let c = i.c1; c <= i.c2; c++) {
    const a = aba.celulas.get(`${i.l1},${c}`);
    const b = aba.celulas.get(`${i.l1 + 1},${c}`);
    if (typeof a?.valor === "string" && typeof b?.valor === "number") return true;
    if (a && !negrito(a.estilo)) negritoEmCima = false;
    if (b && negrito(b.estilo)) negritoEmbaixo = true;
  }
  return negritoEmCima && !negritoEmbaixo && [...Array(i.c2 - i.c1 + 1).keys()].some((k) => aba.celulas.has(`${i.l1},${i.c1 + k}`));
}

export function semCabecalho(aba: Aba, i: Intervalo, col: number): Intervalo {
  if (i.l2 <= i.l1) return i;
  const a = aba.celulas.get(`${i.l1},${col}`)?.valor;
  const b = aba.celulas.get(`${i.l1 + 1},${col}`)?.valor;
  return typeof a === "string" && typeof b === "number" ? { ...i, l1: i.l1 + 1 } : i;
}
