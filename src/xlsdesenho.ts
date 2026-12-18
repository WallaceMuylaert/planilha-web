import type { Imagem, Link } from "./model";

/** Links (HLINK) e imagens (Escher: MSODRAWINGGROUP + MSODRAWING) do .xls. Só o que dá para ler com segurança. */

const u16 = (d: Uint8Array, o: number): number => d[o]! | (d[o + 1]! << 8);
const u32 = (d: Uint8Array, o: number): number => (d[o]! | (d[o + 1]! << 8) | (d[o + 2]! << 16) | (d[o + 3]! << 24)) >>> 0;

function textoUtf16(d: Uint8Array, o: number, chars: number): string {
  let s = "";
  for (let i = 0; i < chars && o + i * 2 + 1 < d.length; i++) s += String.fromCharCode(u16(d, o + i * 2));
  return s.replace(/\0+$/, "");
}

export interface LinkXls {
  l1: number;
  l2: number;
  c1: number;
  c2: number;
  link: Link;
}

/** Registro HLINK (0x01B8). Links para arquivos do computador (moniker de arquivo) são ignorados. */
export function lerHlink(d: Uint8Array): LinkXls | null {
  if (d.length < 32) return null;
  const flags = u32(d, 28);
  let o = 32;
  const cadeia = (): string | null => {
    if (o + 4 > d.length) return null;
    const n = u32(d, o);
    o += 4;
    if (n > 8192 || o + n * 2 > d.length) return null;
    const s = textoUtf16(d, o, n);
    o += n * 2;
    return s;
  };
  if (flags & 0x10 && cadeia() === null) return null; // texto de exibição: o da célula vale; a dica vem em outro registro
  if (flags & 0x80 && cadeia() === null) return null;
  let url: string | null = null;
  if (flags & 0x01) {
    if (flags & 0x100) url = cadeia();
    else {
      if (o + 20 > d.length) return null;
      const urlMoniker = d[o] === 0xe0 && d[o + 1] === 0xc9 && d[o + 2] === 0xea && d[o + 3] === 0x79;
      o += 16;
      const len = u32(d, o);
      o += 4;
      if (urlMoniker) {
        const fim = Math.min(d.length, o + len);
        let s = "";
        for (let i = o; i + 1 < fim; i += 2) {
          const ch = u16(d, i);
          if (ch === 0) break;
          s += String.fromCharCode(ch);
        }
        url = s;
      }
      o += len;
    }
  }
  const local = flags & 0x08 ? cadeia() : null;
  if (!url && !local) return null;
  const link: Link = {};
  if (url) link.url = url + (local ? `#${local}` : "");
  else if (local) link.local = local;
  return { l1: u16(d, 0), l2: u16(d, 2), c1: u16(d, 4), c2: u16(d, 6), link };
}

/** Registro HLINKTOOLTIP (0x0800): a dica do link, para o primeiro intervalo. */
export function lerDicaDeLink(d: Uint8Array): { l: number; c: number; dica: string } | null {
  if (d.length < 14) return null;
  const dica = textoUtf16(d, 12, (d.length - 12) >> 1);
  return dica ? { l: u16(d, 4), c: u16(d, 8), dica } : null;
}

// ------------------------------------------------------------------ Escher

interface RegEscher {
  tipo: number;
  inst: number;
  ver: number;
  corpo: Uint8Array;
}

/** Percorre os registros Escher; os recipientes (versão 0xF) são abertos recursivamente. */
function percorrer(d: Uint8Array, aoVer: (r: RegEscher) => void, prof = 0): void {
  for (let o = 0; o + 8 <= d.length && prof < 8; ) {
    const vi = u16(d, o);
    const tipo = u16(d, o + 2);
    const len = u32(d, o + 4);
    const corpo = d.subarray(o + 8, Math.min(d.length, o + 8 + len));
    const r: RegEscher = { tipo, inst: vi >> 4, ver: vi & 15, corpo };
    aoVer(r);
    if (r.ver === 0xf) percorrer(corpo, aoVer, prof + 1);
    o += 8 + len;
  }
}

const PNG = [0x89, 0x50, 0x4e, 0x47];
const JPEG = [0xff, 0xd8, 0xff];
const comeca = (d: Uint8Array, o: number, m: number[]): boolean => m.every((b, i) => d[o + i] === b);

/** Imagens do grupo de desenhos da pasta (BSE de PNG e JPEG), na ordem: a figura `n` das formas é a de índice n-1. */
export function lerGrupoDeDesenhos(d: Uint8Array): Array<{ mime: string; dados: Uint8Array } | null> {
  const fig: Array<{ mime: string; dados: Uint8Array } | null> = [];
  percorrer(d, (r) => {
    if (r.tipo !== 0xf007 || r.corpo.length < 36) return;
    const nome = r.corpo[33]!;
    const blip = r.corpo.subarray(36 + nome);
    let achada: { mime: string; dados: Uint8Array } | null = null;
    if (blip.length >= 8 + 17) {
      const tamanho = u32(blip, 4);
      const corpo = blip.subarray(8, Math.min(blip.length, 8 + tamanho));
      for (const desloc of [17, 33]) {
        if (comeca(corpo, desloc, PNG)) achada = { mime: "image/png", dados: corpo.subarray(desloc) };
        else if (comeca(corpo, desloc, JPEG)) achada = { mime: "image/jpeg", dados: corpo.subarray(desloc) };
        if (achada) break;
      }
    }
    fig.push(achada);
  });
  return fig;
}

export interface FormaXls {
  /** Número da figura (1 = a primeira do grupo) ou 0 se a forma não é uma figura. */
  figura: number;
  c1: number;
  dx1: number;
  l1: number;
  dy1: number;
  c2: number;
  dx2: number;
  l2: number;
  dy2: number;
}

/** Formas de um registro MSODRAWING da aba: só as que têm figura e âncora. */
export function lerFormas(d: Uint8Array): FormaXls[] {
  const out: FormaXls[] = [];
  let atual: { figura: number; ancora?: Uint8Array } | null = null;
  const fechar = (): void => {
    if (atual?.ancora && atual.figura > 0 && atual.ancora.length >= 18) {
      const a = atual.ancora;
      out.push({ figura: atual.figura, c1: u16(a, 2), dx1: u16(a, 4), l1: u16(a, 6), dy1: u16(a, 8), c2: u16(a, 10), dx2: u16(a, 12), l2: u16(a, 14), dy2: u16(a, 16) });
    }
    atual = null;
  };
  percorrer(d, (r) => {
    if (r.tipo === 0xf004) {
      fechar();
      atual = { figura: 0 };
    } else if (atual && r.tipo === 0xf00b) {
      for (let i = 0; i < r.inst && 6 * i + 6 <= r.corpo.length; i++) {
        if ((u16(r.corpo, 6 * i) & 0x3fff) === 0x0104) atual.figura = u32(r.corpo, 6 * i + 2);
      }
    } else if (atual && r.tipo === 0xf010) atual.ancora = r.corpo;
  });
  fechar();
  return out;
}

export type { Imagem };
