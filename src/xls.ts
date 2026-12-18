import { LIMITE_DE_CELULAS } from "./model";
import { Construtor } from "./construir";
import { INDEXADAS } from "./cores";
import type { Borda, Celula, Estilo, Planilha } from "./model";
import { decodificarFormula } from "./xlsbformula";
import { lerDicaDeLink, lerFormas, lerGrupoDeDesenhos, lerHlink } from "./xlsdesenho";
import { resolverTamanho } from "./xlsx";
import type { Imagem, Link } from "./model";
import { FORMATOS_EMBUTIDOS, PT_BR, type Regiao } from "./numfmt";

/** Leitor de .xls (Excel 97-2003, BIFF8 dentro de um arquivo composto OLE): valores, formatos, fontes, cores, bordas, mesclagens, tamanhos e painéis. Fórmulas vêm só com o resultado salvo. */

const ASSINATURA_OLE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
export const ehOle = (b: Uint8Array): boolean => ASSINATURA_OLE.every((x, i) => b[i] === x);

// ------------------------------------------------------------------ arquivo composto (CFB)

const FIM = 0xfffffffe;

export function lerFluxoOle(bytes: Uint8Array, nomes: string[]): Uint8Array | null {
  const d = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u32 = (o: number): number => d.getUint32(o, true);
  const tamSetor = 1 << d.getUint16(0x1e, true);
  const tamMini = 1 << d.getUint16(0x20, true);
  const corte = u32(0x38);
  const setor = (n: number): number => (n + 1) * tamSetor;
  // DIFAT: 109 no cabeçalho e o resto encadeado
  const difat: number[] = [];
  for (let i = 0; i < 109; i++) difat.push(u32(0x4c + i * 4));
  for (let s = u32(0x44), voltas = 0; s < FIM && voltas < 10_000; voltas++) {
    const o = setor(s);
    for (let i = 0; i < tamSetor / 4 - 1; i++) difat.push(u32(o + i * 4));
    s = u32(o + tamSetor - 4);
  }
  const fat: number[] = [];
  for (const s of difat.slice(0, u32(0x2c))) {
    const o = setor(s);
    if (o + tamSetor > bytes.length) break;
    for (let i = 0; i < tamSetor / 4; i++) fat.push(u32(o + i * 4));
  }
  const cadeia = (inicio: number, tabela: number[]): number[] => {
    const lista: number[] = [];
    const vistos = new Set<number>();
    for (let s = inicio; s < FIM && !vistos.has(s) && s < tabela.length + 1; s = tabela[s] ?? FIM) {
      vistos.add(s);
      lista.push(s);
    }
    return lista;
  };
  const juntar = (setores: number[], tam: number, base: (n: number) => number, fonte: Uint8Array): Uint8Array => {
    const saida = new Uint8Array(setores.length * tam);
    setores.forEach((s, i) => saida.set(fonte.subarray(base(s), base(s) + tam), i * tam));
    return saida;
  };
  const diretorio = juntar(cadeia(u32(0x30), fat), tamSetor, setor, bytes);
  const dd = new DataView(diretorio.buffer);
  const entradas: Array<{ nome: string; tipo: number; inicio: number; tamanho: number }> = [];
  for (let o = 0; o + 128 <= diretorio.length; o += 128) {
    const len = dd.getUint16(o + 64, true);
    let nome = "";
    for (let i = 0; i < Math.max(0, len / 2 - 1); i++) nome += String.fromCharCode(dd.getUint16(o + i * 2, true));
    entradas.push({ nome, tipo: diretorio[o + 66]!, inicio: dd.getUint32(o + 116, true), tamanho: dd.getUint32(o + 120, true) });
  }
  const raiz = entradas.find((e) => e.tipo === 5);
  const alvo = entradas.find((e) => e.tipo === 2 && nomes.includes(e.nome));
  if (!alvo) return null;
  if (alvo.tamanho >= corte || !raiz) return juntar(cadeia(alvo.inicio, fat), tamSetor, setor, bytes).subarray(0, alvo.tamanho);
  const miniFat: number[] = [];
  const mf = juntar(cadeia(u32(0x3c), fat), tamSetor, setor, bytes);
  for (let i = 0; i + 4 <= mf.length; i += 4) miniFat.push(new DataView(mf.buffer).getUint32(i, true));
  const miniFluxo = juntar(cadeia(raiz.inicio, fat), tamSetor, setor, bytes);
  return juntar(cadeia(alvo.inicio, miniFat), tamMini, (n) => n * tamMini, miniFluxo).subarray(0, alvo.tamanho);
}

// ------------------------------------------------------------------ BIFF8

interface Registro {
  tipo: number;
  dados: Uint8Array;
  /** Registros CONTINUE que vêm logo depois (textos longos da SST). */
  continuacoes: Uint8Array[];
  pos: number;
}

function registros(fluxo: Uint8Array): Registro[] {
  const d = new DataView(fluxo.buffer, fluxo.byteOffset, fluxo.byteLength);
  const lista: Registro[] = [];
  for (let o = 0; o + 4 <= fluxo.length; ) {
    const tipo = d.getUint16(o, true);
    const len = d.getUint16(o + 2, true);
    const dados = fluxo.subarray(o + 4, o + 4 + len);
    if (tipo === 0x003c && lista.length) lista[lista.length - 1]!.continuacoes.push(dados);
    else lista.push({ tipo, dados, continuacoes: [], pos: o });
    o += 4 + len;
  }
  return lista;
}

/** Os dados de um registro com as continuações emendadas (desenhos grandes vêm em vários CONTINUE). */
function juntarRegistro(r: Registro): Uint8Array {
  if (!r.continuacoes.length) return r.dados;
  const partes = [r.dados, ...r.continuacoes];
  const out = new Uint8Array(partes.reduce((s, p) => s + p.length, 0));
  let o = 0;
  for (const p of partes) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

/** Leitor que atravessa as continuações: no começo de cada uma, um texto em andamento traz de novo o byte de compressão. */
class Cursor {
  #partes: Uint8Array[];
  #i = 0;
  #o = 0;
  constructor(partes: Uint8Array[]) {
    this.#partes = partes;
  }
  get #atual(): Uint8Array {
    return this.#partes[this.#i] ?? new Uint8Array();
  }
  #avancarSeFim(): boolean {
    if (this.#o >= this.#atual.length && this.#i < this.#partes.length - 1) {
      this.#i++;
      this.#o = 0;
      return true;
    }
    return false;
  }
  get fim(): boolean {
    return this.#i >= this.#partes.length - 1 && this.#o >= this.#atual.length;
  }
  u8(): number {
    this.#avancarSeFim();
    return this.#atual[this.#o++] ?? 0;
  }
  u16(): number {
    return this.u8() | (this.u8() << 8);
  }
  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0;
  }
  pular(n: number): void {
    for (let k = 0; k < n; k++) this.u8();
  }
  caracteres(n: number, largo: boolean): string {
    let s = "";
    let wide = largo;
    for (let k = 0; k < n; k++) {
      if (this.#o >= this.#atual.length && this.#avancarSeFim()) wide = (this.u8() & 1) === 1;
      s += String.fromCharCode(wide ? this.u16() : this.u8());
    }
    return s;
  }
  /** XLUnicodeString (com u16 ou u8 de tamanho). */
  texto(tam8 = false): string {
    const n = tam8 ? this.u8() : this.u16();
    const f = this.u8();
    const runs = f & 0x08 ? this.u16() : 0;
    const ext = f & 0x04 ? this.u32() : 0;
    const s = this.caracteres(n, (f & 1) === 1);
    this.pular(runs * 4 + ext);
    return s;
  }
}

export const ERROS: Record<number, string> = { 0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!", 0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A" };
export const BORDAS = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
export const HORIZ: Array<Estilo["alinhamentoH"]> = ["general", "left", "center", "right", "fill", "justify", "center", "justify"];

export function rk(v: number): number {
  const n = v & 2 ? v >> 2 : (() => {
    const b = new DataView(new ArrayBuffer(8));
    b.setUint32(4, v & 0xfffffffc, true);
    return b.getFloat64(0, true);
  })();
  return v & 1 ? n / 100 : n;
}

export interface OpcoesXls {
  regiao?: Regiao;
  maxCelulas?: number;
}

export function lerXls(bytes: Uint8Array, opcoes: OpcoesXls = {}): Planilha {
  const fluxo = lerFluxoOle(bytes, ["Workbook", "Book"]);
  if (!fluxo) throw new Error("Arquivo .xls inválido (ou é outro documento do Office).");
  const regs = registros(fluxo);
  const bof = regs[0];
  if (!bof || bof.tipo !== 0x0809 || new DataView(bof.dados.buffer, bof.dados.byteOffset).getUint16(0, true) !== 0x0600) {
    throw new Error("Esta versão do .xls (Excel 95 ou anterior) ainda não é suportada. Abra no Excel e salve como .xlsx.");
  }
  const b = new Construtor(opcoes.regiao ?? PT_BR);
  const maxCelulas = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;

  const paleta = [...INDEXADAS];
  const fontes: Array<Partial<Estilo>> = [];
  const formatos = new Map<number, string>();
  const xfs: Array<Partial<Estilo>> = [];
  const sst: string[] = [];
  const abas: Array<{ nome: string; pos: number; oculta: boolean }> = [];
  let base1904 = false;
  const todasAbas: string[] = [];
  const nomesBrutos: Array<{ nome: string; rgce: Uint8Array; itab: number; embutido: boolean }> = []; // na ordem do arquivo: PtgName usa o número
  const supInterna: boolean[] = [];
  const xtis: Array<{ sup: number; a: number; b: number }> = [];
  let figuras: Array<{ mime: string; dados: Uint8Array } | null> = [];

  const cor = (i: number): string | undefined => (i >= 8 && i < 64 ? paleta[i] : i < 8 ? paleta[i] : undefined);

  let k = 1;
  for (; k < regs.length && regs[k]!.tipo !== 0x000a; k++) {
    const r = regs[k]!;
    const d = new DataView(r.dados.buffer, r.dados.byteOffset, r.dados.byteLength);
    const c = new Cursor([r.dados, ...r.continuacoes]);
    switch (r.tipo) {
      case 0x002f: throw new Error("Este .xls está protegido por senha.");
      case 0x0022: base1904 = d.getUint16(0, true) === 1; break;
      case 0x0092: {
        const n = d.getUint16(0, true);
        for (let i = 0; i < n; i++) paleta[8 + i] = `#${[0, 1, 2].map((j) => r.dados[2 + i * 4 + j]!.toString(16).padStart(2, "0")).join("").toUpperCase()}`;
        break;
      }
      case 0x0031: {
        c.pular(14);
        const grbit = d.getUint16(2, true);
        const icv = d.getUint16(4, true);
        const f: Partial<Estilo> = { tamanho: d.getUint16(0, true) / 20, fonte: c.texto(true) };
        if (d.getUint16(6, true) >= 700) f.negrito = true;
        if (grbit & 0x02) f.italico = true;
        if (grbit & 0x08) f.tachado = true;
        if (r.dados[10]) f.sublinhado = true;
        const hex = icv !== 0x7fff && icv !== 64 ? cor(icv) : undefined;
        if (hex && hex !== "#000000") f.cor = hex;
        fontes.push(f);
        break;
      }
      case 0x041e: {
        const id = c.u16();
        formatos.set(id, c.texto());
        break;
      }
      case 0x00e0: {
        const ifnt = d.getUint16(0, true);
        const ifmt = d.getUint16(2, true);
        const al = r.dados[6]!;
        const b1 = d.getUint32(10, true);
        const b2 = d.getUint32(14, true);
        const cores = d.getUint16(18, true);
        const e: Partial<Estilo> = { ...(fontes[ifnt >= 4 ? ifnt - 1 : ifnt] ?? {}) };
        e.formato = formatos.get(ifmt) ?? FORMATOS_EMBUTIDOS[ifmt] ?? "General";
        e.alinhamentoH = HORIZ[al & 7] ?? "general";
        e.alinhamentoV = ((al >> 4) & 7) === 0 ? "top" : ((al >> 4) & 7) === 1 ? "center" : "bottom";
        if (al & 8) e.quebra = true;
        const bordas: Estilo["bordas"] = {};
        const lado = (estilo: number, icv: number): Borda | undefined => (estilo ? { estilo: BORDAS[estilo] ?? "thin", cor: cor(icv) ?? "#000000" } : undefined);
        const esq = lado(b1 & 15, (b1 >>> 16) & 0x7f);
        const dir = lado((b1 >>> 4) & 15, (b1 >>> 23) & 0x7f);
        const cima = lado((b1 >>> 8) & 15, b2 & 0x7f);
        const baixo = lado((b1 >>> 12) & 15, (b2 >>> 7) & 0x7f);
        if (esq) bordas.esq = esq;
        if (dir) bordas.dir = dir;
        if (cima) bordas.cima = cima;
        if (baixo) bordas.baixo = baixo;
        e.bordas = bordas;
        if ((b2 >>> 26) & 0x3f) {
          const fundo = cor(cores & 0x7f);
          if (fundo) e.fundo = fundo;
        }
        xfs.push(e);
        break;
      }
      case 0x00fc: {
        c.pular(4);
        const n = c.u32();
        for (let i = 0; i < n && !c.fim; i++) sst.push(c.texto());
        break;
      }
      case 0x0018: if (r.dados.length < 16 || r.continuacoes.length) nomesBrutos.push({ nome: "", rgce: new Uint8Array(0), itab: 0, embutido: true }); // ilegível: ocupa o número, mas não vira nome
      else { // NAME: bandeiras, tamanhos, aba (1 = primeira, 0 = todas), nome e fórmula
        const flags = d.getUint16(0, true);
        const cch = r.dados[3]!;
        const cce = d.getUint16(4, true);
        const largo = (r.dados[14] ?? 0) & 1;
        const fimNome = 15 + cch * (largo ? 2 : 1);
        let nome = "";
        for (let i = 0; i < cch; i++) nome += String.fromCharCode(largo ? d.getUint16(15 + i * 2, true) : r.dados[15 + i]!);
        if (fimNome + cce <= r.dados.length) nomesBrutos.push({ nome, rgce: r.dados.subarray(fimNome, fimNome + cce), itab: d.getUint16(8, true), embutido: (flags & 0x20) !== 0 });
        else nomesBrutos.push({ nome, rgce: new Uint8Array(0), itab: 0, embutido: true });
        break;
      }
      case 0x00eb: figuras = lerGrupoDeDesenhos(juntarRegistro(r)); break; // grupo de desenhos: as imagens da pasta
      case 0x01ae: supInterna.push(r.dados.length >= 4 && d.getUint16(2, true) === 0x0401); break; // SupBook: 0x0401 = esta pasta de trabalho
      case 0x0017: { // ExternSheet: (livro, primeira aba, última aba)
        const n = d.getUint16(0, true);
        for (let i = 0; i < n && 2 + i * 6 + 6 <= r.dados.length; i++) xtis.push({ sup: d.getUint16(2 + i * 6, true), a: d.getUint16(4 + i * 6, true), b: d.getUint16(6 + i * 6, true) });
        break;
      }
      case 0x0085: {
        const pos = d.getUint32(0, true);
        const tipoAba = r.dados[5]!;
        const cc = new Cursor([r.dados.subarray(6)]);
        // tipo 0 = planilha; gráficos e macros em abas próprias ficam de fora
        const nomeAba = cc.texto(true);
        todasAbas.push(nomeAba);
        if (tipoAba === 0) abas.push({ nome: nomeAba, pos, oculta: r.dados[4]! !== 0 });
        break;
      }
      default: break;
    }
  }

  const indiceDoXf = new Map<number, number>();
  const estiloDoXf = (i: number): number => {
    let e = indiceDoXf.get(i);
    if (e === undefined) {
      e = xfs[i] ? b.estilo(xfs[i]!) : 0;
      indiceDoXf.set(i, e);
    }
    return e;
  };
  const nomeDaRef = (i: number): string | null => {
    const x = xtis[i];
    if (!x || !supInterna[x.sup] || x.a !== x.b) return null;
    return todasAbas[x.a] ?? null;
  };
  const textoDoNome: Array<string | null> = nomesBrutos.map((x) => (x.embutido || !x.nome ? null : x.nome));
  const nomeDeFormula = (i: number): string | null => textoDoNome[i - 1] ?? null;
  const nomesDefinidos: Array<{ nome: string; ref: string; aba: string | null }> = [];
  nomesBrutos.forEach((x, i) => {
    if (!textoDoNome[i]) return;
    const ref = x.rgce.length ? decodificarFormula(x.rgce, { aba: nomeDaRef, nome: nomeDeFormula, l: 0, c: 0, b8: true }) : null;
    if (ref) nomesDefinidos.push({ nome: x.nome, ref, aba: x.itab === 0 ? null : (todasAbas[x.itab - 1] ?? null) });
    else textoDoNome[i] = null; // sem decifrar a definição, quem usa o nome fica só com o valor salvo
  });
  const porPosicao = new Map(regs.map((r, i) => [r.pos, i]));
  let total = 0;
  for (const info of abas) {
    const inicio = porPosicao.get(info.pos);
    if (inicio === undefined) continue;
    const aba = b.aba(info.nome.slice(0, 31));
    if (info.oculta) aba.oculta = "hidden";
    let congelado = false;
    let painel: [number, number] = [0, 0];
    let formulaPendente: { l: number; c: number; xf: number; rgce: Uint8Array | null } | null = null;
    const pendentes: Array<{ l: number; c: number; cel: Celula }> = [];
    const links = new Map<string, Link>();
    const dicas: Array<{ l: number; c: number; dica: string }> = [];
    const formas: ReturnType<typeof lerFormas> = [];
    const compartilhadas: Array<{ l1: number; l2: number; c1: number; c2: number; rgce: Uint8Array }> = [];
    const comFormula = (cel: Celula | undefined, l: number, c: number, rgce: Uint8Array | null): void => {
      if (!cel || !rgce || !rgce.length) return;
      if (rgce[0] === 0x01) pendentes.push({ l, c, cel });
      else {
        const f = decodificarFormula(rgce, { aba: nomeDaRef, nome: nomeDeFormula, l, c, b8: true });
        if (f) cel.formula = f;
      }
    };
    const pôr = (l: number, c: number, xf: number, valor: string | number | boolean | null, erro = false): Celula | undefined => {
      if (++total > maxCelulas) {
        aba.cortada = true;
        return undefined;
      }
      const est = estiloDoXf(xf);
      const v = typeof valor === "number" && base1904 && /[dmy]/i.test(b.planilha.estilos[est]?.formato.replace(/"[^"]*"|\[[^\]]*\]/g, "") ?? "") ? valor + 1462 : valor;
      return b.celula(aba, l, c, v, est, erro ? { erro: true } : {});
    };
    for (let k2 = inicio + 1; k2 < regs.length; k2++) {
      const r = regs[k2]!;
      if (r.tipo === 0x000a) break;
      const d = new DataView(r.dados.buffer, r.dados.byteOffset, r.dados.byteLength);
      const l = r.dados.length >= 4 ? d.getUint16(0, true) : 0;
      const c = r.dados.length >= 4 ? d.getUint16(2, true) : 0;
      const xf = r.dados.length >= 6 ? d.getUint16(4, true) : 0;
      switch (r.tipo) {
        case 0x00fd: pôr(l, c, xf, sst[d.getUint32(6, true)] ?? ""); break;
        case 0x0204: case 0x00d6: pôr(l, c, xf, new Cursor([r.dados.subarray(6), ...r.continuacoes]).texto()); break;
        case 0x0203: pôr(l, c, xf, d.getFloat64(6, true)); break;
        case 0x027e: pôr(l, c, xf, rk(d.getUint32(6, true))); break;
        case 0x00bd: {
          const ultima = d.getUint16(r.dados.length - 2, true);
          for (let col = c, o = 4; col <= ultima; col++, o += 6) pôr(l, col, d.getUint16(o, true), rk(d.getUint32(o + 2, true)));
          break;
        }
        case 0x0205: {
          const v = r.dados[6]!;
          if (r.dados[7]) pôr(l, c, xf, ERROS[v] ?? "#N/A", true);
          else pôr(l, c, xf, v === 1);
          break;
        }
        case 0x0201: {
          const e = xfs[xf];
          if (e?.fundo || Object.keys(e?.bordas ?? {}).length) pôr(l, c, xf, null);
          break;
        }
        case 0x0006: { // fórmula: valor salvo (8 bytes), bandeiras, tamanho (2) e a fórmula; emendada em CONTINUE = ignorada
          const cce = r.dados.length >= 22 ? d.getUint16(20, true) : 0;
          const rgce = !r.continuacoes.length && 22 + cce <= r.dados.length ? r.dados.subarray(22, 22 + cce) : null;
          if (d.getUint16(12, true) === 0xffff) {
            const t = r.dados[6]!;
            if (t === 0) formulaPendente = { l, c, xf, rgce };
            else if (t === 1) comFormula(pôr(l, c, xf, r.dados[8] === 1), l, c, rgce);
            else if (t === 2) comFormula(pôr(l, c, xf, ERROS[r.dados[8]!] ?? "#N/A", true), l, c, rgce);
            else comFormula(pôr(l, c, xf, ""), l, c, rgce);
          } else comFormula(pôr(l, c, xf, d.getFloat64(6, true)), l, c, rgce);
          break;
        }
        case 0x04bc: if (r.dados.length >= 10) { // fórmula compartilhada: intervalo (6), 2 de uso e a fórmula
          const cce = d.getUint16(8, true);
          if (!r.continuacoes.length && 10 + cce <= r.dados.length) compartilhadas.push({ l1: d.getUint16(0, true), l2: d.getUint16(2, true), c1: r.dados[4]!, c2: r.dados[5]!, rgce: r.dados.subarray(10, 10 + cce) });
          break;
        }
        case 0x0207: {
          if (formulaPendente) comFormula(pôr(formulaPendente.l, formulaPendente.c, formulaPendente.xf, new Cursor([r.dados, ...r.continuacoes]).texto()), formulaPendente.l, formulaPendente.c, formulaPendente.rgce);
          formulaPendente = null;
          break;
        }
        case 0x00e5: {
          const n = d.getUint16(0, true);
          for (let i = 0; i < n; i++) {
            const o = 2 + i * 8;
            aba.mesclagens.push({ l1: d.getUint16(o, true), l2: d.getUint16(o + 2, true), c1: d.getUint16(o + 4, true), c2: d.getUint16(o + 6, true) });
          }
          break;
        }
        case 0x007d: {
          const [ini, fim, largura, , grbit] = [0, 2, 4, 6, 8].map((o) => d.getUint16(o, true)) as [number, number, number, number, number];
          for (let col = ini; col <= Math.min(fim, 1000); col++) {
            aba.largurasColunas.set(col, Math.round((largura / 256) * 7 + 5));
            if (grbit & 1) aba.ocultaColunas.add(col);
          }
          break;
        }
        case 0x0055: aba.larguraPadrao = Math.round(d.getUint16(0, true) * 7 + 5); break;
        case 0x0225: aba.alturaPadrao = Math.round((d.getUint16(2, true) / 20) * (96 / 72)); break;
        case 0x0208: {
          const altura = d.getUint16(6, true);
          const flags = d.getUint32(12, true);
          if (flags & 0x40 && !(altura & 0x8000)) aba.alturasLinhas.set(l, Math.round(((altura & 0x7fff) / 20) * (96 / 72)));
          if (flags & 0x20) aba.ocultaLinhas.add(l);
          break;
        }
        case 0x023e: {
          const g = d.getUint16(0, true);
          congelado = (g & 0x08) !== 0;
          aba.mostrarGrade = (g & 0x02) !== 0;
          break;
        }
        case 0x01b8: { // HLINK
          const h = lerHlink(r.dados);
          if (!h) break;
          for (let ll = h.l1; ll <= Math.min(h.l2, h.l1 + 999); ll++) for (let cc = h.c1; cc <= Math.min(h.c2, h.c1 + 99); cc++) links.set(`${ll},${cc}`, h.link);
          break;
        }
        case 0x0800: { // dica do link
          const t = lerDicaDeLink(r.dados);
          if (t) dicas.push(t);
          break;
        }
        case 0x00ec: formas.push(...lerFormas(juntarRegistro(r))); break; // MSODRAWING: figuras e onde ficam
        case 0x0041: painel = [d.getUint16(2, true), d.getUint16(0, true)]; break;
        default: break;
      }
    }
    for (const p of pendentes) {
      const m = compartilhadas.find((x) => p.l >= x.l1 && p.l <= x.l2 && p.c >= x.c1 && p.c <= x.c2);
      if (!m) continue;
      const f = decodificarFormula(m.rgce, { aba: nomeDaRef, nome: nomeDeFormula, l: p.l, c: p.c, b8: true });
      if (f) p.cel.formula = f;
    }
    if (congelado) [aba.congelarLinhas, aba.congelarColunas] = painel;
    for (const t of dicas) {
      const l = links.get(`${t.l},${t.c}`);
      if (l) for (const [k, x] of links) if (x === l) links.set(k, { ...l, dica: t.dica });
    }
    if (links.size) aba.links = links;
    const imagens: Imagem[] = [];
    for (const f of formas) {
      const fig = figuras[f.figura - 1];
      if (!fig) continue;
      const larg = (c: number): number => aba.largurasColunas.get(c) ?? aba.larguraPadrao;
      const alt = (l: number): number => aba.alturasLinhas.get(l) ?? aba.alturaPadrao;
      const img: Imagem & { _fim?: { l: number; c: number; dx: number; dy: number } } = {
        tipo: "imagem", mime: fig.mime, dados: fig.dados, l: f.l1, c: f.c1, dx: (f.dx1 / 1024) * larg(f.c1), dy: (f.dy1 / 256) * alt(f.l1), largura: 0, altura: 0,
        _fim: { l: f.l2, c: f.c2, dx: (f.dx2 / 1024) * larg(f.c2), dy: (f.dy2 / 256) * alt(f.l2) },
      };
      imagens.push(resolverTamanho(aba, img));
    }
    if (imagens.length) aba.imagens = imagens;
  }
  for (const n of nomesDefinidos) {
    if (n.aba === null) (b.planilha.nomes ??= []).push({ nome: n.nome, ref: n.ref });
    else {
      const dona = b.planilha.abas.find((a) => a.nome === n.aba!.slice(0, 31));
      if (dona) (dona.nomes ??= []).push({ nome: n.nome, ref: n.ref });
    }
  }
  if (!b.planilha.abas.length) throw new Error("Nenhuma planilha visível neste .xls.");
  return b.planilha;
}
