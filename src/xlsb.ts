import { strFromU8, unzipSync } from "fflate";
import { Construtor } from "./construir";
import { lerTema, resolverCor, type CorXml } from "./cores";
import { LIMITE_DE_CELULAS, type Borda, type Celula, type Estilo, type Planilha, type Valor } from "./model";
import { FORMATOS_EMBUTIDOS, PT_BR, type Regiao } from "./numfmt";
import { attr, els } from "./xml";
import { BORDAS, ERROS, HORIZ, rk } from "./xls";
import { larguraPx, resolverTamanho } from "./xlsx";
import { lerDesenhosDaAba } from "./leitorGraficos";
import type { Link } from "./model";
import { decodificarFormula } from "./xlsbformula";

/**
 * Leitor de .xlsb (pasta de trabalho binária do Excel, BIFF12 dentro de um zip).
 * Lê valores, formatos, fontes, cores (inclusive do tema), preenchimentos, bordas, mesclagens, larguras, alturas,
 * linhas e colunas ocultas, abas ocultas e painéis congelados. Fórmulas simples (operadores, referências, funções comuns, outras abas, compartilhadas) viram texto;
 * as que usam nomes, matrizes literais ou funções fora da tabela ficam só com o resultado salvo. Links, imagens e gráficos são lidos (os desenhos são XML, como no .xlsx); formatação condicional, validação e tabelas ainda não.
 */

export interface OpcoesXlsb {
  regiao?: Regiao;
  maxCelulas?: number;
}

interface Registro {
  tipo: number;
  dados: Uint8Array;
}

/** Percorre os registros: tipo (1 ou 2 bytes) e tamanho (até 4 bytes) em grupos de 7 bits. */
function* registros(b: Uint8Array): Generator<Registro> {
  let o = 0;
  while (o < b.length) {
    let tipo = b[o++]!;
    if (tipo & 0x80) tipo = (tipo & 0x7f) | ((b[o++] ?? 0) & 0x7f) << 7;
    let tam = 0;
    let mult = 1;
    for (let i = 0; i < 4 && o < b.length; i++) {
      const x = b[o++]!;
      tam += (x & 0x7f) * mult;
      mult *= 128;
      if (!(x & 0x80)) break;
    }
    yield { tipo, dados: b.subarray(o, Math.min(o + tam, b.length)) };
    o += tam;
  }
}

/** "XLWideString": tamanho (4 bytes) e UTF-16. Devolve o texto e onde terminou. */
function textoLargo(d: DataView, o: number): { t: string; fim: number } {
  if (o + 4 > d.byteLength) return { t: "", fim: o };
  const n = d.getUint32(o, true);
  if (n === 0xffffffff || o + 4 + n * 2 > d.byteLength) return { t: "", fim: Math.min(o + 4, d.byteLength) };
  let t = "";
  for (let i = 0; i < n; i++) t += String.fromCharCode(d.getUint16(o + 4 + i * 2, true));
  return { t, fim: o + 4 + n * 2 };
}

const visao = (r: Registro): DataView => new DataView(r.dados.buffer, r.dados.byteOffset, r.dados.byteLength);

/** BrtColor: tipo (0 automática, 1 índice, 2 RGB, 3 tema), índice, tonalidade e RGBA. */
function corDe(d: DataView, o: number, tema: string[]): string | null {
  if (o + 8 > d.byteLength) return null;
  const tipo = d.getUint8(o) >> 1;
  const indice = d.getUint8(o + 1);
  const tint = d.getInt16(o + 2, true) / 32768;
  const c: CorXml = { rgb: null, theme: null, indexed: null, tint: tint ? String(tint) : null };
  if (tipo === 2) c.rgb = [4, 5, 6].map((i) => d.getUint8(o + i).toString(16).padStart(2, "0")).join("");
  else if (tipo === 3) c.theme = String(indice);
  else if (tipo === 1) c.indexed = String(indice);
  else return null;
  return resolverCor(c, tema);
}

export function lerXlsb(bytes: Uint8Array, opcoes: OpcoesXlsb = {}): Planilha {
  let zip: Record<string, Uint8Array>;
  try {
    zip = unzipSync(bytes, { filter: (f) => /^xl\/(workbook\.bin|_rels\/workbook\.bin\.rels|sharedStrings\.bin|styles\.bin|theme\/theme1\.xml|worksheets\/[^/]+\.bin|worksheets\/_rels\/[^/]+\.rels|drawings\/[^/]+\.xml|drawings\/_rels\/[^/]+\.rels|charts\/chart[^/]*\.xml|media\/[^/]+)$/.test(f.name) });
  } catch {
    throw new Error("Arquivo .xlsb inválido.");
  }
  const wb = zip["xl/workbook.bin"];
  if (!wb) throw new Error("Arquivo .xlsb inválido: falta xl/workbook.bin.");
  const tema = lerTema(zip["xl/theme/theme1.xml"] ? strFromU8(zip["xl/theme/theme1.xml"]!) : null);
  const b = new Construtor(opcoes.regiao ?? PT_BR);
  b.planilha.tema = tema;
  const maxCelulas = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;

  // ---- pasta de trabalho: abas e sistema de datas
  const rels = new Map<string, string>();
  for (const r of els(zip["xl/_rels/workbook.bin.rels"] ? strFromU8(zip["xl/_rels/workbook.bin.rels"]!) : "", "Relationship")) {
    rels.set(attr(r, "Id") ?? "", (attr(r, "Target") ?? "").replace(/^\/?(xl\/)?/, ""));
  }
  const abas: Array<{ nome: string; alvo: string; oculta: "hidden" | "veryHidden" | undefined }> = [];
  let base1904 = false;
  const todasAbas: string[] = []; // todas as folhas, inclusive de gráfico: o índice das referências conta todas
  const supInterna: boolean[] = [];
  const nomesBrutos: Array<{ nome: string; rgce: Uint8Array; itab: number }> = []; // na ordem do arquivo: PtgName usa o número
  const xtis: Array<{ sup: number; a: number; b: number }> = [];
  for (const r of registros(wb)) {
    const d = visao(r);
    if (r.tipo === 0x99 && r.dados.length >= 4) base1904 = (d.getUint32(0, true) & 1) !== 0;
    else if (r.tipo === 0x27) { // BrtName: bandeiras (4), chave (1), aba (4), nome, fórmula
      const n = r.dados.length >= 17 ? textoLargo(d, 9) : null;
      const cce = n && n.fim + 4 <= r.dados.length ? d.getUint32(n.fim, true) : -1;
      // ilegível: ocupa o número (PtgName conta todos), mas não vira nome
      if (n && cce >= 0 && n.fim + 4 + cce <= r.dados.length) nomesBrutos.push({ nome: n.t, rgce: r.dados.subarray(n.fim + 4, n.fim + 4 + cce), itab: d.getUint32(5, true) });
      else nomesBrutos.push({ nome: "", rgce: new Uint8Array(0), itab: 0xffffffff });
    } else if (r.tipo === 0x163 || r.tipo === 0x165 || r.tipo === 0x166 || r.tipo === 0x29b) supInterna.push(r.tipo === 0x165 || r.tipo === 0x166);
    else if (r.tipo === 0x16a && r.dados.length >= 4) {
      const n = d.getUint32(0, true);
      for (let i = 0; i < n && 4 + i * 12 + 12 <= r.dados.length; i++) xtis.push({ sup: d.getUint32(4 + i * 12, true), a: d.getInt32(8 + i * 12, true), b: d.getInt32(12 + i * 12, true) });
    } else if (r.tipo === 0x9c && r.dados.length >= 8) {
      const estado = d.getUint32(0, true);
      const rel = textoLargo(d, 8);
      const nome = textoLargo(d, rel.fim).t;
      const alvo = rels.get(rel.t) ?? "";
      todasAbas.push(nome);
      // abas de gráfico e de macro não têm células
      if (/^worksheets\//.test(alvo)) abas.push({ nome, alvo, oculta: estado === 1 ? "hidden" : estado === 2 ? "veryHidden" : undefined });
    }
  }

  // ---- textos compartilhados
  const sst: string[] = [];
  if (zip["xl/sharedStrings.bin"]) {
    for (const r of registros(zip["xl/sharedStrings.bin"]!)) if (r.tipo === 0x13 && r.dados.length >= 5) sst.push(textoLargo(visao(r), 1).t);
  }

  // ---- estilos
  const formatos = new Map<number, string>();
  const fontes: Array<Partial<Estilo>> = [];
  const fundos: Array<string | null> = [];
  const bordas: Array<Estilo["bordas"]> = [];
  const xfs: Array<Partial<Estilo>> = [];
  let secao = "";
  for (const r of zip["xl/styles.bin"] ? registros(zip["xl/styles.bin"]!) : []) {
    const d = visao(r);
    switch (r.tipo) {
      case 0x267: secao = "fmts"; break;
      case 0x263: secao = "fontes"; break;
      case 0x25b: secao = "fundos"; break;
      case 0x265: secao = "bordas"; break;
      case 0x272: secao = "estilosXf"; break; // XFs dos estilos de célula: não são os das células
      case 0x269: secao = "xfs"; break;
      case 0x26b: secao = ""; break;
      case 0x2c: if (secao === "fmts" && r.dados.length >= 6) formatos.set(d.getUint16(0, true), textoLargo(d, 2).t); break;
      case 0x2b: {
        if (secao !== "fontes" || r.dados.length < 21) break;
        const f: Partial<Estilo> = { tamanho: d.getUint16(0, true) / 20 };
        const grbit = d.getUint16(2, true);
        if (d.getUint16(4, true) >= 700) f.negrito = true;
        if (grbit & 0x02) f.italico = true;
        if (grbit & 0x08) f.tachado = true;
        if (d.getUint8(8)) f.sublinhado = true;
        const cor = corDe(d, 12, tema);
        if (cor) f.cor = cor;
        const nome = textoLargo(d, 21).t;
        if (nome) f.fonte = nome;
        fontes.push(f);
        break;
      }
      case 0x2d: {
        if (secao !== "fundos" || r.dados.length < 20) break;
        fundos.push(d.getUint32(0, true) === 1 ? corDe(d, 4, tema) : null); // só preenchimento sólido
        break;
      }
      case 0x2e: {
        if (secao !== "bordas" || r.dados.length < 51) break;
        // cima, baixo, esquerda, direita (diagonal ignorada): cor (8 bytes) e estilo (2 bytes)
        const lado = (o: number): Borda | undefined => {
          const e = d.getUint16(o + 8, true);
          return e ? { estilo: BORDAS[e] ?? "thin", cor: corDe(d, o, tema) ?? "#000000" } : undefined;
        };
        const [cima, baixo, esq, dir] = [1, 11, 21, 31].map(lado);
        const o: Estilo["bordas"] = {};
        if (esq) o.esq = esq;
        if (dir) o.dir = dir;
        if (cima) o.cima = cima;
        if (baixo) o.baixo = baixo;
        bordas.push(o);
        break;
      }
      case 0x2f: {
        if (secao !== "xfs" || r.dados.length < 14) break;
        const e: Partial<Estilo> = { ...(fontes[d.getUint16(4, true)] ?? {}) };
        const ifmt = d.getUint16(2, true);
        e.formato = formatos.get(ifmt) ?? FORMATOS_EMBUTIDOS[ifmt] ?? "General";
        const fundo = fundos[d.getUint16(6, true)];
        if (fundo) e.fundo = fundo;
        e.bordas = { ...(bordas[d.getUint16(8, true)] ?? {}) };
        const al = d.getUint16(12, true);
        e.alinhamentoH = HORIZ[al & 7] ?? "general";
        const v = (al >> 3) & 7;
        e.alinhamentoV = v === 0 ? "top" : v === 1 ? "center" : "bottom";
        if (al & 0x40) e.quebra = true;
        const trot = d.getUint8(10);
        if (trot === 255) e.rotacao = 255;
        else if (trot >= 1 && trot <= 90) e.rotacao = trot;
        else if (trot >= 91 && trot <= 180) e.rotacao = 90 - trot;
        const recuo = Math.min(15, d.getUint8(11));
        if (recuo > 0) e.recuo = recuo;
        xfs.push(e);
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

  // nomes definidos: o texto de cada um serve às fórmulas que o citam (PtgName); os de impressão ficam de fora
  const textoDoNome: Array<string | null> = nomesBrutos.map((x) => (x.nome.startsWith("_xlnm.") || !x.nome ? null : x.nome));
  const nomesDefinidos: Array<{ nome: string; ref: string; aba: string | null }> = [];
  /** Nome da aba de uma referência externa (BrtExternSheet); null se for de outra pasta de trabalho. */
  const nomeDaRef = (i: number): string | null => {
    const x = xtis[i];
    if (!x || !supInterna[x.sup] || x.a !== x.b) return null;
    return todasAbas[x.a] ?? null;
  };
  const nomeDeFormula = (i: number): string | null => textoDoNome[i - 1] ?? null;
  nomesBrutos.forEach((x, i) => {
    if (!textoDoNome[i]) return;
    const ref = decodificarFormula(x.rgce, { aba: nomeDaRef, nome: nomeDeFormula, l: 0, c: 0 });
    if (ref) nomesDefinidos.push({ nome: x.nome, ref, aba: x.itab === 0xffffffff ? null : (todasAbas[x.itab] ?? null) });
    else textoDoNome[i] = null; // sem decifrar a definição, quem usa o nome fica só com o valor salvo
  });

  // ---- planilhas
  let total = 0;
  for (const info of abas) {
    const dadosDaAba = zip[`xl/${info.alvo}`];
    const aba = b.aba(info.nome.slice(0, 31));
    if (info.oculta) aba.oculta = info.oculta;
    if (!dadosDaAba) continue;
    let linha = 0;
    let ultimaColuna = -1;
    let linhaOculta = false;
    const pôr = (c: number, estilo: number, valor: Valor, erro = false): Celula | undefined => {
      ultimaColuna = c;
      if (++total > maxCelulas) {
        aba.cortada = true;
        return undefined;
      }
      const est = estiloDoXf(estilo & 0xffffff);
      const v = typeof valor === "number" && base1904 && /[dmy]/i.test(b.planilha.estilos[est]?.formato.replace(/"[^"]*"|\[[^\]]*\]/g, "") ?? "") ? valor + 1462 : valor;
      return b.celula(aba, linha, c, v, est, erro ? { erro: true } : {});
    };
    const links = new Map<string, Link>();
    const pendentes: Array<{ l: number; c: number; cel: Celula }> = [];
    const compartilhadas: Array<{ l1: number; l2: number; c1: number; c2: number; rgce: Uint8Array }> = [];
    const comFormula = (cel: Celula | undefined, l: number, c: number, rgce: Uint8Array): void => {
      if (!cel) return;
      if (rgce[0] === 0x01) pendentes.push({ l, c, cel });
      else {
        const f = decodificarFormula(rgce, { aba: nomeDaRef, nome: nomeDeFormula, l, c });
        if (f) cel.formula = f;
      }
    };
    const relsDaAba = new Map<string, string>();
    for (const r of els(zip[`xl/${info.alvo.replace(/[^/]+$/, "")}_rels/${info.alvo.replace(/^.*\//, "")}.rels`] ? strFromU8(zip[`xl/${info.alvo.replace(/[^/]+$/, "")}_rels/${info.alvo.replace(/^.*\//, "")}.rels`]!) : "", "Relationship")) {
      relsDaAba.set(attr(r, "Id") ?? "", attr(r, "Target") ?? "");
    }
    for (const r of registros(dadosDaAba)) {
      const d = visao(r);
      const n = r.dados.length;
      switch (r.tipo) {
        case 0x00: { // BrtRowHdr: linha, estilo, altura (twips) e bandeiras
          if (n < 12) break;
          linha = d.getUint32(0, true);
          ultimaColuna = -1;
          const flags = d.getUint16(10, true);
          linhaOculta = (flags & 0x1000) !== 0;
          if (linhaOculta) aba.ocultaLinhas.add(linha);
          const px = Math.round((d.getUint16(8, true) / 20) * (96 / 72));
          if (px > 0 && (flags & 0x2000 || Math.abs(px - aba.alturaPadrao) > 1)) aba.alturasLinhas.set(linha, px);
          break;
        }
        // com a coluna escrita: em branco, RK, erro, lógico, número, texto, texto compartilhado
        case 0x01: if (n >= 8) { const c = d.getUint32(0, true); const e = xfs[d.getUint32(4, true) & 0xffffff]; if (e?.fundo || Object.keys(e?.bordas ?? {}).length) pôr(c, d.getUint32(4, true), null); else ultimaColuna = c; } break;
        case 0x02: if (n >= 12) pôr(d.getUint32(0, true), d.getUint32(4, true), rk(d.getUint32(8, true))); break;
        case 0x03: if (n >= 9) pôr(d.getUint32(0, true), d.getUint32(4, true), ERROS[d.getUint8(8)] ?? "#N/A", true); break;
        case 0x04: if (n >= 9) pôr(d.getUint32(0, true), d.getUint32(4, true), d.getUint8(8) === 1); break;
        case 0x05: if (n >= 16) pôr(d.getUint32(0, true), d.getUint32(4, true), d.getFloat64(8, true)); break;
        case 0x06: if (n >= 12) pôr(d.getUint32(0, true), d.getUint32(4, true), textoLargo(d, 8).t); break;
        case 0x07: if (n >= 12) pôr(d.getUint32(0, true), d.getUint32(4, true), sst[d.getUint32(8, true)] ?? ""); break;
        // fórmulas: só o resultado salvo
        case 0x08: if (n >= 12) { // texto: depois do valor vêm bandeiras (2), tamanho da fórmula (4) e a fórmula
          const c = d.getUint32(0, true);
          const t = textoLargo(d, 8);
          const cel = pôr(c, d.getUint32(4, true), t.t);
          if (t.fim + 6 <= n) { const cce = d.getUint32(t.fim + 2, true); if (t.fim + 6 + cce <= n) comFormula(cel, linha, c, r.dados.subarray(t.fim + 6, t.fim + 6 + cce)); }
          break;
        }
        case 0x09: if (n >= 22) {
          const c = d.getUint32(0, true);
          const cel = pôr(c, d.getUint32(4, true), d.getFloat64(8, true));
          const cce = d.getUint32(18, true);
          if (22 + cce <= n) comFormula(cel, linha, c, r.dados.subarray(22, 22 + cce));
          break;
        }
        case 0x0a: case 0x0b: if (n >= 15) {
          const c = d.getUint32(0, true);
          const cel = r.tipo === 0x0a ? pôr(c, d.getUint32(4, true), d.getUint8(8) === 1) : pôr(c, d.getUint32(4, true), ERROS[d.getUint8(8)] ?? "#N/A", true);
          const cce = d.getUint32(11, true);
          if (15 + cce <= n) comFormula(cel, linha, c, r.dados.subarray(15, 15 + cce));
          break;
        }
        case 0x1ee: if (n >= 20) { // BrtHLink: intervalo, relação do destino externo, local, dica
          const r1 = textoLargo(d, 16);
          const loc = textoLargo(d, r1.fim);
          const dica = textoLargo(d, loc.fim).t;
          let url = r1.t ? (relsDaAba.get(r1.t) ?? null) : null;
          let local: string | null = loc.t || null;
          if (url?.startsWith("#")) { local = url.slice(1); url = null; }
          if (!url && !local) break;
          const link: Link = {};
          if (url) link.url = url + (local ? `#${local}` : "");
          else if (local) link.local = local;
          if (dica) link.dica = dica;
          const l2 = Math.min(d.getUint32(4, true), d.getUint32(0, true) + 999);
          const c2 = Math.min(d.getUint32(12, true), d.getUint32(8, true) + 99);
          for (let ll = d.getUint32(0, true); ll <= l2; ll++) for (let cc = d.getUint32(8, true); cc <= c2; cc++) links.set(`${ll},${cc}`, link);
          break;
        }
        case 0x1ab: if (n >= 20) { // BrtShrFmla: intervalo (16) e a fórmula-modelo
          const cce = d.getUint32(16, true);
          if (20 + cce <= n) compartilhadas.push({ l1: d.getUint32(0, true), l2: d.getUint32(4, true), c1: d.getUint32(8, true), c2: d.getUint32(12, true), rgce: r.dados.subarray(20, 20 + cce) });
          break;
        }
        // versões "curtas": a coluna é a seguinte à da célula anterior da linha
        case 0x0c: if (n >= 4) { const e = xfs[d.getUint32(0, true) & 0xffffff]; if (e?.fundo || Object.keys(e?.bordas ?? {}).length) pôr(ultimaColuna + 1, d.getUint32(0, true), null); else ultimaColuna++; } break;
        case 0x0d: if (n >= 8) pôr(ultimaColuna + 1, d.getUint32(0, true), rk(d.getUint32(4, true))); break;
        case 0x0e: if (n >= 5) pôr(ultimaColuna + 1, d.getUint32(0, true), ERROS[d.getUint8(4)] ?? "#N/A", true); break;
        case 0x0f: if (n >= 5) pôr(ultimaColuna + 1, d.getUint32(0, true), d.getUint8(4) === 1); break;
        case 0x10: if (n >= 12) pôr(ultimaColuna + 1, d.getUint32(0, true), d.getFloat64(4, true)); break;
        case 0x11: if (n >= 8) pôr(ultimaColuna + 1, d.getUint32(0, true), textoLargo(d, 4).t); break;
        case 0x12: if (n >= 8) pôr(ultimaColuna + 1, d.getUint32(0, true), sst[d.getUint32(4, true)] ?? ""); break;
        case 0x3c: { // BrtColInfo: colunas, largura (1/256 de caractere) e bandeiras
          if (n < 18) break;
          const [ini, fim] = [d.getUint32(0, true), d.getUint32(4, true)];
          const largura = larguraPx(d.getUint32(8, true) / 256);
          const oculta = (d.getUint16(16, true) & 1) !== 0;
          for (let c = ini; c <= Math.min(fim, 1000); c++) {
            aba.largurasColunas.set(c, largura);
            if (oculta) aba.ocultaColunas.add(c);
          }
          break;
        }
        case 0xb0: // BrtMergeCell
          if (n >= 16) aba.mesclagens.push({ l1: d.getUint32(0, true), l2: d.getUint32(4, true), c1: d.getUint32(8, true), c2: d.getUint32(12, true) });
          break;
        case 0x89: // BrtBeginWsView: grade ligada ou não
          if (n >= 2) aba.mostrarGrade = (d.getUint16(0, true) & 0x04) !== 0;
          break;
        case 0x97: { // BrtPane: só painéis congelados
          if (n < 29) break;
          if (d.getUint8(28) & 1) {
            aba.congelarColunas = Math.round(d.getFloat64(0, true));
            aba.congelarLinhas = Math.round(d.getFloat64(8, true));
          }
          break;
        }
        case 0x1e5: { // BrtWsFmtInfo: altura padrão da linha (twips)
          if (n >= 8) {
            const tw = d.getUint16(6, true);
            if (tw >= 100 && tw <= 4096) aba.alturaPadrao = Math.round((tw / 20) * (96 / 72));
          }
          break;
        }
        default: break;
      }
    }
    if (links.size) aba.links = links;
    try { // imagens e gráficos ficam em desenhos XML, como no .xlsx
      const dz = lerDesenhosDaAba(`xl/${info.alvo}`, (c) => (zip[c] ? strFromU8(zip[c]!) : null), (c) => zip[c] ?? null);
      if (dz.graficos.length) aba.graficos = dz.graficos.map((g) => resolverTamanho(aba, g));
      if (dz.imagens.length) aba.imagens = dz.imagens.map((g) => resolverTamanho(aba, g));
    } catch {
      // desenho mal formado não impede abrir
    }
    // células "como a de cima": usam a fórmula-modelo, deslocada para a própria posição
    for (const p of pendentes) {
      const m = compartilhadas.find((x) => p.l >= x.l1 && p.l <= x.l2 && p.c >= x.c1 && p.c <= x.c2);
      if (!m) continue;
      const f = decodificarFormula(m.rgce, { aba: nomeDaRef, nome: nomeDeFormula, l: p.l, c: p.c });
      if (f) p.cel.formula = f;
    }
  }
  for (const n of nomesDefinidos) {
    if (n.aba === null) (b.planilha.nomes ??= []).push({ nome: n.nome, ref: n.ref });
    else {
      const dona = b.planilha.abas.find((a) => a.nome === n.aba!.slice(0, 31));
      if (dona) (dona.nomes ??= []).push({ nome: n.nome, ref: n.ref });
    }
  }
  if (!b.planilha.abas.length) throw new Error("Nenhuma planilha neste .xlsb.");
  return b.planilha;
}
