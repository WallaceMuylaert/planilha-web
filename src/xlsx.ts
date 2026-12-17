import { strFromU8, unzipSync } from "fflate";
import { ancoraDePosicao, posicaoAbsoluta } from "./grafico";
import { lerCondicionais, lerDxfs } from "./condicionalXlsx";
import { lerValidacoes } from "./validacao";
import { caminhoDasRelacoes, lerDesenhosDaAba, relacoes } from "./leitorGraficos";
import { lerTabela } from "./tabela";
import { lerComentarios, lerLinks } from "./notas";
import { lerTema, resolverCor, type CorXml } from "./cores";
import { chave, type Aba, type Borda, type Celula, type Estilo, type Flutuante, type Planilha, type Valor } from "./model";
import { FORMATOS_EMBUTIDOS, PT_BR, formatarValor, type Regiao } from "./numfmt";
import { attr, decodificar, els, primeiro, textoT, type El } from "./xml";

export interface OpcoesLeitura {
  regiao?: Regiao;
  /** Teto de células lidas por aba, para não travar o navegador com arquivo gigante. */
  maxCelulas?: number;
}

export const ESTILO_PADRAO: Estilo = {
  negrito: false, italico: false, sublinhado: false, tachado: false,
  fonte: "Calibri", tamanho: 11, cor: "#000000", corAutomatica: true, fundo: null,
  alinhamentoH: "general", alinhamentoV: "bottom", quebra: false, formato: "General", bordas: {},
};

const PX_POR_PONTO = 96 / 72;

function corDe(e: El | undefined, tema: string[]): string | null {
  if (!e) return null;
  const c: CorXml = { rgb: attr(e, "rgb"), theme: attr(e, "theme"), indexed: attr(e, "indexed"), tint: attr(e, "tint") };
  return resolverCor(c, tema);
}

function lerBorda(xml: string, lado: string, tema: string[]): Borda | undefined {
  const e = primeiro(xml, lado);
  const estilo = attr(e, "style");
  if (!e || !estilo) return undefined;
  return { estilo, cor: corDe(primeiro(e.miolo, "color"), tema) ?? "#000000" };
}

function lerEstilos(xml: string | null, tema: string[]): Estilo[] {
  if (!xml) return [ESTILO_PADRAO];
  const personalizados = new Map<number, string>();
  for (const nf of els(xml, "numFmt")) personalizados.set(Number(attr(nf, "numFmtId")), attr(nf, "formatCode") ?? "General");

  const fontes = els(primeiro(xml, "fonts")?.miolo ?? "", "font").map((f) => ({
    negrito: /<(?:\w+:)?b(\s[^>]*)?\/?>/.test(f.miolo) && !/<(?:\w+:)?b\s[^>]*val="0"/.test(f.miolo),
    italico: /<(?:\w+:)?i(\s[^>]*)?\/?>/.test(f.miolo) && !/<(?:\w+:)?i\s[^>]*val="0"/.test(f.miolo),
    sublinhado: /<(?:\w+:)?u[\s/>]/.test(f.miolo),
    tachado: /<(?:\w+:)?strike[\s/>]/.test(f.miolo),
    tamanho: Number(attr(primeiro(f.miolo, "sz"), "val") ?? 11),
    nome: attr(primeiro(f.miolo, "name"), "val") ?? "Calibri",
    cor: corDe(primeiro(f.miolo, "color"), tema),
    // "Texto 1" do tema (ou cor automática) é a cor padrão: o tema claro/escuro é quem decide.
    automatica: ((c) => !c || attr(c, "auto") === "1" || (attr(c, "theme") === "1" && !attr(c, "tint")))(primeiro(f.miolo, "color")),
  }));

  const fundos = els(primeiro(xml, "fills")?.miolo ?? "", "fill").map((f) => {
    const padrao = primeiro(f.miolo, "patternFill");
    if (!padrao || attr(padrao, "patternType") === "none" || attr(padrao, "patternType") === null) return null;
    return corDe(primeiro(padrao.miolo, "fgColor"), tema) ?? (attr(padrao, "patternType") === "solid" ? "#FFFFFF" : null);
  });

  const bordas = els(primeiro(xml, "borders")?.miolo ?? "", "border").map((b) => ({
    esq: lerBorda(b.miolo, "left", tema) ?? lerBorda(b.miolo, "start", tema),
    dir: lerBorda(b.miolo, "right", tema) ?? lerBorda(b.miolo, "end", tema),
    cima: lerBorda(b.miolo, "top", tema),
    baixo: lerBorda(b.miolo, "bottom", tema),
  }));

  const xfs = els(primeiro(xml, "cellXfs")?.miolo ?? "", "xf");
  if (xfs.length === 0) return [ESTILO_PADRAO];
  return xfs.map((xf) => {
    const fonte = fontes[Number(attr(xf, "fontId") ?? 0)];
    const id = Number(attr(xf, "numFmtId") ?? 0);
    const al = primeiro(xf.miolo, "alignment");
    const h = attr(al, "horizontal");
    const v = attr(al, "vertical");
    const b: { esq?: Borda | undefined; dir?: Borda | undefined; cima?: Borda | undefined; baixo?: Borda | undefined } = bordas[Number(attr(xf, "borderId") ?? 0)] ?? {};
    const est: Estilo = {
      negrito: fonte?.negrito ?? false,
      italico: fonte?.italico ?? false,
      sublinhado: fonte?.sublinhado ?? false,
      tachado: fonte?.tachado ?? false,
      fonte: fonte?.nome ?? "Calibri",
      tamanho: fonte?.tamanho ?? 11,
      cor: fonte?.cor ?? "#000000",
      corAutomatica: fonte?.automatica ?? true,
      fundo: fundos[Number(attr(xf, "fillId") ?? 0)] ?? null,
      alinhamentoH: h === "left" || h === "center" || h === "right" || h === "justify" || h === "fill" ? h : h === "centerContinuous" ? "center" : "general",
      alinhamentoV: v === "top" ? "top" : v === "center" ? "center" : "bottom",
      quebra: attr(al, "wrapText") === "1" || attr(al, "wrapText") === "true",
      formato: personalizados.get(id) ?? FORMATOS_EMBUTIDOS[id] ?? "General",
      bordas: {},
    };
    if (b.esq) est.bordas.esq = b.esq;
    if (b.dir) est.bordas.dir = b.dir;
    if (b.cima) est.bordas.cima = b.cima;
    if (b.baixo) est.bordas.baixo = b.baixo;
    return est;
  });
}

export function colunaParaIndice(letras: string): number {
  let n = 0;
  for (const c of letras.toUpperCase()) n = n * 26 + (c.charCodeAt(0) - 64);
  return n - 1;
}

export function indiceParaColuna(i: number): string {
  let s = "";
  let n = i + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lerReferencia(ref: string): { l: number; c: number } {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.replace(/\$/g, ""));
  if (!m) return { l: 0, c: 0 };
  return { l: Number(m[2]) - 1, c: colunaParaIndice(m[1]!) };
}

function larguraPx(w: number): number {
  return Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7);
}

function lerAba(nome: string, xml: string, compartilhadas: string[], estilos: Estilo[], regiao: Regiao, maxCelulas: number): Aba {
  const aba: Aba = {
    nome, linhas: 0, colunas: 0, celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(),
    larguraPadrao: 64, alturaPadrao: Math.round(15 * PX_POR_PONTO), mesclagens: [],
    congelarLinhas: 0, congelarColunas: 0, ocultaLinhas: new Set(), ocultaColunas: new Set(), mostrarGrade: true,
  };
  const fmt = primeiro(xml, "sheetFormatPr");
  if (attr(fmt, "defaultColWidth")) aba.larguraPadrao = larguraPx(Number(attr(fmt, "defaultColWidth")));
  else if (attr(fmt, "baseColWidth")) aba.larguraPadrao = larguraPx(Number(attr(fmt, "baseColWidth")) + 0.7109375);
  if (attr(fmt, "defaultRowHeight")) aba.alturaPadrao = Math.round(Number(attr(fmt, "defaultRowHeight")) * PX_POR_PONTO);

  const view = primeiro(xml, "sheetView");
  if (attr(view, "showGridLines") === "0" || attr(view, "showGridLines") === "false") aba.mostrarGrade = false;
  const pane = primeiro(view?.miolo ?? "", "pane");
  if (pane && attr(pane, "state") === "frozen") {
    aba.congelarColunas = Number(attr(pane, "xSplit") ?? 0);
    aba.congelarLinhas = Number(attr(pane, "ySplit") ?? 0);
  }

  for (const col of els(primeiro(xml, "cols")?.miolo ?? "", "col")) {
    const min = Number(attr(col, "min")) - 1;
    const max = Math.min(Number(attr(col, "max")) - 1, min + 2000);
    const w = attr(col, "width");
    const oculta = attr(col, "hidden") === "1" || attr(col, "hidden") === "true";
    for (let c = min; c <= max; c++) {
      if (w !== null) aba.largurasColunas.set(c, larguraPx(Number(w)));
      if (oculta) aba.ocultaColunas.add(c);
    }
  }

  let total = 0;
  const dados = primeiro(xml, "sheetData")?.miolo ?? "";
  let seqLinha = 0;
  for (const row of els(dados, "row")) {
    const l = attr(row, "r") !== null ? Number(attr(row, "r")) - 1 : seqLinha;
    seqLinha = l + 1;
    aba.linhas = Math.max(aba.linhas, l + 1);
    const ht = attr(row, "ht");
    if (ht !== null && (attr(row, "customHeight") === "1" || attr(row, "customHeight") === "true" || true)) aba.alturasLinhas.set(l, Math.round(Number(ht) * PX_POR_PONTO));
    if (attr(row, "hidden") === "1" || attr(row, "hidden") === "true") aba.ocultaLinhas.add(l);
    let seqCol = 0;
    for (const c of els(row.miolo, "c")) {
      const ref = attr(c, "r");
      const pos = ref ? lerReferencia(ref) : { l, c: seqCol };
      seqCol = pos.c + 1;
      aba.colunas = Math.max(aba.colunas, pos.c + 1);
      const estilo = Number(attr(c, "s") ?? 0);
      const tipo = attr(c, "t");
      const vBruto = primeiro(c.miolo, "v")?.miolo ?? "";
      let valor: Valor = null;
      let erro = false;
      if (tipo === "s") valor = compartilhadas[Number(vBruto)] ?? "";
      else if (tipo === "inlineStr") valor = textoT(primeiro(c.miolo, "is")?.miolo ?? c.miolo);
      else if (tipo === "b") valor = vBruto === "1";
      else if (tipo === "str") valor = decodificar(vBruto);
      else if (tipo === "e") {
        valor = decodificar(vBruto);
        erro = true;
      } else if (vBruto !== "") valor = Number(vBruto);
      const f = primeiro(c.miolo, "f")?.miolo;
      if (valor === null && !f && !aba.celulas.has(chave(pos.l, pos.c)) && !estilos[estilo]?.fundo && !Object.keys(estilos[estilo]?.bordas ?? {}).length) continue;
      if (++total > maxCelulas) return aba;
      const cel: Celula = { valor, texto: "", estilo };
      if (erro) cel.erro = true;
      if (f) cel.formula = decodificar(f);
      cel.texto = erro ? String(valor) : formatarValor(valor, estilos[estilo]?.formato ?? "General", regiao);
      aba.celulas.set(chave(pos.l, pos.c), cel);
    }
  }

  for (const m of els(xml, "mergeCell")) {
    const ref = attr(m, "ref");
    if (!ref) continue;
    const [a, b = a] = ref.split(":") as [string, string?];
    const i = lerReferencia(a);
    const f = lerReferencia(b ?? a);
    aba.mesclagens.push({ l1: i.l, c1: i.c, l2: f.l, c2: f.c });
  }
  return aba;
}

/** Lê um .xlsx (bytes) e devolve as abas com valores já formatados e estilos resolvidos. */
export function lerXlsx(bytes: Uint8Array, opcoes: OpcoesLeitura = {}): Planilha {
  const regiao = opcoes.regiao ?? PT_BR;
  const maxCelulas = opcoes.maxCelulas ?? 500_000;
  const zip = unzipSync(bytes, { filter: (f) => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|styles\.xml|theme\/theme1\.xml|worksheets\/[^/]+\.xml|worksheets\/_rels\/[^/]+\.rels|drawings\/[^/]+\.xml|drawings\/_rels\/[^/]+\.rels|charts\/chart[^/]*\.xml|tables\/[^/]+\.xml|comments[^/]*\.xml|comments\/[^/]+\.xml|media\/[^/]+)$/.test(f.name) });
  const ler = (p: string): string | null => (zip[p] ? strFromU8(zip[p]!) : null);
  const workbook = ler("xl/workbook.xml");
  if (!workbook) throw new Error("Arquivo .xlsx inválido: falta xl/workbook.xml.");

  const compartilhadas = els(ler("xl/sharedStrings.xml") ?? "", "si").map((si) => textoT(si.miolo));
  const tema = lerTema(ler("xl/theme/theme1.xml"));
  const estilos = lerEstilos(ler("xl/styles.xml"), tema);
  const dxfs = lerDxfs(ler("xl/styles.xml"), (e) => corDe(e, tema));

  const rels = new Map<string, string>();
  for (const r of els(ler("xl/_rels/workbook.xml.rels") ?? "", "Relationship")) {
    rels.set(attr(r, "Id") ?? "", (attr(r, "Target") ?? "").replace(/^\/?(xl\/)?/, ""));
  }

  const abas: Aba[] = [];
  for (const s of els(workbook, "sheet")) {
    const alvo = rels.get(attr(s, "id") ?? "");
    const xml = alvo ? ler(`xl/${alvo}`) : null;
    if (xml === null) continue;
    const aba = lerAba(attr(s, "name") ?? "Planilha", xml, compartilhadas, estilos, regiao, maxCelulas);
    const estado = attr(s, "state");
    if (estado === "hidden" || estado === "veryHidden") aba.oculta = estado;
    try {
      const d = lerDesenhosDaAba(`xl/${alvo}`, ler, (c) => zip[c] ?? null);
      if (d.graficos.length) aba.graficos = d.graficos.map((g) => resolverTamanho(aba, g));
      if (d.imagens.length) aba.imagens = d.imagens.map((g) => resolverTamanho(aba, g));
    } catch {
      // Desenho mal formado não pode impedir a abertura da planilha.
    }
    const regras = lerCondicionais(xml, dxfs, (e) => corDe(e, tema), (ref) => {
      const [a, b = a] = ref.split(":") as [string, string?];
      const x = lerReferencia(a);
      const y = lerReferencia(b);
      return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
    });
    if (regras.length) aba.condicionais = regras;
    const validacoes = lerValidacoes(xml, (ref) => {
      const [a, b = a] = ref.split(":") as [string, string?];
      const x = lerReferencia(a);
      const y = lerReferencia(b);
      return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
    });
    if (validacoes.length) aba.validacoes = validacoes;
    const auto = primeiro(xml, "autoFilter");
    const refFiltro = attr(auto, "ref");
    if (auto && refFiltro) {
      const [a, b = a] = refFiltro.split(":") as [string, string?];
      const x = lerReferencia(a);
      const y = lerReferencia(b);
      const colunas = new Map<number, Set<string>>();
      for (const fc of els(auto.miolo, "filterColumn")) {
        const lista = primeiro(fc.miolo, "filters");
        // filtros por condição (maior que, contém...) não são lidos: as linhas seguem ocultas como vieram
        if (!lista) continue;
        const marcados = new Set(els(lista.miolo, "filter").map((f) => attr(f, "val") ?? ""));
        if (attr(lista, "blank") === "1") marcados.add("");
        colunas.set(x.c + Number(attr(fc, "colId") ?? 0), marcados);
      }
      aba.filtro = { intervalo: { l1: x.l, c1: x.c, l2: y.l, c2: y.c }, colunas };
    }
    try {
      lerNotasELinks(aba, `xl/${alvo}`, xml, ler);
    } catch {
      // nota ou link mal formado não impede abrir
    }
    try {
      lerTabelasDaAba(aba, `xl/${alvo}`, xml, ler);
    } catch {
      // tabela mal formada: as células continuam lá, só sem o estilo de tabela
    }
    abas.push(aba);
  }
  return { abas, estilos, tema };
}

function lerNotasELinks(aba: Aba, caminho: string, xml: string, ler: (p: string) => string | null): void {
  const temLinks = /<(?:\w+:)?hyperlinks[\s>]/.test(xml);
  const relsXml = ler(caminhoDasRelacoes(caminho));
  if (!relsXml && !temLinks) return;
  const intervalo = (r: string) => {
    const [a, b = a] = r.split(":") as [string, string?];
    const x = lerReferencia(a);
    const y = lerReferencia(b);
    return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
  };
  if (temLinks) {
    // link externo: o destino é o endereço como está (não é caminho dentro do arquivo)
    const brutos = new Map(els(relsXml ?? "", "Relationship").map((r) => [attr(r, "Id") ?? "", attr(r, "Target") ?? ""] as const));
    const links = lerLinks(xml, (id) => brutos.get(id) ?? null, intervalo);
    if (links.size) aba.links = links;
  }
  for (const r of relacoes(relsXml, caminho).values()) {
    if (!r.tipo.endsWith("/comments")) continue;
    const c = ler(r.alvo);
    if (!c) continue;
    const m = lerComentarios(c, (ref) => lerReferencia(ref));
    if (m.size) aba.comentarios = m;
  }
}

function lerTabelasDaAba(aba: Aba, caminho: string, xml: string, ler: (p: string) => string | null): void {
  const partes = els(primeiro(xml, "tableParts")?.miolo ?? "", "tablePart");
  if (!partes.length) return;
  const rels = relacoes(ler(caminhoDasRelacoes(caminho)), caminho);
  const intervalo = (ref: string) => {
    const [a, b = a] = ref.split(":") as [string, string?];
    const x = lerReferencia(a);
    const y = lerReferencia(b);
    return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
  };
  for (const parte of partes) {
    const alvo = rels.get(attr(parte, "id") ?? "")?.alvo;
    const lida = alvo ? lerTabela(ler(alvo) ?? "", intervalo) : null;
    if (!lida) continue;
    (aba.tabelas ??= []).push(lida.tabela);
    // o ▼ do cabeçalho da tabela vira o filtro da aba (se a aba não tiver outro)
    if (lida.filtro && !aba.filtro) {
      const t = lida.tabela;
      const colunas = new Map([...lida.filtro].map(([c, v]) => [t.intervalo.c1 + c, v] as const));
      aba.filtro = { intervalo: { ...t.intervalo, l2: t.totais ? t.intervalo.l2 - 1 : t.intervalo.l2 }, colunas, tabela: t.nome };
    }
  }
}

/** Âncora de duas células: o tamanho é a distância entre o canto inicial e o final. */
function resolverTamanho<T extends Flutuante>(aba: Aba, g: T): T {
  const fim = (g as T & { _fim?: { l: number; c: number; dx: number; dy: number } })._fim;
  if (!fim) {
    const p = posicaoAbsoluta(aba, g);
    return Object.assign(g, ancoraDePosicao(aba, p.x, p.y));
  }
  delete (g as { _fim?: unknown })._fim;
  const ini = posicaoAbsoluta(aba, g);
  const f = posicaoAbsoluta(aba, { ...g, l: fim.l, c: fim.c, dx: fim.dx, dy: fim.dy });
  g.largura = Math.max(40, f.x - ini.x);
  g.altura = Math.max(40, f.y - ini.y);
  return g;
}
