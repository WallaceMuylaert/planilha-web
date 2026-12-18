// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { detectarFormato, lerArquivo } from "../src/arquivo";
import { lerXlsb } from "../src/xlsb";

// ---- gerador de .xlsb (BIFF12) para testar o que o SheetJS não grava: estilos, tema, textos compartilhados
const u16 = (n: number): number[] => [n & 255, (n >> 8) & 255];
const u32 = (n: number): number[] => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
const f64 = (n: number): number[] => [...new Uint8Array(new Float64Array([n]).buffer)];
const wide = (s: string): number[] => [...u32(s.length), ...[...s].flatMap((c) => u16(c.charCodeAt(0)))];
const rec = (tipo: number, dados: number[]): number[] => {
  const t = tipo < 0x80 ? [tipo] : [(tipo & 0x7f) | 0x80, tipo >> 7];
  const tam: number[] = [];
  let n = dados.length;
  do {
    const b = n & 0x7f;
    n >>= 7;
    tam.push(n ? b | 0x80 : b);
  } while (n);
  return [...t, ...tam, ...dados];
};
/** BrtColor: tipo 0 automática, 1 índice, 2 RGB, 3 tema */
const cor = (tipo: number, indice = 0, rgb: [number, number, number] = [0, 0, 0], tint = 0): number[] => [(tipo << 1) | (tipo === 2 ? 1 : 0), indice, ...u16(tint & 0xffff), ...rgb, 255];

function xlsbDeTeste(opcoes: { sistema1904?: boolean } = {}): Uint8Array {
  const workbook = [
    ...rec(0x83, []),
    ...rec(0x99, [...u32(opcoes.sistema1904 ? 1 : 0), ...u32(0), ...wide("")]),
    ...rec(0x8f, []),
    ...rec(0x9c, [...u32(0), ...u32(1), ...wide("rId1"), ...wide("Dados")]),
    ...rec(0x9c, [...u32(1), ...u32(2), ...wide("rId2"), ...wide("Oculta")]),
    ...rec(0x9c, [...u32(0), ...u32(3), ...wide("rId3"), ...wide("Grafico")]),
    ...rec(0x90, []),
    ...rec(0x84, []),
  ];
  const sst = [...rec(0x9f, [...u32(2), ...u32(2)]), ...rec(0x13, [0, ...wide("Olá")]), ...rec(0x13, [0, ...wide("Ação — compartilhada")]), ...rec(0xa0, [])];
  const fonte = (tam: number, bold: boolean, c: number[], nome: string): number[] =>
    rec(0x2b, [...u16(tam * 20), ...u16(bold ? 0 : 0), ...u16(bold ? 700 : 400), ...u16(0), 0, 2, 0, 0, ...c, 1, ...wide(nome)]);
  const borda = (cima: number, esq: number): number[] => rec(0x2e, [0, ...cor(2, 0, [255, 0, 0]), ...u16(cima), ...cor(0), ...u16(0), ...cor(2, 0, [0, 0, 255]), ...u16(esq), ...cor(0), ...u16(0), ...cor(0), ...u16(0)]);
  const xf = (ifmt: number, ifnt: number, ifill: number, iborda: number, al: number, trot = 0, recuo = 0): number[] =>
    rec(0x2f, [...u16(0), ...u16(ifmt), ...u16(ifnt), ...u16(ifill), ...u16(iborda), trot, recuo, ...u16(al), ...u16(0)]);
  const estilos = [
    ...rec(0x116, []),
    ...rec(0x267, u32(1)), ...rec(0x2c, [...u16(164), ...wide('0.0"x"')]), ...rec(0x268, []),
    ...rec(0x263, u32(2)),
    ...fonte(11, false, cor(3, 1), "Calibri"),
    ...fonte(14, true, cor(2, 0, [0x12, 0x34, 0x56]), "Verdana"),
    ...rec(0x264, []),
    ...rec(0x25b, u32(3)),
    ...rec(0x2d, [...u32(0), ...cor(0), ...cor(0), ...new Array(48).fill(0)]),
    ...rec(0x2d, [...u32(17), ...cor(0), ...cor(0), ...new Array(48).fill(0)]),
    ...rec(0x2d, [...u32(1), ...cor(2, 0, [255, 255, 0]), ...cor(0), ...new Array(48).fill(0)]),
    ...rec(0x25c, []),
    ...rec(0x265, u32(2)), ...borda(0, 0), ...borda(1, 2), ...rec(0x266, []),
    // XFs de estilo de célula: não podem entrar na lista das células
    ...rec(0x272, u32(1)), ...xf(0, 0, 0, 0, 0), ...rec(0x273, []),
    ...rec(0x269, u32(4)),
    ...xf(0, 0, 0, 0, 0),
    ...xf(164, 1, 2, 1, 2 | (1 << 3) | 0x40), // formato próprio, verdana negrito, fundo amarelo, bordas, centro, meio, quebra
    ...xf(14, 0, 0, 0, 3), // data, à direita
    ...xf(0, 0, 0, 0, 1, 135, 2), // à esquerda, girado 45° para baixo, recuo 2
    ...rec(0x26a, []),
    ...rec(0x26b, u32(0)), ...rec(0x26c, []),
  ];
  const cel = (c: number, estilo: number): number[] => [...u32(c), ...u32(estilo)];
  const linha = (rw: number, altTwips = 300, flags = 0): number[] => rec(0x00, [...u32(rw), ...u32(0), ...u16(altTwips), ...u16(flags), ...u32(0), 0]);
  const aba1 = [
    ...rec(0x81, []), ...rec(0x94, [...u32(0), ...u32(4), ...u32(0), ...u32(3)]),
    ...rec(0x85, []), ...rec(0x89, [...u16(0x0004 | 0x0800), ...new Array(28).fill(0)]),
    ...rec(0x97, [...f64(1), ...f64(2), ...u32(2), ...u32(1), ...u32(3), 0x01]), // painel congelado: 1 coluna, 2 linhas
    ...rec(0x8a, []), ...rec(0x86, []),
    ...rec(0x1e5, [...u32(0), ...u16(8), ...u16(300), ...u16(0)]),
    ...rec(0x186, []),
    ...rec(0x3c, [...u32(1), ...u32(1), ...u32(10 * 256), ...u32(0), ...u16(2)]), // coluna B: 10 caracteres
    ...rec(0x3c, [...u32(2), ...u32(2), ...u32(8 * 256), ...u32(0), ...u16(1)]), // coluna C: oculta
    ...rec(0x187, []), ...rec(0x91, []),
    // linha 0: texto compartilhado, número com formato próprio, texto direto, vazio com fundo
    ...linha(0), ...rec(0x07, [...cel(0, 1), ...u32(0)]), ...rec(0x05, [...cel(1, 1), ...f64(1.5)]), ...rec(0x06, [...cel(2, 0), ...wide("direto")]), ...rec(0x01, cel(3, 1)), ...rec(0x06, [...cel(4, 3), ...wide("girado")]),
    // linha 1: RK inteiro, RK com centésimos, lógico, erro
    ...linha(1, 600, 0x2000), ...rec(0x02, [...cel(0, 0), ...u32((42 << 2) | 2)]), ...rec(0x02, [...cel(1, 0), ...u32((12345 << 2) | 3)]), ...rec(0x04, [...cel(2, 0), 1]), ...rec(0x03, [...cel(3, 0), 0x07]),
    // linha 2 oculta: fórmulas (resultado salvo) e data
    ...linha(2, 300, 0x1000), ...rec(0x09, [...cel(0, 0), ...f64(21), ...u16(0), ...u32(0)]), ...rec(0x08, [...cel(1, 0), ...wide("Bia!"), ...u16(0), ...u32(0)]), ...rec(0x0a, [...cel(2, 0), 0, ...u16(0), ...u32(0)]), ...rec(0x0b, [...cel(3, 0), 0x2a, ...u16(0), ...u32(0)]),
    ...rec(0x05, [...cel(4, 2), ...f64(46000)]),
    // linha 3: versões curtas (a coluna é a seguinte)
    ...linha(3), ...rec(0x11, [...u32(0), ...wide("curto")]), ...rec(0x0d, [...u32(0), ...u32((7 << 2) | 2)]), ...rec(0x10, [...u32(0), ...f64(0.25)]), ...rec(0x0f, [...u32(0), 1]), ...rec(0x0e, [...u32(0), 0x0f]), ...rec(0x12, [...u32(0), ...u32(1)]),
    ...rec(0x92, []),
    ...rec(0xb1, u32(1)), ...rec(0xb0, [...u32(4), ...u32(4), ...u32(0), ...u32(2)]), ...rec(0xb2, []),
    ...rec(0x82, []),
  ];
  const aba2 = [...rec(0x81, []), ...rec(0x91, []), ...linha(0), ...rec(0x06, [...cel(0, 0), ...wide("escondida")]), ...rec(0x92, []), ...rec(0x82, [])];
  const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.bin"/><Relationship Id="rId2" Target="worksheets/sheet2.bin"/><Relationship Id="rId3" Target="chartsheets/sheet3.bin"/></Relationships>`;
  const tema = `<a:theme xmlns:a="x"><a:clrScheme><a:dk1><a:sysClr lastClr="000000"/></a:dk1><a:lt1><a:sysClr lastClr="FFFFFF"/></a:lt1></a:clrScheme></a:theme>`;
  return zipSync({
    "xl/workbook.bin": new Uint8Array(workbook),
    "xl/_rels/workbook.bin.rels": strToU8(rels),
    "xl/sharedStrings.bin": new Uint8Array(sst),
    "xl/styles.bin": new Uint8Array(estilos),
    "xl/theme/theme1.xml": strToU8(tema),
    "xl/worksheets/sheet1.bin": new Uint8Array(aba1),
    "xl/worksheets/sheet2.bin": new Uint8Array(aba2),
    "[Content_Types].xml": strToU8("<Types/>"),
  });
}

const v = (p: ReturnType<typeof lerXlsb>, l: number, c: number) => p.abas[0]!.celulas.get(`${l},${c}`);

describe("xlsb", () => {
  it("é reconhecido e aberto por lerArquivo", () => {
    const bytes = xlsbDeTeste();
    expect(detectarFormato(bytes, "x.xlsb")).toBe("xlsb");
    expect(lerArquivo(bytes, { nome: "x.xlsb" }).abas.length).toBe(2);
  });

  it("abas: nomes, ocultas, e a aba de gráfico não vira planilha", () => {
    const p = lerXlsb(xlsbDeTeste());
    expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Dados", undefined], ["Oculta", "hidden"]]);
    expect(p.abas[1]!.celulas.get("0,0")?.valor).toBe("escondida");
  });

  it("valores: texto compartilhado e direto, número, RK, lógico, erro, fórmulas com o resultado salvo", () => {
    const p = lerXlsb(xlsbDeTeste());
    expect(v(p, 0, 0)?.valor).toBe("Olá");
    expect(v(p, 0, 1)?.valor).toBe(1.5);
    expect(v(p, 0, 2)?.valor).toBe("direto");
    expect(v(p, 1, 0)?.valor).toBe(42);
    expect(v(p, 1, 1)?.valor).toBe(123.45);
    expect(v(p, 1, 2)?.valor).toBe(true);
    expect(v(p, 1, 3)).toMatchObject({ valor: "#DIV/0!", erro: true });
    expect(v(p, 2, 0)?.valor).toBe(21);
    expect(v(p, 2, 1)?.valor).toBe("Bia!");
    expect(v(p, 2, 2)?.valor).toBe(false);
    expect(v(p, 2, 3)).toMatchObject({ valor: "#N/A", erro: true });
  });

  it("registros curtos: a coluna é a seguinte à anterior", () => {
    const p = lerXlsb(xlsbDeTeste());
    expect([0, 1, 2, 3, 4, 5].map((c) => v(p, 3, c)?.valor)).toEqual(["curto", 7, 0.25, true, "#VALUE!", "Ação — compartilhada"]);
  });

  it("estilos: fonte, tamanho, negrito, cor RGB e de tema, fundo, bordas, alinhamento, quebra, formato", () => {
    const p = lerXlsb(xlsbDeTeste());
    const est = (l: number, c: number) => p.estilos[v(p, l, c)!.estilo]!;
    const e = est(0, 1); // xf 1
    expect(e).toMatchObject({ fonte: "Verdana", tamanho: 14, negrito: true, cor: "#123456", fundo: "#FFFF00", alinhamentoH: "center", alinhamentoV: "center", quebra: true, formato: '0.0"x"' });
    expect(e.bordas.cima?.estilo).toBe("thin");
    expect(e.bordas.cima?.cor).toBe("#FF0000");
    expect(e.bordas.esq?.estilo).toBe("medium");
    expect(v(p, 0, 1)?.texto).toBe("1,5x");
    // xf 0: fonte do tema (cor 1 = preto), sem fundo
    expect(est(0, 2).fundo ?? null).toBeNull();
    expect(est(0, 2).fonte).toBe("Calibri");
    // os XFs de estilo de célula não deslocam os índices: o xf 2 é a data, à direita
    expect(est(2, 4).alinhamentoH).toBe("right");
    expect(est(2, 4).formato).toMatch(/d|m|y/);
  });

  it("orientação e recuo do texto", () => {
    const p = lerXlsb(xlsbDeTeste());
    const e = p.estilos[v(p, 0, 4)!.estilo]!;
    expect(e.rotacao).toBe(-45);
    expect(e.recuo).toBe(2);
  });

  it("célula vazia só com fundo é mantida", () => {
    const p = lerXlsb(xlsbDeTeste());
    expect(v(p, 0, 3)).toBeTruthy();
    expect(p.estilos[v(p, 0, 3)!.estilo]!.fundo).toBe("#FFFF00");
  });

  it("estrutura: mesclagem, larguras, colunas e linhas ocultas, altura, painel congelado, grade", () => {
    const a = lerXlsb(xlsbDeTeste()).abas[0]!;
    expect(a.mesclagens).toEqual([{ l1: 4, l2: 4, c1: 0, c2: 2 }]);
    expect(a.largurasColunas.get(1)).toBe(70); // 10 caracteres, a mesma conta do .xlsx
    expect(a.ocultaColunas.has(2)).toBe(true);
    expect(a.ocultaLinhas.has(2)).toBe(true);
    expect(a.alturasLinhas.get(1)).toBe(40); // 600 twips = 30 pt = 40 px
    expect(a.congelarColunas).toBe(1);
    expect(a.congelarLinhas).toBe(2);
    expect(a.mostrarGrade).toBe(true);
    expect(a.linhas).toBe(4);
  });

  it("sistema de datas 1904 soma os dias de diferença nas células de data", () => {
    const a = lerXlsb(xlsbDeTeste({ sistema1904: true })).abas[0]!;
    expect(a.celulas.get("2,4")?.valor).toBe(46000 + 1462);
    expect(lerXlsb(xlsbDeTeste()).abas[0]!.celulas.get("2,4")?.valor).toBe(46000);
  });

  it("arquivo gerado por outro programa (SheetJS): valores, mesclagem, colunas, linhas ocultas", () => {
    const p = lerArquivo(new Uint8Array(readFileSync(new URL("./fixtures/sheetjs.xlsb", import.meta.url))), { nome: "sheetjs.xlsb" });
    expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Dados", undefined], ["Oculta", "hidden"]]);
    const a = p.abas[0]!;
    const t = (l: number, c: number) => a.celulas.get(`${l},${c}`);
    expect([t(0, 0)?.valor, t(0, 1)?.valor, t(0, 4)?.valor]).toEqual(["Nome", "Qtd", "Data"]);
    expect([t(1, 0)?.valor, t(1, 1)?.valor, t(1, 2)?.valor, t(1, 3)?.valor]).toEqual(["Ana", 2, 10.5, true]);
    expect(t(2, 3)?.valor).toBe(false);
    expect(t(3, 0)?.valor).toBe("Ç ã é — acento");
    expect(t(3, 1)?.valor).toBeCloseTo(1e-7, 12);
    expect(t(3, 2)?.valor).toBeCloseTo(123456789.123, 3);
    expect(t(1, 6)).toMatchObject({ valor: "#DIV/0!", erro: true });
    expect(a.mesclagens).toEqual([{ l1: 5, l2: 5, c1: 0, c2: 2 }]);
    expect(a.ocultaColunas.has(2)).toBe(true);
    expect(a.ocultaLinhas.has(2)).toBe(true);
    expect(a.alturasLinhas.get(1)).toBe(40);
    expect(p.abas[1]!.celulas.get("0,0")?.valor).toBe("escondida");
  });

  it("arquivo cortado ou sem planilhas dá erro claro e não trava", () => {
    expect(() => lerXlsb(new Uint8Array([1, 2, 3]))).toThrow(/xlsb/);
    expect(() => lerXlsb(zipSync({ "xl/workbook.bin": new Uint8Array(0) }))).toThrow(/xlsb/);
    const bytes = xlsbDeTeste();
    expect(() => lerXlsb(bytes.subarray(0, bytes.length - 40))).toThrow();
  });

  it("limite de células marca a aba como cortada", () => {
    const p = lerXlsb(xlsbDeTeste(), { maxCelulas: 5 });
    expect(p.abas[0]!.cortada).toBe(true);
  });

  it("salvar um .xlsb abre de novo como .xlsx", async () => {
    const { escreverXlsx } = await import("../src/escrever");
    const { lerXlsx } = await import("../src/xlsx");
    const volta = lerXlsx(escreverXlsx(lerXlsb(xlsbDeTeste())));
    expect(volta.abas[0]!.celulas.get("0,0")?.valor).toBe("Olá");
    expect(volta.abas[0]!.celulas.get("0,1")?.texto).toBe("1,5x");
  });
});

// ---- fórmulas: ptgs montados à mão (o SheetJS não grava fórmulas no .xlsb)
const ref = (l: number, c: number, rel = true): number[] => [...u32(l), ...u16(c | (rel ? 0xc000 : 0))];
const area = (l1: number, c1: number, l2: number, c2: number): number[] => [...u32(l1), ...u32(l2), ...u16(c1 | 0xc000), ...u16(c2 | 0xc000)];
const comFormula = (tipo: number, l: number, c: number, valor: number[], rgce: number[]): number[] => rec(tipo, [...u32(c), ...u32(0), ...valor, ...u16(0), ...u32(rgce.length), ...rgce, ...u32(0)]);
const fNum = (c: number, v: number, rgce: number[]): number[] => comFormula(0x09, 0, c, f64(v), rgce);

function xlsbComFormulas(linhas: number[][], extras: number[][] = [], arquivos: Record<string, Uint8Array> = {}, nomes: number[][] = []): Uint8Array {
  const workbook = [
    ...rec(0x83, []), ...rec(0x8f, []),
    ...rec(0x9c, [...u32(0), ...u32(1), ...wide("rId1"), ...wide("Dados")]),
    ...rec(0x9c, [...u32(0), ...u32(2), ...wide("rId2"), ...wide("Minha aba")]),
    ...rec(0x90, []),
    ...rec(0x165, []), // supbook interno
    ...rec(0x16a, [...u32(2), ...u32(0), ...u32(0), ...u32(0), ...u32(0), ...u32(1), ...u32(1)]), // ixti 0 = Dados, 1 = Minha aba
    ...nomes.flat(),
    ...rec(0x84, []),
  ];
  const aba1 = [...rec(0x81, []), ...rec(0x91, []), ...linhas.flat(), ...extras.flat(), ...rec(0x92, []), ...rec(0x82, [])];
  const aba2 = [...rec(0x81, []), ...rec(0x91, []), ...rec(0x00, [...u32(0), ...u32(0), ...u16(300), ...u16(0), ...u32(0), 0]), ...rec(0x05, [...u32(0), ...u32(0), ...f64(9)]), ...rec(0x92, []), ...rec(0x82, [])];
  const rels = `<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.bin"/><Relationship Id="rId2" Target="worksheets/sheet2.bin"/></Relationships>`;
  return zipSync({
    "xl/workbook.bin": new Uint8Array(workbook),
    "xl/_rels/workbook.bin.rels": strToU8(rels),
    "xl/worksheets/sheet1.bin": new Uint8Array(aba1),
    "xl/worksheets/sheet2.bin": new Uint8Array(aba2),
    ...arquivos,
  });
}
const linhaF = (rw: number): number[] => rec(0x00, [...u32(rw), ...u32(0), ...u16(300), ...u16(0), ...u32(0), 0]);
const num = (c: number, n: number): number[] => rec(0x05, [...u32(c), ...u32(0), ...f64(n)]);
const funcVar = (n: number, idx: number): number[] => [0x42, n, ...u16(idx)];

describe("xlsb: fórmulas", () => {
  const f = (p: ReturnType<typeof lerXlsb>, l: number, c: number) => p.abas[0]!.celulas.get(`${l},${c}`)?.formula;
  it("operadores, referências relativas e absolutas, função, intervalo e outra aba", () => {
    const p = lerXlsb(xlsbComFormulas([
      linhaF(0), num(0, 5), num(1, 7),
      fNum(2, 19, [0x44, ...ref(0, 0), 0x44, ...ref(0, 1), 0x1e, ...u16(2), 0x05, 0x03]), // A1+B1*2
      fNum(3, 12, [0x45, ...area(0, 0, 0, 1), ...funcVar(1, 4)]), // SUM(A1:B1)
      fNum(4, 9, [0x44, ...ref(0, 0, false), 0x44, ...ref(0, 1), 0x13, 0x08]), // $A$1&-B1
      fNum(5, 9, [0x3a, ...u16(1), ...ref(0, 0), 0x15]), // ('Minha aba'!A1)
      fNum(6, 3, [0x3b, ...u16(0), ...area(0, 0, 4, 1), 0x1e, ...u16(2), 0x1e, ...u16(0), ...funcVar(3, 102)]), // VLOOKUP no meio dos args
    ]));
    expect(f(p, 0, 2)).toBe("A1+B1*2");
    expect(f(p, 0, 3)).toBe("SUM(A1:B1)");
    expect(f(p, 0, 4)).toBe("$A$1&-B1");
    expect(f(p, 0, 5)).toBe("('Minha aba'!A1)");
    expect(f(p, 0, 6)).toBe("VLOOKUP(Dados!A1:B5,2,0)");
    expect(p.abas[0]!.celulas.get("0,2")?.valor).toBe(19); // o valor salvo continua
  });
  it("texto, lógicos, erro, IF com os saltos do Excel e SUM do atalho", () => {
    const p = lerXlsb(xlsbComFormulas([
      linhaF(0),
      fNum(0, 1, [0x44, ...ref(0, 3), 0x1e, ...u16(3), 0x0d, 0x19, 0x02, ...u16(10), 0x17, ...u16(3), ..."sim".split("").flatMap((c) => u16(c.charCodeAt(0))), 0x19, 0x08, ...u16(5), 0x17, ...u16(3), ..."\"ab".split("").flatMap((c) => u16(c.charCodeAt(0))), 0x19, 0x08, ...u16(0), ...funcVar(3, 1)]),
      fNum(1, 2, [0x45, ...area(0, 0, 3, 0), 0x19, 0x10, ...u16(0)]), // atalho de soma
      fNum(2, 1, [0x1d, 1, 0x1c, 0x07, 0x16, ...funcVar(3, 36)]), // AND(TRUE,#DIV/0!,)
    ]));
    expect(f(p, 0, 0)).toBe(`IF(D1>3,"sim","""ab")`);
    expect(f(p, 0, 1)).toBe("SUM(A1:A4)");
    expect(f(p, 0, 2)).toBe("AND(TRUE,#DIV/0!,)");
  });
  it("fórmula compartilhada: cada célula recebe a fórmula deslocada", () => {
    const p = lerXlsb(xlsbComFormulas(
      [
        linhaF(0), num(0, 1), fNum(2, 2, [0x01, ...u32(0)]), // PtgExp
        rec(0x1ab, [...u32(0), ...u32(2), ...u32(2), ...u32(2), ...u32(11), 0x2c, ...u32(0), ...u16(0xfffe), 0x1e, ...u16(2), 0x05]), // C1:C3 = (2 colunas à esquerda)*2
        linhaF(1), num(0, 2), fNum(2, 4, [0x01, ...u32(1)]),
        linhaF(2), num(0, 3), fNum(2, 6, [0x01, ...u32(2)]),
      ],
    ));
    expect(f(p, 0, 2)).toBe("A1*2");
    expect(f(p, 1, 2)).toBe("A2*2");
    expect(f(p, 2, 2)).toBe("A3*2");
  });
  it("o que não conhecemos (nome, função fora da tabela, matriz) fica só com o valor", () => {
    const p = lerXlsb(xlsbComFormulas([
      linhaF(0),
      fNum(0, 1, [0x43, ...u32(1)]), // nome definido
      fNum(1, 2, [0x44, ...ref(0, 0), ...funcVar(1, 9999)]), // função desconhecida
      fNum(2, 3, [0x20, 0, 0, 0, 0, 0, 0, 0, 0]), // matriz literal
      fNum(3, 4, [0x44, ...ref(0, 0), 0x03]), // pilha incompleta
      fNum(4, 5, [0x3a, ...u16(7), ...ref(0, 0)]), // referência externa inexistente
    ]));
    for (let c = 0; c < 5; c++) {
      expect(f(p, 0, c)).toBeUndefined();
      expect(p.abas[0]!.celulas.get(`0,${c}`)?.valor).toBe(c + 1);
    }
  });
  it("a fórmula lida recalcula no visualizador: o valor bate com o do arquivo", async () => {
    const { recalcular } = await import("../src/formulas");
    const p = lerXlsb(xlsbComFormulas([linhaF(0), num(0, 5), num(1, 7), fNum(2, 19, [0x44, ...ref(0, 0), 0x44, ...ref(0, 1), 0x1e, ...u16(2), 0x05, 0x03])]));
    recalcular(p);
    expect(p.abas[0]!.celulas.get("0,2")?.valor).toBe(19);
  });
});

describe("xlsb: links, imagens e gráficos", () => {
  const link = (l1: number, l2: number, c1: number, c2: number, rel: string, local: string, dica: string): number[] => rec(0x1ee, [...u32(l1), ...u32(l2), ...u32(c1), ...u32(c2), ...wide(rel), ...wide(local), ...wide(dica), ...wide("")]);
  const relsAba = (itens: string): Uint8Array => strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${itens}</Relationships>`);

  it("links externos, internos e com dica; acompanham o intervalo", () => {
    const p = lerXlsb(xlsbComFormulas(
      [linhaF(0), num(0, 1), num(1, 2), num(2, 3)],
      [link(0, 0, 0, 0, "rId1", "", "Abrir o site"), link(0, 0, 1, 1, "", "'Minha aba'!A1", ""), link(1, 2, 0, 0, "rId1", "topo", "")],
      { "xl/worksheets/_rels/sheet1.bin.rels": relsAba('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://exemplo.com/a" TargetMode="External"/>') },
    ));
    const links = p.abas[0]!.links!;
    expect(links.get("0,0")).toEqual({ url: "https://exemplo.com/a", dica: "Abrir o site" });
    expect(links.get("0,1")).toEqual({ local: "'Minha aba'!A1" });
    expect(links.get("1,0")?.url).toBe("https://exemplo.com/a#topo");
    expect(links.get("2,0")?.url).toBe("https://exemplo.com/a#topo");
    expect(links.has("3,0")).toBe(false);
  });

  it("imagem do desenho XML aparece na aba, com os bytes e a posição", () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3]);
    const desenho = `<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1905000" cy="952500"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>`;
    const p = lerXlsb(xlsbComFormulas([linhaF(0), num(0, 1)], [], {
      "xl/worksheets/_rels/sheet1.bin.rels": relsAba('<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'),
      "xl/drawings/drawing1.xml": strToU8(desenho),
      "xl/drawings/_rels/drawing1.xml.rels": relsAba('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>'),
      "xl/media/image1.png": png,
    }));
    const im = p.abas[0]!.imagens ?? [];
    expect(im).toHaveLength(1);
    expect(im[0]).toMatchObject({ mime: "image/png", nome: "Logo", l: 3, c: 2, largura: 200, altura: 100 });
    expect([...im[0]!.dados]).toEqual([...png]);
  });

  it("desenho quebrado não impede abrir a planilha", () => {
    const p = lerXlsb(xlsbComFormulas([linhaF(0), num(0, 7)], [], {
      "xl/worksheets/_rels/sheet1.bin.rels": relsAba('<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'),
      "xl/drawings/drawing1.xml": strToU8("<xdr:wsDr><xdr:oneCellAnchor><"),
    }));
    expect(p.abas[0]!.celulas.get("0,0")?.valor).toBe(7);
    expect(p.abas[0]!.imagens ?? []).toHaveLength(0);
  });

  it("gráfico: o desenho e o XML do gráfico de um .xlsx entram no .xlsb e aparecem na aba", () => {
    const x = unzipSync(new Uint8Array(readFileSync(new URL("./fixtures/graficos.xlsx", import.meta.url))));
    const arquivos: Record<string, Uint8Array> = {};
    for (const [nome, dados] of Object.entries(x)) if (/^xl\/(drawings|charts|media)\//.test(nome)) arquivos[nome] = dados;
    const relAba = Object.keys(x).find((n) => /^xl\/worksheets\/_rels\/sheet1\.xml\.rels$/.test(n));
    arquivos["xl/worksheets/_rels/sheet1.bin.rels"] = x[relAba!]!;
    const p = lerXlsb(xlsbComFormulas([linhaF(0), num(0, 1)], [], arquivos));
    expect((p.abas[0]!.graficos ?? []).length).toBeGreaterThan(0);
  });

  it("nomes definidos: lê os globais e os de aba, ignora os de impressão, e a fórmula que usa o nome fica com o nome", () => {
    const f = (pl: ReturnType<typeof lerXlsb>, l: number, c: number) => pl.abas[0]!.celulas.get(`${l},${c}`)?.formula;
    const abs = (l1: number, c1: number, l2: number, c2: number): number[] => [0x3b, ...u16(0), ...u32(l1), ...u32(l2), ...u16(c1), ...u16(c2)];
    const refAbs = (l: number, c: number): number[] => [0x3a, ...u16(0), ...u32(l), ...u16(c)];
    const nome = (n: string, itab: number, rgce: number[]): number[] => rec(0x27, [...u32(0), 0, ...u32(itab), ...wide(n), ...u32(rgce.length), ...rgce, ...u32(0), ...u32(0xffffffff)]);
    const nomes = [
      nome("Taxa", 0xffffffff, abs(0, 0, 4, 0)),
      nome("_xlnm.Print_Area", 0, abs(0, 0, 9, 3)),
      nome("Local", 0, refAbs(0, 1)),
      nome("Quebrado", 0xffffffff, [0x20, 0, 0, 0, 0, 0, 0, 0, 0]), // matriz literal: não dá para ler
    ];
    const p = lerXlsb(xlsbComFormulas([
      linhaF(0),
      fNum(0, 6, [0x43, ...u32(1), ...funcVar(1, 4)]), // SUM(Taxa)
      fNum(1, 4, [0x43, ...u32(3), 0x1e, ...u16(2), 0x05]), // Local*2
      fNum(2, 1, [0x43, ...u32(2)]), // o nome número 2 é de impressão: não é nome para o usuário
      fNum(3, 2, [0x43, ...u32(4)]), // nome que não deciframos
    ], [], {}, nomes));
    expect(p.nomes).toEqual([{ nome: "Taxa", ref: "Dados!$A$1:$A$5" }]);
    expect(p.abas[0]!.nomes).toEqual([{ nome: "Local", ref: "Dados!$B$1" }]);
    expect(f(p, 0, 0)).toBe("SUM(Taxa)");
    expect(f(p, 0, 1)).toBe("Local*2");
    expect(f(p, 0, 2)).toBeUndefined();
    expect(f(p, 0, 3)).toBeUndefined();
    expect(p.abas[0]!.celulas.get("0,3")?.valor).toBe(2); // o valor salvo continua
  });
});
