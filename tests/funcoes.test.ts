import { describe, expect, it } from "vitest";
import { analisar, paraTexto, formulaDeTela, recalcular } from "../src/formulas";
import { Historico, comandoCelulas, mudancaTexto } from "../src/edicao";
import { lerXlsx } from "../src/xlsx";
import { EN_US, PT_BR } from "../src/numfmt";
import { chave, type Planilha } from "../src/model";
import { serialDeData } from "../src/datas";
import { xlsxDeTeste } from "./helpers";

/** A1:A4 = 1..4, B1:B4 = a,b,c,a, C1:C4 = 10,20,30,40. */
function base(): Planilha {
  const p = lerXlsx(xlsxDeTeste());
  const a = p.abas[0]!;
  a.celulas.clear();
  a.mesclagens = [];
  const dados: Array<[number, number, string]> = [];
  [1, 2, 3, 4].forEach((n, l) => dados.push([l, 0, String(n)]));
  ["a", "b", "c", "a"].forEach((t, l) => dados.push([l, 1, t]));
  [10, 20, 30, 40].forEach((n, l) => dados.push([l, 2, String(n)]));
  new Historico().executar(comandoCelulas("d", dados.map(([l, c, t]) => mudancaTexto(p, a, l, c, t))));
  return p;
}
function calc(formula: string, regiao = EN_US): unknown {
  const p = base();
  const a = p.abas[0]!;
  new Historico().executar(comandoCelulas("f", [mudancaTexto(p, a, 20, 5, `=${formula}`, regiao)]));
  recalcular(p, { regiao });
  const c = a.celulas.get(chave(20, 5))!;
  return c.erro ? c.texto : c.valor;
}
const data = (a: number, m: number, d: number) => serialDeData(a, m, d)!;
const perto = (x: unknown, y: number, casas = 6) => expect(Number(x)).toBeCloseTo(y, casas);

describe("funções de condição", () => {
  it("MÉDIASES, MÁXIMOSES, MÍNIMOSES, SENÃODISP, PARÂMETRO, OUEXCL", () => {
    expect(calc('AVERAGEIFS(C1:C4,B1:B4,"a")')).toBe(25);
    expect(calc('MAXIFS(C1:C4,A1:A4,">1")')).toBe(40);
    expect(calc('MINIFS(C1:C4,B1:B4,"z")')).toBe(0);
    expect(calc('AVERAGEIFS(C1:C4,B1:B4,"z")')).toBe("#DIV/0!");
    expect(calc('IFNA(MATCH("z",B1:B4,0),"nada")')).toBe("nada");
    expect(calc("IFNA(1/0,2)")).toBe("#DIV/0!");
    expect(calc('SWITCH(B2,"a",1,"b",2,9)')).toBe(2);
    expect(calc('SWITCH(B3,"a",1,"b",2,9)')).toBe(9);
    expect(calc('SWITCH(B3,"a",1)')).toBe("#N/A");
    expect(calc("XOR(TRUE,FALSE,TRUE)")).toBe(false);
    expect(calc('MÉDIASES(C1:C4;B1:B4;"a")', PT_BR)).toBe(25);
  });
});

describe("datas e horas", () => {
  it("DATAM, FIMMÊS, DATADIF, DIAS", () => {
    expect(calc("EDATE(DATE(2026,1,31),1)")).toBe(data(2026, 2, 28));
    expect(calc("EOMONTH(DATE(2026,2,10),0)")).toBe(data(2026, 2, 28));
    expect(calc("EOMONTH(DATE(2026,1,10),-1)")).toBe(data(2025, 12, 31));
    expect(calc('DATEDIF(DATE(2020,5,15),DATE(2026,12,17),"Y")')).toBe(6);
    expect(calc('DATEDIF(DATE(2020,5,15),DATE(2026,12,17),"M")')).toBe(79);
    expect(calc('DATEDIF(DATE(2020,5,15),DATE(2026,12,17),"YM")')).toBe(7);
    expect(calc('DATEDIF(DATE(2020,5,15),DATE(2026,12,17),"MD")')).toBe(2);
    expect(calc('DATEDIF(DATE(2026,12,17),DATE(2020,5,15),"D")')).toBe("#NUM!");
    expect(calc("DAYS(DATE(2026,12,25),DATE(2026,12,17))")).toBe(8);
  });
  it("dias úteis com feriados", () => {
    // 17/12/2026 é quinta; 25/12 é feriado
    expect(calc("NETWORKDAYS(DATE(2026,12,17),DATE(2026,12,31))")).toBe(11);
    expect(calc("NETWORKDAYS(DATE(2026,12,17),DATE(2026,12,31),DATE(2026,12,25))")).toBe(10);
    expect(calc("WORKDAY(DATE(2026,12,17),5)")).toBe(data(2026, 12, 24));
    expect(calc("WORKDAY(DATE(2026,12,17),6,DATE(2026,12,25))")).toBe(data(2026, 12, 28));
    expect(calc("WORKDAY(DATE(2026,12,21),-1)")).toBe(data(2026, 12, 18));
    expect(calc("DIATRABALHOTOTAL(DATA(2026;12;17);DATA(2026;12;31))", PT_BR)).toBe(11);
  });
  it("HORA, MINUTO, SEGUNDO, TEMPO, DATA.VALOR, NÚMSEMANA", () => {
    expect(calc("HOUR(TIME(13,45,30))")).toBe(13);
    expect(calc("MINUTE(TIME(13,45,30))")).toBe(45);
    expect(calc("SECOND(TIME(13,45,30))")).toBe(30);
    perto(calc("TIME(25,0,0)"), 1 / 24);
    expect(calc('DATEVALUE("17/12/2026")')).toBe(data(2026, 12, 17));
    expect(calc('DATEVALUE("2026-12-17")')).toBe(data(2026, 12, 17));
    expect(calc('DATEVALUE("ontem")')).toBe("#VALUE!");
    expect(calc("WEEKNUM(DATE(2026,12,17))")).toBe(51);
    expect(calc("ISOWEEKNUM(DATE(2026,1,1))")).toBe(1);
    expect(calc("ISOWEEKNUM(DATE(2027,1,1))")).toBe(53);
  });
});

describe("texto", () => {
  it("CARACT, CÓDIGO, TIRAR, VALORNUMÉRICO, TEXTOANTES/DEPOIS", () => {
    expect(calc("CHAR(65)")).toBe("A");
    expect(calc("CHAR(128)")).toBe("€");
    expect(calc('CODE("Ação")')).toBe(65);
    expect(calc('CLEAN("a"&CHAR(10)&"b")')).toBe("ab");
    expect(calc('NUMBERVALUE("1.234,5",",",".")')).toBe(1234.5);
    expect(calc('VALORNUMÉRICO("12,5%")', PT_BR)).toBe(0.125);
    expect(calc('TEXTBEFORE("0001234-56.2026.8.19.0001",".")')).toBe("0001234-56");
    expect(calc('TEXTAFTER("0001234-56.2026.8.19.0001",".",-1)')).toBe("0001");
    expect(calc('TEXTAFTER("abc","x")')).toBe("#N/A");
  });
});

describe("matemática e informação", () => {
  it("arredondar, divisão inteira, MDC/MMC, trigonometria", () => {
    expect(calc("MROUND(17,5)")).toBe(15);
    expect(calc("MROUND(17.5,5)")).toBe(20);
    expect(calc("EVEN(3)")).toBe(4);
    expect(calc("ODD(-2)")).toBe(-3);
    expect(calc("QUOTIENT(7,2)")).toBe(3);
    expect(calc("GCD(12,18)")).toBe(6);
    expect(calc("LCM(4,6)")).toBe(12);
    expect(calc("FACT(5)")).toBe(120);
    perto(calc("SIN(RADIANS(30))"), 0.5);
    expect(calc("SUMSQ(A1:A3)")).toBe(14);
    const r = calc("RANDBETWEEN(1,3)") as number;
    expect([1, 2, 3]).toContain(r);
  });
  it("LIN, COL, LINS, COLS, PROC, ÉPAR, N, T", () => {
    expect(calc("ROW(C7)")).toBe(7);
    expect(calc("COLUMN(C7)")).toBe(3);
    expect(calc("ROWS(A1:C4)")).toBe(4);
    expect(calc("COLUMNS(A1:C4)")).toBe(3);
    expect(calc("LOOKUP(2.5,A1:A4,C1:C4)")).toBe(20);
    expect(calc("ISEVEN(4)")).toBe(true);
    expect(calc("ISODD(4)")).toBe(false);
    expect(calc("ISERR(1/0)")).toBe(true);
    expect(calc("ISERR(NA())")).toBe(false);
    expect(calc("N(TRUE)")).toBe(1);
    expect(calc("T(5)")).toBe("");
  });
});

describe("finanças (conferidas com o Excel)", () => {
  it("PGTO, VF, VP, NPER, VPL, TIR, TAXA", () => {
    perto(calc("PMT(0.01,12,10000)"), -888.4878867, 5);
    perto(calc("FV(0.005,24,-500)"), 12715.97762, 4);
    perto(calc("PV(0.01,12,-888.4878867)"), 10000, 4);
    perto(calc("NPER(0.01,-888.4878867,10000)"), 12, 6);
    perto(calc("NPV(0.1,-1000,300,400,500)"), -19.12438, 4);
    // constante de matriz {…} ainda não é lida pelo motor: o fluxo vai em células
    const p = base();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("f", ["-1000", "300", "400", "500"].map((t, l) => mudancaTexto(p, a, l, 6, t)).concat(mudancaTexto(p, a, 20, 5, "=IRR(G1:G4)"))));
    recalcular(p);
    perto(a.celulas.get(chave(20, 5))?.valor, 0.0889633947, 6);
    perto(calc("RATE(12,-888.4878867,10000)"), 0.01, 7);
    perto(calc("PGTO(1%;12;10000)", PT_BR), -888.4878867, 5);
  });
});

describe("prefixo _xlfn do Excel", () => {
  it("lê funções novas gravadas com prefixo e grava com prefixo", () => {
    expect(paraTexto(analisar("_xlfn.STDEV.S(A1:A4)"))).toBe("_xlfn.STDEV.S(A1:A4)");
    // o Excel só reconhece SORT e FILTER no arquivo com o prefixo completo; sem ele a fórmula vira #NOME?
    expect(paraTexto(analisar("_xlfn._xlws.SORT(A1:A4)"))).toBe("_xlfn._xlws.SORT(A1:A4)");
    expect(calc("_xlfn.XLOOKUP(3,A1:A4,C1:C4)")).toBe(30);
    expect(calc("_xlfn.IFS(A1>5,1,TRUE,2)")).toBe(2);
    // digitado em português: vai para o arquivo com o prefixo que o Excel exige
    expect(formulaDeTela("PROCX(3;A1:A4;C1:C4)", PT_BR)).toBe("_xlfn.XLOOKUP(3,A1:A4,C1:C4)");
    expect(formulaDeTela("SOMA(A1:A4)", PT_BR)).toBe("SUM(A1:A4)");
  });
});
