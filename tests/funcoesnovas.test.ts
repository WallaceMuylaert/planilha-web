import { describe, expect, it } from "vitest";
import { comandoCelulas, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

const pt = (f: string): string => f.split(/("[^"]*")/).map((x, i) => (i % 2 ? x : x.replace(/,/g, ";").replace(/(\d)\.(\d)/g, "$1,$2"))).join("");

function calc(formula: string, dados: string[][] = [["1", "2"], ["2", "4"], ["3", "7"], ["4", "8"]]) {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;
  aba.celulas.clear();
  const poe = (l: number, c: number, t: string) => comandoCelulas("x", [mudancaTexto(p, aba, l, c, t)]).fazer();
  dados.forEach((r, l) => r.forEach((t, c) => poe(l, c, t)));
  // vírgula fora de aspas vira ";" (a região padrão é pt-BR, onde "1,4" é um número)
  poe(10, 5, pt(formula));
  recalcular(p);
  const v = (l: number, c: number) => aba.celulas.get(`${l},${c}`)?.valor ?? null;
  return { p, aba, v, valor: v(10, 5) };
}
const perto = (a: unknown, b: number) => expect(a as number).toBeCloseTo(b, 6);

describe("funções novas", () => {
  it("percentil, quartil, posto e moda", () => {
    perto(calc("=PERCENTILE(A1:A4,0.25)").valor, 1.75);
    perto(calc("=PERCENTILE.EXC(A1:A4,0.25)").valor, 1.25);
    perto(calc("=QUARTILE(A1:A4,3)").valor, 3.25);
    expect(calc("=QUARTILE(A1:A4,9)").valor).toBe("#NUM!");
    expect(calc("=RANK.EQ(3,A1:A4)").valor).toBe(2);
    expect(calc("=RANK.AVG(2,A1:A4,1)", [["1"], ["2"], ["2"], ["5"]]).valor).toBe(2.5);
    expect(calc("=MODE(A1:A4)", [["1"], ["2"], ["2"], ["5"]]).valor).toBe(2);
    expect(calc("=MODE(A1:A4)").valor).toBe("#N/A");
    expect(calc("=PERCENTIL(A1:A4,0.5)").valor).toBe(2.5);
  });

  it("regressão e correlação", () => {
    // y = 2x: dados A (x) e B (y)
    const d = [["1", "2"], ["2", "4"], ["3", "6"], ["4", "8"]];
    perto(calc("=SLOPE(B1:B4,A1:A4)", d).valor, 2);
    perto(calc("=INTERCEPT(B1:B4,A1:A4)", d).valor, 0);
    perto(calc("=CORREL(A1:A4,B1:B4)", d).valor, 1);
    perto(calc("=RSQ(B1:B4,A1:A4)", d).valor, 1);
    perto(calc("=FORECAST(5,B1:B4,A1:A4)", d).valor, 10);
    perto(calc("=COVARIANCE.P(A1:A4,B1:B4)", d).valor, 2.5);
    perto(calc("=COVARIANCE.S(A1:A4,B1:B4)", d).valor, 10 / 3);
    expect(calc("=CORREL(A1:A3,B1:B4)").valor).toBe("#N/A");
  });

  it("médias e desvios", () => {
    perto(calc("=GEOMEAN(1,4)").valor, 2);
    perto(calc("=HARMEAN(1,4)").valor, 1.6);
    perto(calc("=AVEDEV(A1:A4)").valor, 1);
    perto(calc("=DEVSQ(A1:A4)").valor, 5);
    expect(calc("=GEOMEAN(0,4)").valor).toBe("#NUM!");
  });

  it("combinatória e hiperbólicas", () => {
    expect(calc("=COMBIN(5,2)").valor).toBe(10);
    expect(calc("=PERMUT(5,2)").valor).toBe(20);
    expect(calc("=COMBIN(2,5)").valor).toBe("#NUM!");
    perto(calc("=COSH(0)").valor, 1);
    perto(calc("=ASINH(SINH(1.5))").valor, 1.5);
    expect(calc("=ACOSH(0.5)").valor).toBe("#NUM!");
  });

  it("juros e amortização (conferidos à mão)", () => {
    perto(calc("=IPMT(0.1,1,2,1000)").valor, -100);
    perto(calc("=IPMT(0.1,2,2,1000)").valor, -52.380952381);
    perto(calc("=PPMT(0.1,1,2,1000)").valor, -476.190476190);
    perto(calc("=SLN(1000,100,9)").valor, 100);
    perto(calc("=SYD(1000,100,4,1)").valor, 360);
    perto(calc("=EFFECT(0.12,12)").valor, 0.126825030);
    perto(calc("=NOMINAL(0.126825030131,12)").valor, 0.12);
    expect(calc("=IPMT(0.1,3,2,1000)").valor).toBe("#NUM!");
  });

  it("XMATCH e FIXED", () => {
    const d = [["10"], ["20"], ["30"], ["20"]];
    expect(calc("=XMATCH(20,A1:A4)", d).valor).toBe(2);
    expect(calc("=XMATCH(20,A1:A4,0,-1)", d).valor).toBe(4);
    expect(calc("=XMATCH(25,A1:A4,-1)", d).valor).toBe(2);
    expect(calc("=XMATCH(25,A1:A4,1)", d).valor).toBe(3);
    expect(calc("=XMATCH(99,A1:A4)", d).valor).toBe("#N/A");
    expect(calc("=FIXED(1234.567,1)").valor).toBe("1.234,6");
    expect(calc("=FIXED(1234.567,0,TRUE)").valor).toBe("1235");
  });

  it("funções de matriz espalham o resultado", () => {
    const d = [["3", "x"], ["1", "y"], ["2", "z"]];
    const t = calc("=SORTBY(A1:B3,A1:A3,-1)", d);
    expect([t.v(10, 5), t.v(11, 5), t.v(12, 5), t.v(10, 6)]).toEqual([3, 2, 1, "x"]);
    const k = calc("=TAKE(A1:B3,2,1)", d);
    expect([k.v(10, 5), k.v(11, 5), k.v(12, 5)]).toEqual([3, 1, null]);
    const q = calc("=DROP(A1:B3,1)", d);
    expect([q.v(10, 5), q.v(11, 6)]).toEqual([1, "z"]);
    const h = calc("=HSTACK(A1:A2,B1:B2)", d);
    expect([h.v(10, 5), h.v(10, 6), h.v(11, 6)]).toEqual([3, "x", "y"]);
    const vv = calc("=VSTACK(A1:A2,A3)", d);
    expect([vv.v(10, 5), vv.v(11, 5), vv.v(12, 5)]).toEqual([3, 1, 2]);
    const cc = calc("=CHOOSECOLS(A1:B3,2)", d);
    expect([cc.v(10, 5), cc.v(12, 5)]).toEqual(["x", "z"]);
    const cr = calc("=CHOOSEROWS(A1:B3,-1,1)", d);
    expect([cr.v(10, 5), cr.v(11, 5)]).toEqual([2, 3]);
    const tc = calc("=TOCOL(A1:B2)", d);
    expect([tc.v(10, 5), tc.v(11, 5), tc.v(12, 5), tc.v(13, 5)]).toEqual([3, "x", 1, "y"]);
    const tr = calc("=TOROW(A1:A3)", d);
    expect([tr.v(10, 5), tr.v(10, 6), tr.v(10, 7)]).toEqual([3, 1, 2]);
    const m = calc("=MMULT(A1:B2,A1:B2)", [["1", "2"], ["3", "4"]]);
    expect([m.v(10, 5), m.v(10, 6), m.v(11, 5), m.v(11, 6)]).toEqual([7, 10, 15, 22]);
    const s = calc('=TEXTSPLIT("a-b;c-d","-",";")');
    expect([s.v(10, 5), s.v(10, 6), s.v(11, 5), s.v(11, 6)]).toEqual(["a", "b", "c", "d"]);
  });

  it("no arquivo saem com o prefixo certo e voltam", () => {
    const { p, aba } = calc("=SORT(A1:A4)");
    comandoCelulas("x", [mudancaTexto(p, aba, 10, 8, "=UNIQUE(A1:A4)"), mudancaTexto(p, aba, 10, 10, "=PERCENTILE.INC(A1:A4;0,5)")]).fazer();
    recalcular(p);
    const q = lerXlsx(escreverXlsx(p));
    expect(q.abas[0]!.celulas.get("10,5")?.formula).toBe("_xlfn._xlws.SORT(A1:A4)");
    expect(q.abas[0]!.celulas.get("10,8")?.formula).toBe("_xlfn.UNIQUE(A1:A4)");
    expect(q.abas[0]!.celulas.get("10,10")?.formula).toBe("_xlfn.PERCENTILE.INC(A1:A4,0.5)");
  });
});
