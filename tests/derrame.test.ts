import { describe, expect, it } from "vitest";
import { Historico, comandoCelulas, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function montar(linhas: string[][]) {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;
  aba.celulas.clear();
  const poe = (l: number, c: number, t: string) => {
    comandoCelulas("x", [mudancaTexto(p, aba, l, c, t)]).fazer();
    recalcular(p, { mudadas: [{ aba, chaves: [`${l},${c}`] }] });
  };
  linhas.forEach((r, l) => r.forEach((t, c) => t !== "" && poe(l, c, t)));
  const v = (l: number, c: number) => aba.celulas.get(`${l},${c}`)?.valor ?? null;
  return { p, aba, poe, v };
}

describe("matrizes dinâmicas", () => {
  it("SORT (CLASSIFICAR) espalha o resultado e ordena", () => {
    const { p, aba, poe, v } = montar([["30", "c"], ["10", "a"], ["20", "b"]]);
    poe(0, 3, "=SORT(A1:B3)");
    expect([v(0, 3), v(1, 3), v(2, 3)]).toEqual([10, 20, 30]);
    expect([v(0, 4), v(1, 4), v(2, 4)]).toEqual(["a", "b", "c"]);
    expect(aba.celulas.get("0,3")?.derrame).toEqual({ filas: 3, cols: 2 });
    poe(0, 3, "=CLASSIFICAR(A1:B3;1;-1)".replace(/;/g, ","));
    expect([v(0, 3), v(2, 3)]).toEqual([30, 10]);
    // mudar a origem de dados refaz o derrame
    poe(1, 0, "99");
    expect(v(0, 3)).toBe(99);
    void p;
  });

  it("FILTER, UNIQUE, SEQUENCE e TRANSPOSE", () => {
    const { v, poe } = montar([["1", "x"], ["5", "y"], ["9", "x"], ["5", "z"]]);
    poe(0, 3, "=FILTER(A1:A4,A1:A4>3)");
    expect([v(0, 3), v(1, 3), v(2, 3)]).toEqual([5, 9, 5]);
    poe(0, 5, "=UNIQUE(B1:B4)");
    expect([v(0, 5), v(1, 5), v(2, 5), v(3, 5)]).toEqual(["x", "y", "z", null]);
    poe(0, 7, "=SEQUENCE(2,3,10,5)");
    expect([v(0, 7), v(0, 8), v(0, 9), v(1, 7), v(1, 9)]).toEqual([10, 15, 20, 25, 35]);
    poe(5, 0, "=TRANSPOSE(A1:B2)");
    expect([v(5, 0), v(5, 1), v(6, 0), v(6, 1)]).toEqual([1, 5, "x", "y"]);
    poe(0, 10, '=FILTER(A1:A4,A1:A4>100,"nada")');
    expect(v(0, 10)).toBe("nada");
  });

  it("encolher limpa as sobras; uma célula no caminho dá #SPILL!", () => {
    const { aba, v, poe } = montar([["3"], ["1"], ["2"]]);
    poe(0, 2, "=FILTER(A1:A3,A1:A3>1)");
    expect([v(0, 2), v(1, 2), v(2, 2)]).toEqual([3, 2, null]);
    poe(1, 0, "5");
    expect(v(2, 2)).toBe(2);
    poe(0, 0, "0");
    poe(2, 0, "0");
    expect(v(0, 2)).toBe(5);
    expect(aba.celulas.get("0,2")?.derrame).toBeUndefined();
    expect(v(1, 2)).toBeNull();
    expect(v(2, 2)).toBeNull();
    poe(0, 0, "9");
    poe(2, 0, "9");
    poe(1, 2, "bloqueio");
    expect(aba.celulas.get("0,2")?.valor).toBe("#SPILL!");
    expect(aba.celulas.get("0,2")?.erro).toBe(true);
    expect(v(2, 2)).toBeNull();
  });

  it("outras fórmulas enxergam as células derramadas", () => {
    const { v, poe } = montar([["3"], ["1"], ["2"]]);
    poe(0, 3, "=SUM(C1:C3)");
    poe(0, 2, "=SORT(A1:A3)");
    expect(v(0, 3)).toBe(6);
  });

  it("desfazer a criação tira o derrame inteiro", () => {
    const { p, aba, poe, v } = montar([["3"], ["1"], ["2"]]);
    const h = new Historico();
    const c = comandoCelulas("x", [mudancaTexto(p, aba, 0, 2, "=SORT(A1:A3)")]);
    c.fazer();
    recalcular(p, { mudadas: [{ aba, chaves: ["0,2"] }] });
    expect(v(2, 2)).toBe(3);
    c.desfazer();
    recalcular(p, { mudadas: [{ aba, chaves: ["0,2"] }] });
    expect(v(0, 2)).toBeNull();
    expect(v(2, 2)).toBeNull();
    void h;
  });

  it("não derrama fórmulas comuns que devolvem matriz (nada que já funcionava muda)", () => {
    const { aba, v, poe } = montar([["3"], ["1"], ["2"]]);
    poe(0, 2, "=A1:A3");
    expect(v(0, 2)).toBe(3);
    expect(aba.celulas.has("1,2")).toBe(false);
  });

  it("grava como fórmula de matriz no .xlsx e volta igual", () => {
    const { p, aba, poe } = montar([["3"], ["1"], ["2"]]);
    poe(0, 2, "=SORT(A1:A3)");
    const q = lerXlsx(escreverXlsx(p));
    const a = q.abas[0]!;
    expect(a.celulas.get("0,2")?.derrame).toEqual({ filas: 3, cols: 1 });
    expect(a.celulas.get("2,2")?.deOrigem).toEqual({ l: 0, c: 2 });
    recalcular(q);
    expect(a.celulas.get("2,2")?.valor).toBe(3);
    expect(a.celulas.get("0,2")?.valor).toBe(1);
    void aba;
  });
});
