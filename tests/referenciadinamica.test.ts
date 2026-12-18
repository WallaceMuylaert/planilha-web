import { describe, expect, it } from "vitest";
import { Historico, comandoCelulas, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function montar() {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;
  aba.celulas.clear();
  const poe = (l: number, c: number, t: string) => {
    comandoCelulas("x", [mudancaTexto(p, aba, l, c, t)]).fazer();
    recalcular(p, { mudadas: [{ aba, chaves: [`${l},${c}`] }] });
  };
  // A1:C4 = 1..12
  for (let l = 0; l < 4; l++) for (let c = 0; c < 3; c++) poe(l, c, String(l * 3 + c + 1));
  const v = (l: number, c: number) => aba.celulas.get(`${l},${c}`)?.valor ?? null;
  return { p, aba, poe, v };
}

describe("OFFSET (DESLOC)", () => {
  it("uma célula e um intervalo", () => {
    const { poe, v } = montar();
    poe(6, 0, "=OFFSET(A1,2,1)");
    expect(v(6, 0)).toBe(8); // B3
    poe(6, 1, "=SUM(OFFSET(A1,1,1,2,2))");
    expect(v(6, 1)).toBe(5 + 6 + 8 + 9);
    poe(6, 2, "=DESLOC(A1;0;0;3;1)");
    expect(v(6, 2)).toBe(1); // sozinha numa célula: primeiro valor
  });

  it("altura e largura padrão vêm da referência; negativos andam para trás", () => {
    const { poe, v } = montar();
    poe(6, 0, "=SUM(OFFSET(A1:B2,1,1))");
    expect(v(6, 0)).toBe(5 + 6 + 8 + 9);
    poe(6, 1, "=OFFSET(C4,-1,-1)");
    expect(v(6, 1)).toBe(8);
  });

  it("fora da planilha ou tamanho inválido dá #REF!", () => {
    const { poe, v } = montar();
    poe(6, 0, "=OFFSET(A1,-1,0)");
    expect(v(6, 0)).toBe("#REF!");
    poe(6, 1, "=OFFSET(A1,0,0,0,1)");
    expect(v(6, 1)).toBe("#REF!");
    poe(6, 2, "=OFFSET(5,1,1)");
    expect(v(6, 2)).toBe("#REF!");
  });

  it("recalcula quando os dados mudam e quando o deslocamento muda", () => {
    const { poe, v } = montar();
    poe(8, 0, "1");
    poe(6, 0, "=OFFSET(A1,I1,0)".replace("I1", "A9"));
    expect(v(6, 0)).toBe(4); // A2
    poe(8, 0, "3");
    expect(v(6, 0)).toBe(10); // A4
    poe(3, 0, "99");
    expect(v(6, 0)).toBe(99);
  });

  it("ROWS, COLUMNS e ROW enxergam o intervalo deslocado", () => {
    const { poe, v } = montar();
    poe(6, 0, "=ROWS(OFFSET(A1,0,0,3,2))");
    poe(6, 1, "=COLUMNS(OFFSET(A1,0,0,3,2))");
    poe(6, 2, "=ROW(OFFSET(A1,2,0))");
    expect([v(6, 0), v(6, 1), v(6, 2)]).toEqual([3, 2, 3]);
  });
});

describe("INDIRECT (INDIRETO)", () => {
  it("texto com a referência, montado com outras células", () => {
    const { poe, v } = montar();
    poe(6, 0, '=INDIRECT("B2")');
    expect(v(6, 0)).toBe(5);
    poe(6, 1, '=SUM(INDIRECT("A1:A3"))');
    expect(v(6, 1)).toBe(1 + 4 + 7);
    poe(8, 0, "C");
    poe(6, 2, '=INDIRECT(A9&"4")');
    expect(v(6, 2)).toBe(12);
    poe(8, 0, "B");
    expect(v(6, 2)).toBe(11);
  });

  it("outra aba, nome definido, e textos que não são referência", () => {
    const { p, aba, poe, v } = montar();
    const outra = p.abas[1];
    if (outra) {
      comandoCelulas("x", [mudancaTexto(p, outra, 0, 0, "77")]).fazer();
      poe(6, 0, `=INDIRECT("'${outra.nome}'!A1")`);
      expect(v(6, 0)).toBe(77);
    }
    poe(7, 0, '=INDIRECT("1+1")');
    expect(v(7, 0)).toBe("#REF!");
    poe(7, 1, '=INDIRECT("")');
    expect(v(7, 1)).toBe("#REF!");
    poe(7, 2, '=INDIRECT("SUM(A1:A3)")');
    expect(v(7, 2)).toBe("#REF!");
    poe(7, 3, '=INDIRECT("A1",FALSE)');
    expect(v(7, 3)).toBe("#REF!");
    void aba;
  });

  it("volta e meia grava e lê no .xlsx com o nome em inglês", () => {
    const { p, poe } = montar();
    poe(6, 0, '=INDIRETO("B2")');
    poe(6, 1, "=DESLOC(A1;1;1)");
    const q = lerXlsx(escreverXlsx(p));
    expect(q.abas[0]!.celulas.get("6,0")?.formula).toBe('INDIRECT("B2")');
    expect(q.abas[0]!.celulas.get("6,1")?.formula).toBe("OFFSET(A1,1,1)");
    void Historico;
  });
});
