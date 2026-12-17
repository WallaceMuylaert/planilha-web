import { describe, expect, it } from "vitest";
import { analisar, avaliar, formulaDeTela, formulaParaTela, paraTexto } from "../src/formulas";
import { PT_BR } from "../src/numfmt";

describe("constantes de matriz", () => {
  it("lê e escreve {1,2;3,4} no arquivo e {1\\2;3\\4} na tela em português", () => {
    expect(paraTexto(analisar("{1,2;3,4}"))).toBe("{1,2;3,4}");
    expect(formulaParaTela("SUM({1,2;3,4})", PT_BR)).toBe("SOMA({1\\2;3\\4})");
    expect(formulaDeTela("SOMA({1\\2;3\\4})", PT_BR)).toBe("SUM({1,2;3,4})");
  });
  it("aceita texto, lógico, negativo e erro", () => {
    expect(paraTexto(analisar('{"a",TRUE,-2.5,#N/A}'))).toBe('{"a",TRUE,-2.5,#N/A}');
  });
  it("rejeita linhas de tamanhos diferentes e fórmulas dentro", () => {
    expect(() => analisar("{1,2;3}")).toThrow();
    expect(() => analisar("{1+1,2}")).toThrow();
  });
});

import { lerCsv } from "../src/csv";
import { recalcular } from "../src/formulas";

describe("matriz em funções", () => {
  it("SUM, IRR e operações com matriz", () => {
    const p = lerCsv("x\n");
    const a = p.abas[0]!;
    const por = (l: number, f: string) => a.celulas.set(`${l},0`, { valor: null, texto: "", estilo: 0, formula: f });
    por(1, "SUM({1,2;3,4})");
    por(2, "ROUND(IRR({-100,60,60}),4)");
    por(3, "SUM({1,2,3}*{10,20,30})");
    por(4, "INDEX({10,20,30},2)");
    por(5, "MATCH(20,{10,20,30},0)");
    a.linhas = 6;
    recalcular(p);
    expect([1, 2, 3, 4, 5].map((l) => a.celulas.get(`${l},0`)!.valor)).toEqual([10, 0.1307, 140, 20, 2]);
  });
});
