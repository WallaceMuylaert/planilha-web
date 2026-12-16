import { describe, expect, it } from "vitest";
import { expandirMesclagens, intervaloEntre, irParaBorda, moverSeta, regiaoAtual, semCabecalho } from "../src/selecao";
import { paraTSV, deTSV } from "../src/colar";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";
import type { Aba } from "../src/model";

const aba = (): Aba => lerXlsx(xlsxDeTeste()).abas[0]!;

describe("seleção e teclado", () => {
  it("intervalo entre dois cantos, em qualquer direção", () => {
    expect(intervaloEntre({ l: 3, c: 4 }, { l: 1, c: 2 })).toEqual({ l1: 1, c1: 2, l2: 3, c2: 4 });
  });
  it("seleção que toca uma mesclagem a inclui inteira", () => {
    const a = aba();
    expect(expandirMesclagens(a, { l1: 3, c1: 1, l2: 4, c2: 1 })).toEqual({ l1: 3, c1: 0, l2: 5, c2: 2 });
    expect(expandirMesclagens(a, { l1: 0, c1: 0, l2: 1, c2: 1 })).toEqual({ l1: 0, c1: 0, l2: 1, c2: 1 });
  });
  it("setas não saem da planilha", () => {
    const a = aba();
    expect(moverSeta(a, { l: 0, c: 0 }, "ArrowUp", false)).toEqual({ l: 0, c: 0 });
    expect(moverSeta(a, { l: 0, c: 0 }, "ArrowLeft", false)).toEqual({ l: 0, c: 0 });
    expect(moverSeta(a, { l: 0, c: 0 }, "ArrowDown", false)).toEqual({ l: 1, c: 0 });
    expect(moverSeta(a, { l: 0, c: 0 }, "ArrowRight", false)).toEqual({ l: 0, c: 1 });
  });
  it("Ctrl+seta pula para a próxima ilha de dados, depois para a borda", () => {
    const a = aba();
    // A1 tem dado, A2 vazio, A3 tem dado
    expect(irParaBorda(a, { l: 0, c: 0 }, 1, 0)).toEqual({ l: 2, c: 0 });
    expect(irParaBorda(a, { l: 2, c: 0 }, 1, 0)).toEqual({ l: 1048575, c: 0 });
    expect(irParaBorda(a, { l: 0, c: 0 }, 0, 1)).toEqual({ l: 0, c: 1 });
    expect(irParaBorda(a, { l: 0, c: 1 }, 0, 1)).toEqual({ l: 0, c: 3 });
    expect(irParaBorda(a, { l: 0, c: 3 }, 0, -1)).toEqual({ l: 0, c: 1 });
  });
  it("Ctrl+seta de volta para a origem", () => {
    const a = aba();
    expect(irParaBorda(a, { l: 2, c: 0 }, -1, 0)).toEqual({ l: 0, c: 0 });
    expect(irParaBorda(a, { l: 50, c: 0 }, -1, 0)).toEqual({ l: 2, c: 0 });
    expect(irParaBorda(a, { l: 0, c: 0 }, -1, 0)).toEqual({ l: 0, c: 0 });
  });
});

describe("copiar e colar (texto com tabulação)", () => {
  it("copia o que aparece na tela", () => {
    expect(paraTSV(aba(), { l1: 0, c1: 0, l2: 0, c2: 3 })).toBe("Região\t01/01/2024\t\tR$ 1.234,50");
  });
  it("vai e volta, inclusive com aspas, tabulação e quebra de linha dentro do campo", () => {
    const m = [["a", 'diz "oi"', "x\ty"], ["linha1\nlinha2", "", "z"]];
    const texto = m.map((l) => l.map((t) => (/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t)).join("\t")).join("\n");
    expect(deTSV(texto)).toEqual(m);
  });
  it("aceita \\r\\n e ignora a quebra final do Excel", () => {
    expect(deTSV("1\t2\r\n3\t4\r\n")).toEqual([["1", "2"], ["3", "4"]]);
    expect(deTSV("")).toEqual([]);
    expect(deTSV("só")).toEqual([["só"]]);
  });
});

describe("região de dados", () => {
  it("cresce enquanto houver dados encostados e para no vazio", () => {
    const a = aba();
    expect(regiaoAtual(a, { l: 100, c: 100 })).toEqual({ l1: 100, c1: 100, l2: 100, c2: 100 });
    const r = regiaoAtual(a, { l: 0, c: 0 });
    expect(r.l1).toBe(0);
    expect(r.c1).toBe(0);
  });
  it("tira o título quando é texto sobre números", () => {
    const a = aba();
    a.celulas.set("30,0", { valor: "Valor", texto: "Valor", estilo: 0 });
    a.celulas.set("31,0", { valor: 5, texto: "5", estilo: 0 });
    expect(semCabecalho(a, { l1: 30, c1: 0, l2: 31, c2: 0 }, 0).l1).toBe(31);
    expect(semCabecalho(a, { l1: 0, c1: 0, l2: 2, c2: 0 }, 0).l1).toBe(0);
  });
});
