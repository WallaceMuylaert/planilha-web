import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { biff, ole, rec, workbookComFormulas } from "./biff";

// ---- fórmulas do .xls (BIFF8): ptgs montados à mão, como no teste do .xlsb
const { u16, u32, f64, celula } = biff;
const ref = (l: number, c: number, rel = true): number[] => [...u16(l), ...u16(c | (rel ? 0xc000 : 0))];
const area = (l1: number, c1: number, l2: number, c2: number): number[] => [...u16(l1), ...u16(l2), ...u16(c1 | 0xc000), ...u16(c2 | 0xc000)];
const form = (l: number, c: number, v: number, rgce: number[]): number[] => rec(0x0006, [...celula(l, c, 0), ...f64(v), ...u16(0), ...u32(0), ...u16(rgce.length), ...rgce]);
const num = (l: number, c: number, n: number): number[] => rec(0x0203, [...celula(l, c, 0), ...f64(n)]);
const funcVar = (n: number, idx: number): number[] => [0x42, n, ...u16(idx)];
const ler = (cels: number[][]) => lerArquivo(ole(workbookComFormulas(cels)), { nome: "f.xls" });
const f = (p: ReturnType<typeof ler>, l: number, c: number) => p.abas[0]!.celulas.get(`${l},${c}`)?.formula;

describe("xls: fórmulas", () => {
  it("operadores, referências, função, outra aba e texto", () => {
    const p = ler([
      num(0, 0, 5), num(0, 1, 7),
      form(0, 2, 19, [0x44, ...ref(0, 0), 0x44, ...ref(0, 1), 0x1e, ...u16(2), 0x05, 0x03]),
      form(0, 3, 12, [0x45, ...area(0, 0, 0, 1), ...funcVar(1, 4)]),
      form(0, 4, 9, [0x44, ...ref(0, 0, false), 0x15, 0x17, 2, 0, 0x6f, 0x6b, 0x08]),
      form(0, 5, 9, [0x3a, ...u16(1), ...ref(0, 0)]),
      form(0, 6, 1, [0x45, ...area(0, 0, 3, 0), 0x19, 0x10, ...u16(0)]),
    ]);
    expect(f(p, 0, 2)).toBe("A1+B1*2");
    expect(f(p, 0, 3)).toBe("SUM(A1:B1)");
    expect(f(p, 0, 4)).toBe('($A$1)&"ok"');
    expect(f(p, 0, 5)).toBe("'Minha aba'!A1");
    expect(f(p, 0, 6)).toBe("SUM(A1:A4)");
    expect(p.abas[0]!.celulas.get("0,2")?.valor).toBe(19);
  });
  it("fórmula compartilhada e o que não conhecemos", () => {
    const p = ler([
      num(0, 0, 1), num(1, 0, 2),
      form(0, 2, 2, [0x01, ...u16(0), ...u16(2)]),
      rec(0x04bc, [...u16(0), ...u16(1), 2, 2, 0, 0, ...u16(9), 0x2c, ...u16(0), ...u16(0xc0fe), 0x1e, ...u16(2), 0x05]), // C1:C2 = (2 colunas à esquerda)*2
      form(1, 2, 4, [0x01, ...u16(1), ...u16(2)]),
      form(2, 2, 3, [0x43, ...u32(1)]), // nome definido
      form(3, 2, 3, [0x44, ...ref(0, 0), ...funcVar(1, 255)]), // função do usuário
    ]);
    expect(f(p, 0, 2)).toBe("A1*2");
    expect(f(p, 1, 2)).toBe("A2*2");
    expect(f(p, 2, 2)).toBeUndefined();
    expect(f(p, 3, 2)).toBeUndefined();
    expect(p.abas[0]!.celulas.get("2,2")?.valor).toBe(3);
  });
});
