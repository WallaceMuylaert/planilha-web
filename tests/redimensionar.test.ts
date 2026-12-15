import { describe, expect, it } from "vitest";
import { divisaProxima, larguraIdeal, tamanhoArrastado } from "../src/redimensionar";

const bordas = [
  { indice: 0, pos: 100, tamanho: 100 },
  { indice: 1, pos: 200, tamanho: 100 },
  { indice: 2, pos: 200, tamanho: 0 }, // oculta: mesma posição da anterior
  { indice: 3, pos: 300, tamanho: 100 },
];

describe("redimensionar", () => {
  it("acha a divisa perto do ponteiro", () => {
    expect(divisaProxima(bordas, 101)?.indice).toBe(0);
    expect(divisaProxima(bordas, 197)?.indice).toBe(1);
  });
  it("ignora fora da tolerância e colunas ocultas", () => {
    expect(divisaProxima(bordas, 150)).toBeNull();
    expect(divisaProxima(bordas, 200)?.indice).toBe(1);
  });
  it("arrasta com piso", () => {
    expect(tamanhoArrastado(100, 30)).toBe(130);
    expect(tamanhoArrastado(100, -500)).toBe(4);
  });
  it("largura ideal usa a maior medida, com folga e piso", () => {
    expect(larguraIdeal([40, 120.2, 80])).toBe(129);
    expect(larguraIdeal([])).toBe(20);
    expect(larguraIdeal([2])).toBe(20);
  });
});
