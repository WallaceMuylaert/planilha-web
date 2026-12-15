import { describe, expect, it } from "vitest";
import { quebrarTexto, textoDeNumero } from "../src/texto";

const medir = (t: string): number => t.length * 10;

describe("texto na célula", () => {
  it("quebra por palavra", () => {
    expect(quebrarTexto(medir, "uma frase de teste", 90)).toEqual(["uma frase", "de teste"]);
  });
  it("respeita quebra de linha", () => {
    expect(quebrarTexto(medir, "a\nb", 100)).toEqual(["a", "b"]);
  });
  it("parte palavra maior que a largura", () => {
    expect(quebrarTexto(medir, "abcdefghij", 40)).toEqual(["abcd", "efgh", "ij"]);
  });
  it("palavra comprida no meio da frase não some", () => {
    const linhas = quebrarTexto(medir, "oi abcdefgh fim", 40);
    expect(linhas.join("")).toBe("oiabcdefghfim");
    expect(linhas.every((l) => medir(l) <= 40)).toBe(true);
  });
  it("número que cabe fica como está", () => {
    expect(textoDeNumero(medir, "1234", 50)).toBe("1234");
  });
  it("pequena folga não vira #### (fonte de reserva mais larga)", () => {
    expect(textoDeNumero(medir, "123456", 55)).toBe("123456");
  });
  it("número que não cabe vira ####", () => {
    expect(textoDeNumero(medir, "123456", 50)).toBe("#####");
    expect(textoDeNumero(medir, "123456", 3)).toBe("#");
  });
});
