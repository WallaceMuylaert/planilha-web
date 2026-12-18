import { describe, expect, it } from "vitest";
import { escreverXlsx } from "../src/escrever";
import { htmlDeImpressao } from "../src/impressao";
import { PAPEIS, papelDoCodigo } from "../src/papel";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

describe("papel e margens", () => {
  it("códigos do Excel", () => {
    expect(papelDoCodigo(9)).toBe("A4");
    expect(papelDoCodigo(1)).toBe("Carta");
    expect(papelDoCodigo(5)).toBe("Legal");
    expect(papelDoCodigo(8)).toBe("A3");
    expect(papelDoCodigo(11)).toBe("A5");
    expect(papelDoCodigo(77)).toBeUndefined();
  });

  it("a impressão usa o papel escolhido (e A4 sem escolha)", () => {
    const aba = lerXlsx(xlsxDeTeste()).abas[0]!;
    const estilos = lerXlsx(xlsxDeTeste()).estilos;
    expect(htmlDeImpressao(aba, estilos, {})).toContain("size:A4 portrait");
    expect(htmlDeImpressao(aba, estilos, { papel: "Carta", paisagem: true })).toContain("size:letter landscape");
    expect(htmlDeImpressao(aba, estilos, { papel: "A3" })).toContain("size:A3 portrait");
  });

  it("ajustar à largura usa a largura do papel", () => {
    const p = lerXlsx(xlsxDeTeste());
    const aba = p.abas[0]!;
    aba.largurasColunas.set(0, 3000);
    const a4 = htmlDeImpressao(aba, p.estilos, { ajustarLargura: true });
    const a3 = htmlDeImpressao(aba, p.estilos, { ajustarLargura: true, papel: "A3" });
    const escala = (h: string): number => Number(/scale\(([\d.]+)\)|zoom:([\d.]+)/.exec(h)?.slice(1).find(Boolean) ?? 1);
    expect(escala(a3)).toBeGreaterThan(escala(a4));
    void PAPEIS;
  });

  it("grava e lê papel e margens no .xlsx", () => {
    const p = lerXlsx(xlsxDeTeste());
    p.abas[0]!.impressao = { papel: "Legal", margens: { esq: 1, dir: 1, cima: 0.5, baixo: 0.5 } };
    const q = lerXlsx(escreverXlsx(p));
    expect(q.abas[0]!.impressao).toMatchObject({ papel: "Legal", margens: { esq: 1, dir: 1, cima: 0.5, baixo: 0.5 } });
    // só o A4 (padrão) não vira "papel" ao ler
    p.abas[0]!.impressao = { margens: { esq: 1, dir: 1, cima: 1, baixo: 1 } };
    expect(lerXlsx(escreverXlsx(p)).abas[0]!.impressao?.papel).toBeUndefined();
  });
});
