// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { htmlDeImpressao, intervaloDeImpressao } from "../src/impressao";

const ler = () => lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/impressao.xlsx", import.meta.url))));

describe("impressão", () => {
  it("lê a configuração de página do Excel (orientação, ajuste, margens, área e títulos)", () => {
    const aba = ler().abas[0]!;
    expect(aba.impressao).toMatchObject({
      paisagem: true,
      ajustarLargura: true,
      area: { l1: 0, c1: 0, l2: 19, c2: 1 },
      repetirLinhas: { l1: 0, l2: 0 },
    });
    expect(aba.impressao?.margens?.esq).toBe(0.5);
    expect(ler().abas[1]!.impressao).toEqual({ margens: { esq: 0.75, dir: 0.75, cima: 1, baixo: 1 } }); // só as margens que o openpyxl grava
  });

  it("grava e lê de volta a mesma configuração", () => {
    const volta = lerXlsx(escreverXlsx(ler()));
    expect(volta.abas[0]!.impressao).toEqual(ler().abas[0]!.impressao);
    expect(volta.abas[1]!.impressao).toEqual(ler().abas[1]!.impressao);
  });

  it("sem área definida, imprime só a parte usada", () => {
    const p = ler();
    const aba = p.abas[0]!;
    aba.impressao = undefined;
    expect(intervaloDeImpressao(aba)).toEqual({ l1: 0, c1: 0, l2: 39, c2: 4 });
  });

  it("HTML: área de impressão, linhas repetidas no thead, paisagem e textos escapados", () => {
    const p = ler();
    const aba = p.abas[0]!;
    aba.celulas.get("1,0")!.texto = "<b>x</b>";
    const html = htmlDeImpressao(aba, p.estilos, aba.impressao);
    expect(html).toContain("landscape");
    expect(html).toMatch(/<thead><tr[^>]*><td[^>]*>Mês<\/td>/);
    expect(html).toContain("&lt;b&gt;x&lt;/b&gt;");
    expect(html).not.toContain("<b>x</b>");
    expect(html).toContain(">190<"); // linha 20 (dentro da área)
    expect(html).not.toContain(">200<"); // linha 21 (fora)
    expect(html).not.toContain("Junto"); // coluna D fora da área
  });

  it("HTML: mesclagem vira colspan, linha e coluna ocultas não saem, efeito muda o fundo", () => {
    const p = ler();
    const aba = p.abas[0]!;
    aba.impressao = undefined;
    aba.ocultaLinhas.add(2);
    aba.ocultaColunas.add(2);
    const html = htmlDeImpressao(aba, p.estilos, {}, (l, c) => (l === 1 && c === 1 ? { fundo: "#ff0000" } : null));
    expect(html).toMatch(/colspan="2"[^>]*>Junto/);
    expect(html).not.toContain(">M2<");
    expect(html).toContain("background:#ff0000");
    expect((html.match(/<col /g) ?? []).length).toBe(4); // A, B, D, E (C oculta)
  });

  it("ajustar à largura encolhe a tabela larga", () => {
    const p = ler();
    const aba = p.abas[0]!;
    aba.largurasColunas.set(4, 3000);
    expect(htmlDeImpressao(aba, p.estilos, { ajustarLargura: true })).toMatch(/zoom:0\.\d+/);
    expect(htmlDeImpressao(aba, p.estilos, {})).not.toMatch(/zoom:/);
  });

  it("aba vazia não quebra", () => {
    const p = ler();
    const aba = { ...p.abas[1]!, celulas: new Map() };
    expect(htmlDeImpressao(aba, p.estilos)).toContain("</body>");
  });

  it("gráficos e imagens entram posicionados em relação ao canto da área, e os de fora ficam de fora", () => {
    const p = ler();
    const aba = p.abas[0]!;
    aba.impressao = undefined;
    const base = { dx: 5, dy: 7, largura: 100, altura: 50, src: "data:image/png;base64,AAAA" };
    const html = htmlDeImpressao(aba, p.estilos, { area: { l1: 2, c1: 1, l2: 10, c2: 3 } }, undefined, [
      { l: 3, c: 2, ...base }, // dentro: 1 coluna e 1 linha depois do canto da área
      { l: 30, c: 0, ...base }, // abaixo da área
    ]);
    expect((html.match(/<img /g) ?? []).length).toBe(1);
    const x = aba.larguraPadrao + 5;
    const y = aba.alturaPadrao + 7;
    expect(html).toContain(`left:${x}px;top:${y}px;width:100px;height:50px`);
  });
});
