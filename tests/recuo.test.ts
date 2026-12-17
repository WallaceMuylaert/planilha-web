import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { lerCsv } from "../src/csv";
import { estiloDerivado } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { htmlDeImpressao } from "../src/impressao";
import { lerXlsx } from "../src/xlsx";

function montar() {
  const p = lerCsv("a;b;c;d;e\n1;2;3;4;5\n");
  const a = p.abas[0]!;
  const ajustes = [{ recuo: 2, alinhamentoH: "left" as const }, { rotacao: 45 }, { rotacao: -45 }, { rotacao: 90 }, { rotacao: 255 }];
  ajustes.forEach((aj, c) => {
    const cel = a.celulas.get(`0,${c}`)!;
    cel.estilo = estiloDerivado(p, cel.estilo, aj);
  });
  return p;
}

describe("recuo e orientação do texto", () => {
  it("gravam no arquivo e voltam iguais", () => {
    const p = montar();
    const volta = lerXlsx(escreverXlsx(p));
    const est = (c: number) => volta.estilos[volta.abas[0]!.celulas.get(`0,${c}`)!.estilo]!;
    expect(est(0)).toMatchObject({ recuo: 2, alinhamentoH: "left" });
    expect([1, 2, 3, 4].map((c) => est(c).rotacao)).toEqual([45, -45, 90, 255]);
    expect(est(0).rotacao).toBeUndefined();
    expect(est(1).recuo).toBeUndefined();
  });

  it("no XML do Excel: indent, e textRotation de 0 a 180 (abaixo da horizontal soma 90)", () => {
    const z = unzipSync(escreverXlsx(montar()));
    const xml = strFromU8(z["xl/styles.xml"]!);
    expect(xml).toContain('indent="2"');
    expect(xml).toContain('textRotation="45"');
    expect(xml).toContain('textRotation="135"'); // -45°
    expect(xml).toContain('textRotation="255"');
  });

  it("quem não usa continua igual: sem alignment à toa", () => {
    const p = lerCsv("a\n1\n");
    expect(strFromU8(unzipSync(escreverXlsx(p))["xl/styles.xml"]!)).not.toMatch(/indent|textRotation/);
  });

  it("impressão: recuo vira padding; ±90 e empilhado giram só o texto, não a célula", () => {
    const p = montar();
    const html = htmlDeImpressao(p.abas[0]!, p.estilos, {});
    expect(html).toContain("padding-left:21px"); // 2 níveis
    expect(html).toContain("writing-mode:vertical-rl;transform:rotate(180deg)");
    expect(html).toContain("text-orientation:upright");
    expect(html).not.toMatch(/<td[^>]*writing-mode/);
  });
});
