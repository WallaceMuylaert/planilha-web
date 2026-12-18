import { describe, expect, it } from "vitest";
import { comandoCelulas, mudancaEstilo, mudancaTexto } from "../src/edicao";
import { ESTILOS_PRONTOS, ajusteDoEstiloPronto } from "../src/estilosPadrao";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function aplicar(nome: string, antes?: (p: ReturnType<typeof lerXlsx>) => void) {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;
  aba.celulas.clear();
  comandoCelulas("x", [mudancaTexto(p, aba, 0, 0, "10")]).fazer();
  antes?.(p);
  const a = ajusteDoEstiloPronto(nome)!;
  const c = comandoCelulas("Formatar", [mudancaEstilo(p, aba, 0, 0, a)]);
  c.fazer();
  return { p, aba, estilo: p.estilos[aba.celulas.get("0,0")!.estilo]!, c };
}

describe("estilos de célula prontos", () => {
  it("Bom, Ruim e Neutro trocam cor e fundo", () => {
    expect(aplicar("Bom").estilo).toMatchObject({ cor: "#006100", fundo: "#C6EFCE", corAutomatica: false });
    expect(aplicar("Ruim").estilo).toMatchObject({ cor: "#9C0006", fundo: "#FFC7CE" });
    expect(aplicar("Neutro").estilo).toMatchObject({ cor: "#9C5700", fundo: "#FFEB9C" });
  });

  it("Título 1 tem negrito, tamanho e borda; Total tem borda dupla", () => {
    const t = aplicar("Título 1").estilo;
    expect(t.negrito).toBe(true);
    expect(t.tamanho).toBe(15);
    expect(t.bordas.baixo?.estilo).toBe("thick");
    expect(aplicar("Total").estilo.bordas.baixo?.estilo).toBe("double");
  });

  it("estilos de número só mexem no formato e preservam o resto", () => {
    const r = aplicar("Moeda");
    expect(r.estilo.formato).toBe('"R$" #,##0.00');
    expect(r.estilo.fundo).toBeNull();
  });

  it("Normal limpa o que um estilo pôs; desfazer volta", () => {
    const { p, aba, c } = aplicar("Bom");
    const n = ajusteDoEstiloPronto("Normal")!;
    comandoCelulas("Formatar", [mudancaEstilo(p, aba, 0, 0, n)]).fazer();
    const e = p.estilos[aba.celulas.get("0,0")!.estilo]!;
    expect(e.fundo).toBeNull();
    expect(e.negrito).toBe(false);
    expect(e.corAutomatica).toBe(true);
    expect(Object.keys(e.bordas)).toHaveLength(0);
    c.desfazer();
    expect(p.estilos[aba.celulas.get("0,0")?.estilo ?? 0]?.fundo ?? null).toBeNull();
  });

  it("o estilo vai para o .xlsx e volta", () => {
    const { p } = aplicar("Ruim");
    const q = lerXlsx(escreverXlsx(p));
    const e = q.estilos[q.abas[0]!.celulas.get("0,0")!.estilo]!;
    expect(e.fundo?.toUpperCase()).toBe("#FFC7CE");
    expect(e.cor.toUpperCase()).toBe("#9C0006");
  });

  it("nomes são únicos", () => {
    expect(new Set(ESTILOS_PRONTOS.map((e) => e.nome)).size).toBe(ESTILOS_PRONTOS.length);
  });
});
