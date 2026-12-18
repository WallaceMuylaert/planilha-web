// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { comandoDuplicarAba, nomeDaCopia } from "../src/abas";
import { Historico, comandoCelulas, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

const fixture = (n: string) => lerXlsx(new Uint8Array(readFileSync(new URL(`./fixtures/${n}`, import.meta.url))));

describe("duplicar aba", () => {
  it("nome da cópia: (2), (3) e dentro de 31 caracteres", () => {
    const p = lerXlsx(xlsxDeTeste());
    const nome = p.abas[0]!.nome;
    expect(nomeDaCopia(p, nome)).toBe(`${nome} (2)`);
    p.abas.push({ ...p.abas[0]!, nome: `${nome} (2)` });
    expect(nomeDaCopia(p, nome)).toBe(`${nome} (3)`);
    expect(nomeDaCopia(p, `${nome} (2)`)).toBe(`${nome} (3)`);
    const longo = "x".repeat(31);
    expect(nomeDaCopia(p, longo)).toHaveLength(31);
    expect(nomeDaCopia(p, longo).endsWith(" (2)")).toBe(true);
  });

  it("copia células, estilos e fórmulas, fica depois da original, e editar a cópia não mexe na original", () => {
    const p = lerXlsx(xlsxDeTeste());
    const orig = p.abas[0]!;
    comandoCelulas("x", [mudancaTexto(p, orig, 0, 0, "5"), mudancaTexto(p, orig, 0, 1, "=A1*2")]).fazer();
    recalcular(p);
    const n = p.abas.length;
    const h = new Historico();
    h.executar(comandoDuplicarAba(p, orig));
    const copia = p.abas[1]!;
    expect(copia.nome).toBe(`${orig.nome} (2)`);
    expect(copia.celulas.get("0,1")?.formula).toBe("A1*2");
    comandoCelulas("x", [mudancaTexto(p, copia, 0, 0, "100")]).fazer();
    recalcular(p);
    expect(copia.celulas.get("0,1")?.valor).toBe(200); // a fórmula da cópia olha a própria cópia
    expect(orig.celulas.get("0,0")?.valor).toBe(5);
    expect(orig.celulas.get("0,1")?.valor).toBe(10);
    h.desfazer();
    expect(p.abas).toHaveLength(n);
    h.refazer();
    expect(p.abas).toHaveLength(n + 1);
  });

  it("aba oculta é copiada visível", () => {
    const p = lerXlsx(xlsxDeTeste());
    p.abas[0]!.oculta = "hidden";
    comandoDuplicarAba(p, p.abas[0]!).fazer();
    expect(p.abas[1]!.oculta).toBeUndefined();
  });

  it("gráficos da cópia apontam para a cópia e a gravação continua válida", () => {
    const p = fixture("graficos.xlsx");
    const orig = p.abas.find((a) => (a.graficos ?? []).length)!;
    const antes = JSON.stringify(orig.graficos!.map((g) => g.series));
    comandoDuplicarAba(p, orig).fazer();
    const copia = p.abas[p.abas.indexOf(orig) + 1]!;
    expect(copia.graficos!.length).toBe(orig.graficos!.length);
    expect(JSON.stringify(orig.graficos!.map((g) => g.series))).toBe(antes);
    expect(JSON.stringify(copia.graficos!.map((g) => g.series))).toContain(copia.nome);
    const lido = lerXlsx(escreverXlsx(p));
    expect(lido.abas).toHaveLength(p.abas.length);
    expect(lido.abas.some((a) => a.nome === copia.nome && (a.graficos ?? []).length > 0)).toBe(true);
  });

  it("tabelas da cópia ganham nome novo e as referências estruturadas da cópia acompanham", () => {
    const p = fixture("tabelas.xlsx");
    const orig = p.abas.find((a) => (a.tabelas ?? []).length)!;
    const nomeOrig = orig.tabelas![0]!.nome;
    comandoDuplicarAba(p, orig).fazer();
    const copia = p.abas[p.abas.indexOf(orig) + 1]!;
    expect(copia.tabelas![0]!.nome).toBe(`${nomeOrig}_2`);
    expect(orig.tabelas![0]!.nome).toBe(nomeOrig);
    const nomes = p.abas.flatMap((a) => (a.tabelas ?? []).map((t) => t.nome));
    expect(new Set(nomes).size).toBe(nomes.length);
    for (const c of copia.celulas.values()) if (c.formula?.includes("[")) expect(c.formula).not.toMatch(new RegExp(`${nomeOrig}\\[`));
    expect(lerXlsx(escreverXlsx(p)).abas.flatMap((a) => (a.tabelas ?? []).map((t) => t.nome)).sort()).toEqual(nomes.sort());
  });
});
