// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { abasVisiveis, comandoOcultarAba } from "../src/abas";
import { recalcular } from "../src/formulas";

const ler = () => lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/ocultas.xlsx", import.meta.url))));

describe("abas ocultas", () => {
  it("são lidas (antes eram descartadas) e as fórmulas que as usam funcionam", () => {
    const p = ler();
    expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Resumo", undefined], ["Base", "hidden"], ["Config", "veryHidden"]]);
    recalcular(p);
    expect(p.abas[0]!.celulas.get("0,0")?.valor).toBe(42);
    expect(abasVisiveis(p).map((a) => a.nome)).toEqual(["Resumo"]);
  });

  it("continuam no arquivo salvo, ainda ocultas (regressão: salvar apagava os dados delas)", () => {
    const volta = lerXlsx(escreverXlsx(ler()));
    expect(volta.abas.map((a) => [a.nome, a.oculta])).toEqual([["Resumo", undefined], ["Base", "hidden"], ["Config", "veryHidden"]]);
    expect(volta.abas[2]!.celulas.get("0,0")?.texto).toBe("segredo");
  });

  it("ocultar e reexibir, sem deixar ocultar a última visível", () => {
    const p = ler();
    expect(comandoOcultarAba(p, p.abas[0]!, true)).toBeNull();
    const c = comandoOcultarAba(p, p.abas[1]!, false)!;
    c.fazer();
    expect(abasVisiveis(p)).toHaveLength(2);
    const d = comandoOcultarAba(p, p.abas[0]!, true)!;
    d.fazer();
    expect(abasVisiveis(p).map((a) => a.nome)).toEqual(["Base"]);
    d.desfazer();
    c.desfazer();
    expect(p.abas[1]!.oculta).toBe("hidden");
  });
});
