import { describe, expect, it } from "vitest";
import { chave } from "../src/model";
import { indiceParaColuna, lerReferencia, lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

describe("lerXlsx", () => {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;

  it("lê só as abas visíveis", () => {
    expect(p.abas.map((a) => a.nome)).toEqual(["Vendas"]);
  });
  it("lê textos (inclusive em trechos) e formata números e datas", () => {
    expect(aba.celulas.get(chave(0, 0))?.texto).toBe("Região");
    expect(aba.celulas.get(chave(2, 0))?.texto).toBe("Total geral");
    expect(aba.celulas.get(chave(0, 1))?.texto).toBe("01/01/2024");
    expect(aba.celulas.get(chave(0, 3))?.texto).toBe("R$ 1.234,50");
    expect(aba.celulas.get(chave(2, 1))?.texto).toBe("25%");
    expect(aba.celulas.get(chave(2, 2))?.texto).toBe("ok");
    expect(aba.celulas.get(chave(2, 3))?.erro).toBe(true);
  });
  it("resolve estilo: fonte, cor, fundo, borda, alinhamento", () => {
    const e = p.estilos[aba.celulas.get(chave(0, 3))!.estilo]!;
    expect(e).toMatchObject({ negrito: true, tamanho: 14, fonte: "Arial", cor: "#FF0000", fundo: "#00FF00", alinhamentoH: "center", quebra: true, corAutomatica: false });
    expect(p.estilos[0]!.corAutomatica).toBe(true);
    expect(p.estilos[4]!.corAutomatica).toBe(true); // fonte "Texto 1" do tema conta como automática
    expect(p.estilos[2]!.corAutomatica).toBe(false);
    expect(e.bordas.baixo?.estilo).toBe("thin");
  });
  it("lê larguras, alturas, mesclagens, congelamento e grade", () => {
    expect(aba.largurasColunas.get(0)).toBe(140);
    expect(aba.largurasColunas.get(1)).toBe(140);
    expect(aba.alturasLinhas.get(0)).toBe(40);
    expect(aba.mesclagens).toEqual([{ l1: 4, c1: 0, l2: 5, c2: 2 }]);
    expect([aba.congelarLinhas, aba.congelarColunas]).toEqual([1, 1]);
    expect(aba.mostrarGrade).toBe(false);
  });
  it("converte referências", () => {
    expect(lerReferencia("AB12")).toEqual({ l: 11, c: 27 });
    expect(indiceParaColuna(27)).toBe("AB");
    expect(indiceParaColuna(0)).toBe("A");
  });
  it("recusa arquivo que não é xlsx", () => {
    expect(() => lerXlsx(new Uint8Array([1, 2, 3]))).toThrow();
  });
});
