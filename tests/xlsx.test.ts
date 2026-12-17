import { describe, expect, it } from "vitest";
import { chave } from "../src/model";
import { indiceParaColuna, lerReferencia, lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";
import { strToU8, zipSync } from "fflate";
import { recalcular } from "../src/formulas";

describe("lerXlsx", () => {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;

  it("lê as abas ocultas marcadas como ocultas (para não perdê-las ao salvar)", () => {
    expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Vendas", undefined], ["Oculta", "hidden"]]);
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
  it("célula com fórmula e sem valor guardado não é descartada (arquivo feito por script)", () => {
    const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
    const bytes = zipSync({
      "xl/workbook.xml": strToU8(`<workbook ${ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(`<worksheet ${ns}><sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*3</f></c></row></sheetData></worksheet>`),
    });
    const p = lerXlsx(bytes);
    expect(p.abas[0]!.celulas.get(chave(0, 1))).toMatchObject({ formula: "A1*3", valor: null });
    recalcular(p, { somenteSemValor: true });
    expect(p.abas[0]!.celulas.get(chave(0, 1))).toMatchObject({ valor: 6, texto: "6" });
  });
});
