import { describe, expect, it } from "vitest";
import { escreverXlsx, escaparXml } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";
import { Historico, comandoCelulas, inserirLinhas, mudancaEstilo, mudancaTexto } from "../src/edicao";
import { xlsxDeTeste } from "./helpers";
import { chave } from "../src/model";

describe("gravar .xlsx", () => {
  it("abrir -> gravar -> abrir devolve a mesma planilha (valores, estilos, tamanhos, mesclagens, painéis)", () => {
    const a = lerXlsx(xlsxDeTeste());
    const b = lerXlsx(escreverXlsx(a));
    expect(b.abas.map((x) => x.nome)).toEqual(a.abas.map((x) => x.nome));
    const x = a.abas[0]!;
    const y = b.abas[0]!;
    expect([...y.celulas.keys()].sort()).toEqual([...x.celulas.keys()].sort());
    for (const [k, cel] of x.celulas) {
      const d = y.celulas.get(k)!;
      expect(d.valor, k).toEqual(cel.valor);
      expect(d.texto, k).toBe(cel.texto);
      expect(d.erro, k).toBe(cel.erro);
      expect(d.formula, k).toBe(cel.formula);
      expect(b.estilos[d.estilo], k).toEqual(a.estilos[cel.estilo]);
    }
    expect(y.mesclagens).toEqual(x.mesclagens);
    expect([y.congelarLinhas, y.congelarColunas]).toEqual([x.congelarLinhas, x.congelarColunas]);
    expect(y.mostrarGrade).toBe(false);
    expect([...y.largurasColunas]).toEqual([...x.largurasColunas]);
    expect([...y.alturasLinhas]).toEqual([...x.alturasLinhas]);
  });
  it("grava o que foi editado e os estilos novos", () => {
    const p = lerXlsx(xlsxDeTeste());
    const a = p.abas[0]!;
    const h = new Historico();
    h.executar(comandoCelulas("x", [mudancaTexto(p, a, 10, 1, "Olá & <mundo> \"x\""), mudancaTexto(p, a, 11, 1, "12,5"), mudancaTexto(p, a, 12, 1, "verdadeiro"), mudancaTexto(p, a, 13, 1, "=SOMA(B1:B2)")]));
    h.executar(comandoCelulas("x", [mudancaEstilo(p, a, 10, 1, { negrito: true, cor: "#ff0000", fundo: "#ffff00", formato: "0.00", alinhamentoH: "center", quebra: true })]));
    h.executar(inserirLinhas(a, 0, 1));
    const q = lerXlsx(escreverXlsx(p)).abas[0]!;
    const s = lerXlsx(escreverXlsx(p));
    expect(q.celulas.get(chave(11, 1))!.valor).toBe('Olá & <mundo> "x"');
    expect(q.celulas.get(chave(12, 1))!.valor).toBe(12.5);
    expect(q.celulas.get(chave(13, 1))!.valor).toBe(true);
    expect(q.celulas.get(chave(14, 1))!.formula).toBe("SOMA(B1:B2)");
    expect(s.estilos[q.celulas.get(chave(11, 1))!.estilo]).toMatchObject({ negrito: true, cor: "#FF0000", corAutomatica: false, fundo: "#FFFF00", formato: "0.00", alinhamentoH: "center", quebra: true });
    expect(q.mesclagens[0]).toEqual({ l1: 5, c1: 0, l2: 6, c2: 2 });
  });
  it("escapa XML e tira caracteres de controle", () => {
    expect(escaparXml('a&b<c>"d"\u0001')).toBe("a&amp;b&lt;c&gt;&quot;d&quot;");
  });
  it("planilha vazia ainda gera um arquivo que se lê de volta", () => {
    const q = lerXlsx(escreverXlsx({ abas: [{ nome: "A", linhas: 0, colunas: 0, celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(), larguraPadrao: 64, alturaPadrao: 20, mesclagens: [], congelarLinhas: 0, congelarColunas: 0, ocultaLinhas: new Set(), ocultaColunas: new Set(), mostrarGrade: true }], estilos: lerXlsx(xlsxDeTeste()).estilos.slice(0, 1) }));
    expect(q.abas[0]!.nome).toBe("A");
  });
});
