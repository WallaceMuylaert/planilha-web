import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { analisar, paraTexto, recalcular } from "../src/formulas";

function montar() {
  const p = lerCsv("Item,Qtd,Preço\nA,2,10\nB,3,20\nC,4,30\n,,\n");
  const a = p.abas[0]!;
  a.tabelas = [{ nome: "Vendas", intervalo: { l1: 0, c1: 0, l2: 3, c2: 3 }, estilo: null, cabecalho: true, totais: false, linhasZebradas: false, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false }];
  a.celulas.set("0,3", { valor: "Total", texto: "Total", estilo: 0 });
  const por = (k: string, f: string) => a.celulas.set(k, { valor: null, texto: "", estilo: 0, formula: f });
  por("1,3", "Vendas[[#This Row],[Qtd]]*Vendas[[#This Row],[Preço]]");
  por("2,3", "[@Qtd]*[@Preço]");
  por("3,3", "Vendas[@[Qtd]]+1");
  por("5,0", "SUM(Vendas[Qtd])");
  por("5,1", "SUM(Vendas[[#All],[Preço]])");
  por("5,2", "ROWS(Vendas)");
  por("6,0", "COUNTA(Vendas[#Headers])");
  por("6,1", "SUM(Vendas[[Qtd]:[Preço]])");
  por("6,2", "Vendas[Inexistente]");
  por("7,0", "SUM(Tab[Qtd])");
  a.linhas = 8; a.colunas = 4;
  return p;
}

describe("referências estruturadas de tabela", () => {
  it("calcula coluna, esta linha, cabeçalhos e várias colunas", () => {
    const p = montar();
    recalcular(p);
    const v = (k: string) => p.abas[0]!.celulas.get(k)!.valor;
    expect([v("1,3"), v("2,3"), v("3,3")]).toEqual([20, 60, 5]);
    expect(v("5,0")).toBe(9);
    expect(v("5,1")).toBe(60); // texto do cabeçalho não entra na soma
    expect(v("6,0")).toBe(4);
    expect(v("6,1")).toBe(69);
    expect(v("6,2")).toBe("#REF!");
    expect(v("7,0")).toBe("#REF!"); // tabela que não existe
  });
  it("acompanha a tabela quando ela cresce ou a coluna muda de nome", () => {
    const p = montar();
    const a = p.abas[0]!;
    a.tabelas![0]!.intervalo.l2 = 4;
    a.celulas.set("4,1", { valor: 5, texto: "5", estilo: 0 });
    recalcular(p);
    expect(a.celulas.get("5,0")!.valor).toBe(14);
  });
  it("escreve de volta no formato do arquivo", () => {
    expect(paraTexto(analisar("Vendas[[#This Row],[Qtd]]"))).toBe("Vendas[[#This Row],[Qtd]]");
    expect(paraTexto(analisar("SUM(Vendas[Qtd])"))).toBe("SUM(Vendas[Qtd])");
    expect(paraTexto(analisar("Vendas[@Qtd]"))).toBe("Vendas[[#This Row],[Qtd]]");
    expect(paraTexto(analisar("Vendas[#All]"))).toBe("Vendas[#All]");
    expect(paraTexto(analisar("Vendas[[Qtd]:[Preço]]"))).toBe("Vendas[[Qtd]:[Preço]]");
  });
  it("tabela com nome parecido com célula (Tab1) não confunde", () => {
    expect(paraTexto(analisar("SUM(Tab1[x])"))).toBe("SUM(Tab1[x])");
  });
});
