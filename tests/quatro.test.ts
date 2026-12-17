import { describe, expect, it } from "vitest";
import { abaVazia, comandoExcluirAba, comandoNovaAba, comandoRenomearAba, erroDoNome, nomeLivre } from "../src/abas";
import { areaDaAlca, mudancasAutoPreencher } from "../src/autopreencher";
import { Historico, comandoCelulas, excluirColunas, inserirLinhas, mudancaTexto, mudancasPreencher } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { aplicarFiltro, valoresDaColuna } from "../src/filtro";
import { recalcular } from "../src/formulas";
import { localizar, mudancasSubstituir } from "../src/localizar";
import { chave, type Aba, type Intervalo, type Planilha } from "../src/model";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function nova(linhas: string[][]): { p: Planilha; aba: Aba } {
  const p = lerXlsx(xlsxDeTeste());
  const aba = abaVazia("Dados");
  p.abas = [aba];
  linhas.forEach((l, i) => l.forEach((t, j) => comandoCelulas("x", [mudancaTexto(p, aba, i, j, t)]).fazer()));
  recalcular(p);
  return { p, aba };
}
const texto = (aba: Aba, l: number, c: number): string => aba.celulas.get(chave(l, c))?.texto ?? "";
const formula = (aba: Aba, l: number, c: number): string | undefined => aba.celulas.get(chave(l, c))?.formula;

describe("abas", () => {
  it("valida o nome como o Excel", () => {
    const { p } = nova([["1"]]);
    expect(erroDoNome(p, "")).toBeTruthy();
    expect(erroDoNome(p, "a/b")).toBeTruthy();
    expect(erroDoNome(p, "x".repeat(32))).toBeTruthy();
    expect(erroDoNome(p, "dados")).toBeTruthy();
    expect(erroDoNome(p, "dados", p.abas[0])).toBeNull();
    expect(nomeLivre(p)).toBe("Planilha2");
  });

  it("renomear e excluir ajustam as fórmulas das outras abas, e desfazem", () => {
    const { p, aba } = nova([["5"]]);
    const h = new Historico();
    const outra = abaVazia("Resumo");
    h.executar(comandoNovaAba(p, 1, outra));
    h.executar(comandoCelulas("x", [mudancaTexto(p, outra, 0, 0, "=Dados!A1*2")]));
    h.executar(comandoRenomearAba(p, aba, "Vendas 2026"));
    expect(formula(outra, 0, 0)).toBe("'Vendas 2026'!A1*2");
    h.desfazer();
    expect(formula(outra, 0, 0)).toBe("Dados!A1*2");
    h.refazer();
    h.executar(comandoExcluirAba(p, aba));
    expect(p.abas.map((a) => a.nome)).toEqual(["Resumo"]);
    recalcular(p);
    expect(texto(outra, 0, 0)).toBe("#REF!");
    h.desfazer();
    recalcular(p);
    expect(p.abas.map((a) => a.nome)).toEqual(["Vendas 2026", "Resumo"]);
    expect(texto(outra, 0, 0)).toBe("10");
    expect(lerXlsx(escreverXlsx(p)).abas.map((a) => a.nome)).toEqual(["Vendas 2026", "Resumo"]);
  });
});

describe("localizar e substituir", () => {
  it("acha por valor e por fórmula, sem diferenciar maiúsculas", () => {
    const { aba } = nova([["Ana", "banana"], ["=A1", "10"]]);
    expect(localizar(aba, "ana")).toEqual([{ l: 0, c: 0 }, { l: 0, c: 1 }, { l: 1, c: 0 }]);
    expect(localizar(aba, "ana", { celulaInteira: true })).toEqual([{ l: 0, c: 0 }, { l: 1, c: 0 }]);
    expect(localizar(aba, "ana", { maiusculas: true })).toEqual([{ l: 0, c: 1 }]);
    expect(localizar(aba, "a1")).toEqual([{ l: 1, c: 0 }]);
    expect(localizar(aba, "")).toEqual([]);
  });
  it("substitui no que foi digitado, sem interpretar o termo como expressão regular", () => {
    const { p, aba } = nova([["a.b", "axb", "=1+1"]]);
    const troca = mudancasSubstituir(p, aba, localizar(aba, "a.b"), "a.b", "$& ok");
    expect(troca).toHaveLength(1);
    comandoCelulas("x", troca).fazer();
    expect(texto(aba, 0, 0)).toBe("$& ok");
    comandoCelulas("x", mudancasSubstituir(p, aba, [{ l: 0, c: 2 }], "+1", "+4")).fazer();
    recalcular(p);
    expect(texto(aba, 0, 2)).toBe("5");
  });
});

describe("filtro", () => {
  const dados = [["Nome", "UF"], ["Ana", "RJ"], ["Bia", "SP"], ["Caio", "RJ"], ["Duda", ""]];
  it("lista os valores, esconde as linhas e sobrevive à gravação", () => {
    const { p, aba } = nova(dados);
    aba.filtro = { intervalo: { l1: 0, c1: 0, l2: 4, c2: 1 }, colunas: new Map() };
    expect(valoresDaColuna(aba, aba.filtro, 1)).toEqual(["RJ", "SP", ""]);
    aba.filtro.colunas.set(1, new Set(["RJ", ""]));
    aplicarFiltro(aba, aba.filtro);
    expect([...aba.ocultaLinhas]).toEqual([2]);
    // as opções de outra coluna consideram o filtro já aplicado
    expect(valoresDaColuna(aba, aba.filtro, 0)).toEqual(["Ana", "Caio", "Duda"]);
    const volta = lerXlsx(escreverXlsx(p)).abas[0]!;
    expect(volta.filtro!.intervalo).toEqual(aba.filtro.intervalo);
    expect([...volta.filtro!.colunas.get(1)!].sort()).toEqual(["", "RJ"]);
    expect([...volta.ocultaLinhas]).toEqual([2]);
  });
  it("acompanha inserir linha e excluir coluna, com desfazer", () => {
    const { p, aba } = nova(dados);
    aba.filtro = { intervalo: { l1: 0, c1: 0, l2: 4, c2: 1 }, colunas: new Map([[1, new Set(["RJ"])]]) };
    const h = new Historico();
    h.executar(inserirLinhas(aba, 2, 1, p));
    expect(aba.filtro!.intervalo.l2).toBe(5);
    h.executar(excluirColunas(aba, 0, 1, p));
    expect([...aba.filtro!.colunas.keys()]).toEqual([0]);
    h.desfazer();
    h.desfazer();
    expect(aba.filtro!.intervalo).toEqual({ l1: 0, c1: 0, l2: 4, c2: 1 });
    expect([...aba.filtro!.colunas.keys()]).toEqual([1]);
  });
});

describe("alça de preenchimento", () => {
  const encher = (origem: string[][], ate: [number, number]) => {
    const { p, aba } = nova(origem);
    const i: Intervalo = { l1: 0, c1: 0, l2: origem.length - 1, c2: origem[0]!.length - 1 };
    comandoCelulas("x", mudancasAutoPreencher(p, aba, i, areaDaAlca(i, ...ate)!)).fazer();
    recalcular(p);
    return { aba, coluna: (c = 0, n = ate[0] + 1) => Array.from({ length: n }, (_, l) => texto(aba, l, c)) };
  };
  it("continua números, repete um só e anda datas", () => {
    expect(encher([["2"], ["4"]], [4, 0]).coluna()).toEqual(["2", "4", "6", "8", "10"]);
    expect(encher([["7"]], [2, 0]).coluna()).toEqual(["7", "7", "7"]);
    expect(encher([["30/01/2026"]], [2, 0]).coluna()).toEqual(["30/01/2026", "31/01/2026", "01/02/2026"]);
  });
  it("continua texto com número, dias e meses; texto comum se repete", () => {
    expect(encher([["Item 1"]], [2, 0]).coluna()).toEqual(["Item 1", "Item 2", "Item 3"]);
    expect(encher([["Sexta-feira"]], [2, 0]).coluna()).toEqual(["Sexta-feira", "Sábado", "Domingo"]);
    expect(encher([["nov"]], [3, 0]).coluna()).toEqual(["nov", "dez", "jan", "fev"]);
    expect(encher([["sim"], ["não"]], [3, 0]).coluna()).toEqual(["sim", "não", "sim", "não"]);
  });
  it("ajusta as fórmulas, para baixo e para o lado", () => {
    const { aba } = encher([["1", "=A1*10"]], [2, 1]);
    expect(formula(aba, 2, 1)).toBe("A3*10");
    const lado = nova([["1", "2"], ["=A1+$B$1"]]);
    comandoCelulas("x", mudancasAutoPreencher(lado.p, lado.aba, { l1: 1, c1: 0, l2: 1, c2: 0 }, { sentido: "direita", area: { l1: 1, c1: 1, l2: 1, c2: 1 } })).fazer();
    expect(formula(lado.aba, 1, 1)).toBe("B1+$B$1");
  });
  it("para cima continua a série ao contrário", () => {
    const { p, aba } = nova([[""], [""], ["5"], ["6"]]);
    const i = { l1: 2, c1: 0, l2: 3, c2: 0 };
    comandoCelulas("x", mudancasAutoPreencher(p, aba, i, areaDaAlca(i, 0, 0)!)).fazer();
    expect([texto(aba, 0, 0), texto(aba, 1, 0)]).toEqual(["3", "4"]);
  });
  it("Ctrl+D também ajusta a fórmula", () => {
    const { p, aba } = nova([["1", "=A1+1"], ["2"]]);
    comandoCelulas("x", mudancasPreencher(aba, { l1: 0, c1: 1, l2: 1, c2: 1 }, "baixo")).fazer();
    recalcular(p);
    expect(formula(aba, 1, 1)).toBe("A2+1");
    expect(texto(aba, 1, 1)).toBe("3");
  });
});
