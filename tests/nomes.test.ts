import { describe, expect, it } from "vitest";
import { comandoRenomearAba } from "../src/abas";
import { Historico, comandoCelulas, inserirLinhas, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { acharNome, comandoDefinirNome, comandoExcluirNome, destinoDoNome, erroDoNomeDefinido, refDoIntervalo } from "../src/nomes";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function montar() {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;
  aba.celulas.clear();
  const poe = (l: number, c: number, t: string) => comandoCelulas("x", [mudancaTexto(p, aba, l, c, t)]).fazer();
  for (let i = 0; i < 3; i++) poe(i, 0, String(10 * (i + 1)));
  const ref = (l1: number, l2: number) => refDoIntervalo(aba, { l1, c1: 0, l2, c2: 0 });
  const valor = (l: number, c: number) => aba.celulas.get(`${l},${c}`)?.valor;
  return { p, aba, poe, ref, valor };
}

describe("nomes definidos: fórmulas", () => {
  it("um nome de intervalo funciona em SOMA, MÉDIA e PROCV; um nome de constante também", () => {
    const { p, aba, poe, ref, valor } = montar();
    comandoDefinirNome(p, "Vendas", ref(0, 2)).fazer();
    comandoDefinirNome(p, "Taxa", "1.5").fazer();
    poe(0, 2, "=SUM(Vendas)");
    poe(1, 2, "=AVERAGE(Vendas)*Taxa");
    poe(2, 2, "=COUNT(vendas)"); // maiúsculas e minúsculas tanto faz
    poe(3, 2, "=ROWS(Vendas)");
    recalcular(p);
    expect(valor(0, 2)).toBe(60);
    expect(valor(1, 2)).toBe(30);
    expect(valor(2, 2)).toBe(3);
    expect(valor(3, 2)).toBe(3);
    expect(aba.celulas.get("0,2")?.formula).toBe("SUM(Vendas)"); // a fórmula guarda o nome, não o endereço
  });
  it("nome que não existe continua dando #NAME?", () => {
    const { p, poe, valor } = montar();
    poe(0, 2, "=Fantasma+1");
    recalcular(p);
    expect(valor(0, 2)).toBe("#NAME?");
  });
  it("o nome da aba vale só nela e vence o global; trocar o nome muda o resultado", () => {
    const { p, aba, poe, valor } = montar();
    comandoDefinirNome(p, "X", "100").fazer();
    comandoDefinirNome(p, "X", "5", aba).fazer();
    poe(0, 2, "=X*2");
    recalcular(p);
    expect(valor(0, 2)).toBe(10);
    comandoDefinirNome(p, "X", "7", aba).fazer();
    recalcular(p);
    expect(valor(0, 2)).toBe(14);
  });
  it("nome que cita a si mesmo não trava", () => {
    const { p, poe, valor } = montar();
    comandoDefinirNome(p, "Volta", "Volta+1").fazer();
    poe(0, 2, "=Volta");
    recalcular(p);
    expect(typeof valor(0, 2)).toBe("string");
  });
  it("editar uma célula do intervalo recalcula quem usa o nome", () => {
    const { p, aba, poe, ref, valor } = montar();
    comandoDefinirNome(p, "Vendas", ref(0, 2)).fazer();
    poe(0, 2, "=SUM(Vendas)");
    recalcular(p);
    const m = mudancaTexto(p, aba, 0, 0, "1000");
    comandoCelulas("x", [m]).fazer();
    recalcular(p, { mudadas: [{ aba, chaves: [m.chave] }] });
    expect(valor(0, 2)).toBe(1050);
  });
});

describe("nomes definidos: regras, destino e comandos", () => {
  it("validação do nome", () => {
    expect(erroDoNomeDefinido("Vendas_2026")).toBeNull();
    expect(erroDoNomeDefinido("Taxa.Selic")).toBeNull();
    expect(erroDoNomeDefinido("")).not.toBeNull();
    expect(erroDoNomeDefinido("A1")).not.toBeNull();
    expect(erroDoNomeDefinido("R1C1")).not.toBeNull();
    expect(erroDoNomeDefinido("C")).not.toBeNull();
    expect(erroDoNomeDefinido("1abc")).not.toBeNull();
    expect(erroDoNomeDefinido("com espaço")).not.toBeNull();
    expect(erroDoNomeDefinido("Verdadeiro")).not.toBeNull();
  });
  it("destino: célula e intervalo de uma aba; constante não tem destino", () => {
    const { p, aba, ref } = montar();
    comandoDefinirNome(p, "Vendas", ref(0, 2)).fazer();
    comandoDefinirNome(p, "Taxa", "1.5").fazer();
    expect(destinoDoNome(p, "vendas", aba)).toEqual({ aba: 0, intervalo: { l1: 0, c1: 0, l2: 2, c2: 0 } });
    expect(destinoDoNome(p, "Taxa", aba)).toBeNull();
    expect(destinoDoNome(p, "Nada", aba)).toBeNull();
  });
  it("definir, trocar, excluir e desfazer", () => {
    const { p, ref } = montar();
    const h = new Historico();
    h.executar(comandoDefinirNome(p, "N", ref(0, 0)));
    h.executar(comandoDefinirNome(p, "n", ref(1, 1)));
    expect(p.nomes).toHaveLength(1);
    expect(p.nomes![0]!.ref).toContain("$2");
    h.executar(comandoExcluirNome(p, "N")!);
    expect(p.nomes).toBeUndefined();
    h.desfazer();
    expect(acharNome(p, "N")).not.toBeNull();
    h.desfazer();
    h.desfazer();
    expect(p.nomes).toBeUndefined();
    expect(comandoExcluirNome(p, "Nada")).toBeNull();
  });
});

describe("nomes definidos: acompanham a planilha", () => {
  it("inserir linha desloca o nome; desfazer devolve", () => {
    const { p, aba, ref } = montar();
    const h = new Historico();
    comandoDefinirNome(p, "Vendas", ref(1, 2)).fazer();
    h.executar(inserirLinhas(aba, 0, 1, p));
    expect(p.nomes![0]!.ref).toBe(`${aba.nome}!$A$3:$A$4`);
    h.desfazer();
    expect(p.nomes![0]!.ref).toBe(`'${aba.nome}'!$A$2:$A$3`);
  });
  it("renomear a aba troca o nome dentro do nome definido", () => {
    const { p, aba, ref } = montar();
    comandoDefinirNome(p, "Vendas", ref(0, 2)).fazer();
    const h = new Historico();
    h.executar(comandoRenomearAba(p, aba, "Novo"));
    expect(p.nomes![0]!.ref).toContain("Novo");
    h.desfazer();
    expect(p.nomes![0]!.ref).toContain(aba.nome);
  });
  it("gravar e reler no .xlsx preserva nomes globais e de aba", () => {
    const { p, aba, ref } = montar();
    comandoDefinirNome(p, "Vendas", ref(0, 2)).fazer();
    comandoDefinirNome(p, "Local", "42", aba).fazer();
    const lido = lerXlsx(escreverXlsx(p));
    expect(lido.nomes).toEqual(p.nomes);
    expect(lido.abas[0]!.nomes).toEqual([{ nome: "Local", ref: "42" }]);
  });
});

describe("renomear nome", () => {
  it("troca nas fórmulas, em outros nomes, valida e desfaz", async () => {
    const { comandoRenomearNome, erroDeRenomear } = await import("../src/nomes");
    const { p, aba, poe, ref, valor } = montar();
    comandoDefinirNome(p, "Vendas", ref(0, 2)).fazer();
    comandoDefinirNome(p, "Dobro", "SUM(Vendas)*2").fazer();
    poe(0, 2, "=SUM(Vendas)");
    poe(1, 2, '=IF(1,"Vendas",Dobro)');
    recalcular(p);
    expect(erroDeRenomear(p, "Vendas", "Dobro")).toMatch(/igual/);
    expect(erroDeRenomear(p, "Vendas", "A1")).toBeTruthy();
    expect(erroDeRenomear(p, "Nada", "Novo")).toBeTruthy();
    const cmd = comandoRenomearNome(p, "Vendas", "Receita");
    cmd.fazer();
    recalcular(p);
    expect(aba.celulas.get("0,2")?.formula).toMatch(/Receita/);
    expect(aba.celulas.get("1,2")?.formula).toContain('"Vendas"'); // texto não muda
    expect(p.nomes!.map((n) => n.nome)).toEqual(["Receita", "Dobro"]);
    expect(p.nomes![1]!.ref).toContain("Receita");
    expect(valor(0, 2)).toBe(60);
    cmd.desfazer();
    recalcular(p);
    expect(aba.celulas.get("0,2")?.formula).toMatch(/Vendas/);
    expect(p.nomes!.map((n) => n.nome)).toEqual(["Vendas", "Dobro"]);
  });
});
