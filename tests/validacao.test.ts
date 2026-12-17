// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { unzipSync, strFromU8 } from "fflate";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { excluirLinhas, inserirLinhas } from "../src/edicao";
import { comandoRenomearAba } from "../src/abas";
import { itensLiterais, mensagemDeErro, opcoesDaLista, validacaoDaCelula, valorValido } from "../src/validacao";

const ler = () => lerXlsx(readFileSync(new URL("./fixtures/validacao.xlsx", import.meta.url)));

describe("validação de dados", () => {
  it("lê as regras do Excel", () => {
    const p = ler();
    const a = p.abas[0]!;
    expect(a.validacoes).toHaveLength(8);
    const lista = validacaoDaCelula(a, 1, 1)!;
    expect(lista).toMatchObject({ tipo: "list", formula1: '"Sim,Não,Talvez"', permitirVazio: true, mostrarSeta: true, mostrarErro: true });
    expect(validacaoDaCelula(a, 1, 2)).toMatchObject({ formula1: "Listas!$A$1:$A$3", tituloEntrada: "Situação", mensagemEntrada: "Escolha na lista", mostrarEntrada: true });
    expect(validacaoDaCelula(a, 1, 3)).toMatchObject({ tipo: "whole", formula1: "1", formula2: "10", tituloErro: "Nota", mensagemErro: "De 1 a 10" });
    expect(validacaoDaCelula(a, 1, 4)).toMatchObject({ operador: "greaterThan", estiloErro: "warning" });
    expect(validacaoDaCelula(a, 1, 8)).toMatchObject({ mostrarSeta: false });
    expect(validacaoDaCelula(a, 1, 10)?.formula1).toBe('"x,y"'); // sqref com dois pedaços
    expect(validacaoDaCelula(a, 0, 1)).toBeNull();
  });

  it("monta as opções da lista (itens fixos ou células de outra aba)", () => {
    const p = ler();
    const a = p.abas[0]!;
    expect(opcoesDaLista(p, 0, validacaoDaCelula(a, 1, 1)!, 1, 1)).toEqual(["Sim", "Não", "Talvez"]);
    expect(opcoesDaLista(p, 0, validacaoDaCelula(a, 5, 2)!, 5, 2)).toEqual(["Ativo", "Inativo", "Licença"]);
    expect(itensLiterais('"a ""b"",c"')).toEqual(['a "b"', "c"]);
  });

  it("confere o valor digitado", () => {
    const p = ler();
    const a = p.abas[0]!;
    const ok = (l: number, c: number, x: string | number | null) => valorValido(p, 0, validacaoDaCelula(a, l, c)!, l, c, x);
    expect(ok(1, 1, "não")).toBe(true); // sem diferenciar maiúsculas, como o Excel
    expect(ok(1, 1, "Talvez não")).toBe(false);
    expect(ok(1, 2, "Licença")).toBe(true);
    expect(ok(1, 2, "Férias")).toBe(false);
    expect(ok(1, 3, 10)).toBe(true);
    expect(ok(1, 3, 11)).toBe(false);
    expect(ok(1, 3, 2.5)).toBe(false);
    expect(ok(1, 3, "dez")).toBe(false);
    expect(ok(1, 4, 0)).toBe(false);
    expect(ok(1, 4, 0.01)).toBe(true);
    expect(ok(1, 5, 46022)).toBe(false);
    expect(ok(1, 5, 46023)).toBe(true);
    expect(ok(1, 6, "12345")).toBe(true);
    expect(ok(1, 6, "123456")).toBe(false);
    expect(ok(1, 7, 6)).toBe(true); // H2 > D2 (5): a fórmula usa a própria célula
    expect(ok(1, 7, 4)).toBe(false);
    expect(ok(1, 3, null)).toBe(true); // apagar sempre pode
    expect(mensagemDeErro(validacaoDaCelula(a, 1, 3)!)).toBe("De 1 a 10");
    expect(mensagemDeErro(validacaoDaCelula(a, 1, 6)!)).toBe("Esta célula aceita só um texto com o tamanho permitido menor ou igual a 5.");
  });

  it("grava de volta no .xlsx", () => {
    const p = ler();
    const volta = lerXlsx(escreverXlsx(p));
    expect(volta.abas[0]!.validacoes).toEqual(p.abas[0]!.validacoes);
    const xml = strFromU8(unzipSync(escreverXlsx(p))["xl/worksheets/sheet1.xml"]!);
    // ordem exigida pelo Excel: depois da formatação condicional, antes do desenho
    expect(xml).toMatch(/<\/sheetData>.*<dataValidations count="8">/);
  });

  it("acompanha inserir/excluir linhas e renomear a aba da lista", () => {
    const p = ler();
    const a = p.abas[0]!;
    const ins = inserirLinhas(a, 0, 2, p);
    ins.fazer();
    expect(validacaoDaCelula(a, 1, 1)).toBeNull();
    expect(validacaoDaCelula(a, 11, 1)?.tipo).toBe("list");
    ins.desfazer();
    expect(validacaoDaCelula(a, 1, 1)?.tipo).toBe("list");
    const exc = excluirLinhas(a, 1, 9, p);
    exc.fazer();
    expect(a.validacoes?.length).toBe(0);
    exc.desfazer();
    expect(a.validacoes?.length).toBe(8);
    comandoRenomearAba(p, p.abas[1]!, "Tabelas").fazer();
    expect(validacaoDaCelula(a, 1, 2)?.formula1).toBe("Tabelas!$A$1:$A$3");
    expect(opcoesDaLista(p, 0, validacaoDaCelula(a, 1, 2)!, 1, 2)).toHaveLength(3);
  });
});
