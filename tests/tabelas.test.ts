// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { inserirLinhas, excluirLinhas, inserirColunas } from "../src/edicao";
import { aparenciaDoEstilo, efeitoDaTabela, nomeDeTabelaLivre, nomesDasColunas, tabelaEm } from "../src/tabela";
import { analisar, avaliar } from "../src/formulas";
import { chave } from "../src/model";
import { PT_BR } from "../src/numfmt";

const ler = () => lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/tabelas.xlsx", import.meta.url))));

describe("tabelas (Formatar como tabela)", () => {
  it("lê nome, intervalo, estilo e opções", () => {
    const p = ler();
    const [t] = p.abas[0]!.tabelas!;
    expect(t).toMatchObject({ nome: "Vendas2026", intervalo: { l1: 0, c1: 0, l2: 4, c2: 2 }, estilo: "TableStyleMedium2", cabecalho: true, totais: false, linhasZebradas: true, primeiraColuna: true });
    expect(p.abas[1]!.tabelas![0]).toMatchObject({ nome: "Pequena", estilo: "TableStyleLight9", linhasZebradas: false });
    // o ▼ do cabeçalho vira o filtro da aba, ligado à tabela
    expect(p.abas[0]!.filtro).toMatchObject({ intervalo: { l1: 0, l2: 4 }, tabela: "Vendas2026" });
    expect(tabelaEm(p.abas[0], 3, 1)?.nome).toBe("Vendas2026");
    expect(tabelaEm(p.abas[0], 5, 1)).toBeNull();
  });

  it("pinta cabeçalho, faixas e primeira coluna como o Excel", () => {
    const p = ler();
    const t = p.abas[0]!.tabelas![0]!;
    expect(efeitoDaTabela(t, 0, 1, p.tema)).toMatchObject({ fundo: "#4F81BD", cor: "#FFFFFF", negrito: true }); // cor de destaque 1 do tema do arquivo
    expect(efeitoDaTabela(t, 1, 1, p.tema)?.fundo).toBe("#DCE6F2"); // 1ª linha de dados: faixa clara
    expect(efeitoDaTabela(t, 2, 1, p.tema)?.fundo).toBeUndefined();
    expect(efeitoDaTabela(t, 2, 0, p.tema)?.negrito).toBe(true); // primeira coluna
    expect(efeitoDaTabela(t, 6, 0, p.tema)).toBeNull();
    expect(aparenciaDoEstilo("TableStyleDark3")).not.toBeNull();
    expect(aparenciaDoEstilo("MeuEstilo")).toBeNull();
  });

  it("grava de volta e o arquivo da tabela vem completo", () => {
    const p = ler();
    const bytes = escreverXlsx(p);
    const volta = lerXlsx(bytes);
    expect(volta.abas[0]!.tabelas).toEqual(p.abas[0]!.tabelas);
    expect(volta.abas[1]!.tabelas).toEqual(p.abas[1]!.tabelas);
    const z = unzipSync(bytes);
    const xml = strFromU8(z["xl/tables/table1.xml"]!);
    expect(xml).toContain('<tableColumn id="1" name="Nome"/>');
    expect(xml).toContain('<autoFilter ref="A1:C5">');
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain("/xl/tables/table2.xml");
    // filtro da tabela não é repetido na aba (o Excel recusaria)
    expect(strFromU8(z["xl/worksheets/sheet1.xml"]!)).not.toContain("<autoFilter");
    expect(strFromU8(z["xl/worksheets/sheet1.xml"]!)).toContain('<tablePart r:id="rId1"/>');
  });

  it("nomes de coluna repetidos ou vazios são corrigidos (o Excel exige nomes únicos)", () => {
    const p = ler();
    const a = p.abas[0]!;
    a.celulas.set(chave(0, 1), { ...a.celulas.get(chave(0, 0))! });
    a.celulas.delete(chave(0, 2));
    expect(nomesDasColunas(a, a.tabelas![0]!)).toEqual(["Nome", "Nome2", "Coluna3"]);
    expect(nomeDeTabelaLivre(p)).toBe("Tabela1");
  });

  it("acompanha inserir e excluir linhas e colunas", () => {
    const p = ler();
    const a = p.abas[0]!;
    const ins = inserirLinhas(a, 2, 1, p);
    ins.fazer();
    expect(a.tabelas![0]!.intervalo).toEqual({ l1: 0, c1: 0, l2: 5, c2: 2 });
    ins.desfazer();
    expect(a.tabelas![0]!.intervalo.l2).toBe(4);
    const col = inserirColunas(a, 1, 1, p);
    col.fazer();
    expect(a.tabelas![0]!.intervalo.c2).toBe(3);
    col.desfazer();
    const exc = excluirLinhas(a, 0, 1, p); // sem o cabeçalho a tabela some
    exc.fazer();
    expect(a.tabelas).toEqual([]);
    exc.desfazer();
    expect(a.tabelas).toHaveLength(1);
  });

  it("SUBTOTAL (usado na linha de totais)", () => {
    const p = ler();
    const ctx = { p, aba: 0, regiao: PT_BR, agora: new Date(), valorDe: (ai: number, l: number, c: number) => (p.abas[ai]!.celulas.get(chave(l, c))?.valor ?? null) as never };
    expect(avaliar(analisar("SUBTOTAL(109,C2:C5)"), ctx)).toBe(100);
    expect(avaliar(analisar("SUBTOTAL(1,C2:C5)"), ctx)).toBe(25);
    expect(avaliar(analisar("SUBTOTAL(4,C2:C5)"), ctx)).toBe(40);
    expect(avaliar(analisar("SUBTOTAL(3,A2:A5)"), ctx)).toBe(4);
    expect(avaliar(analisar("ROUND(SUBTOTAL(7,C2:C5),4)"), ctx)).toBe(12.9099);
  });
});
