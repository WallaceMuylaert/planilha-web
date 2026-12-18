import { describe, expect, it } from "vitest";
import { conteudoCss, cssDaFaixa, dividirCabecalho, juntarCabecalho, pedacosDoCabecalho } from "../src/cabecalho";
import { escreverXlsx } from "../src/escrever";
import { htmlDeImpressao } from "../src/impressao";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

const ctx = { arquivo: "vendas.xlsx", aba: "Dados", agora: new Date(2026, 11, 18, 9, 5) };

describe("cabeçalho e rodapé: texto do Excel", () => {
  it("divide em esquerda, centro e direita; o que vem antes de qualquer código é o centro", () => {
    expect(dividirCabecalho("&LRelatório&CPágina &P&R&D")).toEqual({ esq: "Relatório", cen: "Página &P", dir: "&D" });
    expect(dividirCabecalho("Só centro")).toEqual({ esq: "", cen: "Só centro", dir: "" });
    expect(dividirCabecalho("")).toEqual({ esq: "", cen: "", dir: "" });
  });
  it("junta de volta sem partes vazias, e o ciclo não perde nada", () => {
    expect(juntarCabecalho({ esq: "A", cen: "", dir: "&P" })).toBe("&LA&R&P");
    for (const t of ["&LA&CB&RC", '&L&"Arial,Bold"&12Título&R&D', "&CR&&D &A"]) expect(juntarCabecalho(dividirCabecalho(t))).toBe(t);
  });
  it("códigos de página, data, aba e arquivo; && vira &; formatação some", () => {
    expect(pedacosDoCabecalho("Página &P de &N")).toEqual(["Página ", { codigo: "P" }, " de ", { codigo: "N" }]);
    expect(pedacosDoCabecalho("R&&D &A &F")).toEqual(["R&D ", { codigo: "A" }, " ", { codigo: "F" }]);
    expect(pedacosDoCabecalho('&"Arial,Bold"&14&KFF0000Grande&B&I')).toEqual(["Grande"]);
  });
  it("conteúdo CSS: textos entre aspas, contadores de página, aspas e quebra de linha escapadas", () => {
    expect(conteudoCss("Pág. &P/&N", ctx)).toBe('"Pág. " counter(page) "/" counter(pages)');
    expect(conteudoCss('Diz "oi"\\', ctx)).toBe('"Diz \\"oi\\"\\\\"');
    expect(conteudoCss("&A - &F", ctx)).toBe('"Dados" " - " "vendas.xlsx"');
    expect(conteudoCss("&D", ctx)).toBe('"18/12/2026"');
    expect(conteudoCss("", ctx)).toBeNull();
  });
  it("só as partes preenchidas viram caixas de margem", () => {
    const css = cssDaFaixa("&LRelatório&R&P", "bottom", ctx);
    expect(css).toContain("@bottom-left{content:\"Relatório\"");
    expect(css).toContain("@bottom-right{content:counter(page)");
    expect(css).not.toContain("@bottom-center");
    expect(cssDaFaixa(undefined, "top", ctx)).toBe("");
  });
});

describe("cabeçalho e rodapé: arquivo e impressão", () => {
  it("vai para o HTML de impressão, dentro do @page, com o nome da aba e do arquivo", () => {
    const p = lerXlsx(xlsxDeTeste());
    const aba = p.abas[0]!;
    const html = htmlDeImpressao(aba, p.estilos, { cabecalho: "&C&A", rodape: "&LArquivo: &F&RPágina &P de &N" }, undefined, [], { arquivo: "x.xlsx", agora: new Date(2026, 0, 2) });
    expect(html).toMatch(/@page\{[^}]*@top-center\{content:"[^"]+"/);
    expect(html).toContain('@bottom-left{content:"Arquivo: " "x.xlsx"');
    expect(html).toContain('@bottom-right{content:"Página " counter(page) " de " counter(pages)');
  });
  it("sem cabeçalho e rodapé o HTML é o mesmo de antes", () => {
    const p = lerXlsx(xlsxDeTeste());
    expect(htmlDeImpressao(p.abas[0]!, p.estilos, {})).not.toContain("@top-");
  });
  it("gravado no .xlsx (oddHeader/oddFooter, com & escapado) e lido de volta", () => {
    const p = lerXlsx(xlsxDeTeste());
    p.abas[0]!.impressao = { cabecalho: "&C&A & Cia", rodape: "&LPágina &P de &N", paisagem: true };
    const bytes = escreverXlsx(p);
    const lido = lerXlsx(bytes);
    expect(lido.abas[0]!.impressao?.cabecalho).toBe("&C&A & Cia");
    expect(lido.abas[0]!.impressao?.rodape).toBe("&LPágina &P de &N");
    expect(lido.abas[0]!.impressao?.paisagem).toBe(true);
  });
  it("só cabeçalho (sem orientação nem margens) também é gravado", () => {
    const p = lerXlsx(xlsxDeTeste());
    p.abas[0]!.impressao = { cabecalho: "&CTítulo" };
    expect(lerXlsx(escreverXlsx(p)).abas[0]!.impressao?.cabecalho).toBe("&CTítulo");
  });
});
