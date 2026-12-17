import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { detectarFormato, formatoDeGravacao, lerArquivo } from "../src/arquivo";
import { descobrirSeparador, escreverCsv, inferirTipo, lerCsv } from "../src/csv";
import { formulaDeR1C1 } from "../src/htmlxml";
import { chave, type Aba, type Planilha } from "../src/model";
import { formulaDeOds } from "../src/ods";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";
import { ole, workbookDeTeste } from "./biff";
import { xlsxDeTeste } from "./helpers";

const cel = (a: Aba, l: number, c: number) => a.celulas.get(chave(l, c));
const txt = (a: Aba, l: number, c: number): string => cel(a, l, c)?.texto ?? "";
const est = (p: Planilha, a: Aba, l: number, c: number) => p.estilos[cel(a, l, c)?.estilo ?? 0]!;

describe("CSV", () => {
  // o arquivo do print: ponto e vírgula, vírgula decimal, datas ISO
  const levi = "Nome;Setor;Cargo;Valor (R$);Data;Status\nMaria Souza;Procuradoria Fiscal;Procuradora;12500,00;2026-12-01;Ativo\nJoão Pereira;Procuradoria de Serviços;Procurador;11800,00;2026-11-15;Ativo\n";
  it("abre o CSV que o Levi gerou", () => {
    const p = lerArquivo(strToU8(levi), { nome: "planilha_teste.csv" });
    const a = p.abas[0]!;
    expect(a.nome).toBe("planilha_teste");
    expect([a.linhas, a.colunas]).toEqual([3, 6]);
    expect(cel(a, 1, 3)?.valor).toBe(12500);
    expect(txt(a, 1, 3)).toBe("12500,00");
    expect(txt(a, 1, 4)).toBe("2026-12-01");
    expect(typeof cel(a, 1, 4)?.valor).toBe("number");
    expect(txt(a, 2, 0)).toBe("João Pereira");
    expect(a.largurasColunas.get(1)).toBeGreaterThan(100);
  });
  it("descobre o separador (e respeita a linha sep=)", () => {
    expect(descobrirSeparador("a;b;c\n1;2;3")).toBe(";");
    expect(descobrirSeparador("a,b,c\n1,2,3")).toBe(",");
    expect(descobrirSeparador("a\tb\n1\t2")).toBe("\t");
    expect(descobrirSeparador('nome,obs\n"Silva; Ana","x, y"\n')).toBe(",");
    expect(descobrirSeparador("sep=|\na|b")).toBe("|");
    expect(lerCsv("sep=|\na|b").abas[0]!.linhas).toBe(1);
  });
  it("aspas, quebra de linha dentro do campo e aspas duplicadas", () => {
    const a = lerCsv('a,b\n"linha 1\nlinha 2","diz ""oi"""\r\n').abas[0]!;
    expect(txt(a, 1, 0)).toBe("linha 1\nlinha 2");
    expect(txt(a, 1, 1)).toBe('diz "oi"');
  });
  it("codificação: Windows-1252 e UTF-16", () => {
    const ansi = new Uint8Array([0x41, 0xe7, 0xe3, 0x6f, 0x3b, 0x80]); // "Ação;€"
    expect(txt(lerCsv(ansi).abas[0]!, 0, 0)).toBe("Ação");
    expect(txt(lerCsv(ansi).abas[0]!, 0, 1)).toBe("€");
    const u16 = new Uint8Array([0xff, 0xfe, ...[..."é;1"].flatMap((c) => [c.charCodeAt(0), 0])]);
    expect(txt(lerCsv(u16).abas[0]!, 0, 0)).toBe("é");
  });
  it("tipos: preserva zero à esquerda e números enormes; entende moeda, %, datas e horas", () => {
    expect(inferirTipo("0123", "pt").valor).toBe("0123");
    expect(inferirTipo("0001234-56.2020.8.19.0001", "pt").valor).toBe("0001234-56.2020.8.19.0001");
    expect(inferirTipo("12345678901234567890", "pt").valor).toBe("12345678901234567890");
    expect(inferirTipo("1.234,56", "pt")).toEqual({ valor: 1234.56, formato: "#,##0.00" });
    expect(inferirTipo("1,234.56", "en")).toEqual({ valor: 1234.56, formato: "#,##0.00" });
    expect(inferirTipo("R$ 1.200,00", "pt")).toEqual({ valor: 1200, formato: '"R$" #,##0.00' });
    expect(inferirTipo("12,5%", "pt")).toEqual({ valor: 0.125, formato: "0.0%" });
    expect(inferirTipo("31/12/2026", "pt").formato).toBe("dd/mm/yyyy");
    expect(inferirTipo("08:30", "pt")).toEqual({ valor: 8.5 / 24, formato: "hh:mm" });
    expect(inferirTipo("VERDADEIRO", "pt").valor).toBe(true);
    expect(inferirTipo("=1+1", "pt").valor).toBe("=1+1"); // CSV não executa fórmula
  });
  it("adivinha vírgula ou ponto decimal pelo conteúdo", () => {
    expect(cel(lerCsv("v,x\n1.5,a\n2.25,b").abas[0]!, 1, 0)?.valor).toBe(1.5);
    expect(cel(lerCsv('v,x\n"1,5",a\n"2,25",b').abas[0]!, 1, 0)?.valor).toBe(1.5);
  });
  it("grava CSV com o texto mostrado, aspas onde precisa e BOM", () => {
    const a = lerCsv('Nome;Valor\n"Silva; Ana";12500,00\n').abas[0]!;
    const s = new TextDecoder("utf-8", { ignoreBOM: true }).decode(escreverCsv(a));
    expect(s.charCodeAt(0)).toBe(0xfeff);
    expect(s.slice(1)).toBe('Nome;Valor\r\n"Silva; Ana";12500,00\r\n');
    expect(lerCsv(escreverCsv(a)).abas[0]!.celulas.get("1,0")?.texto).toBe("Silva; Ana");
  });
});

describe("XLS (Excel 97-2003)", () => {
  for (const mini of [false, true]) {
    it(`lê valores, estilos, mesclagem e painéis${mini ? " (arquivo pequeno)" : ""}`, () => {
      const bytes = ole(workbookDeTeste(), mini);
      expect(detectarFormato(bytes, "x.xls")).toBe("xls");
      const p = lerArquivo(bytes, { nome: "dados.xls" });
      // a aba oculta é mantida (antes era descartada e sumia ao salvar)
      expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Dados", undefined], ["Oculta", "hidden"]]);
      const a = p.abas[0]!;
      expect(txt(a, 0, 0)).toBe("Nome");
      expect(txt(a, 1, 0)).toBe("Ação");
      expect(txt(a, 2, 0)).toBe("Procuradoria Geral do Estado — texto que atravessa o CONTINUE");
      expect(cel(a, 0, 1)?.valor).toBe(1234.5);
      expect(cel(a, 1, 1)?.valor).toBe(-42);
      expect(cel(a, 2, 1)?.valor).toBe(12.34);
      expect(txt(a, 3, 0)).toBe("1");
      expect(txt(a, 3, 1)).toBe("100,0%");
      expect(txt(a, 3, 2)).toBe("09/12/2025");
      expect(cel(a, 4, 0)?.valor).toBe(true);
      expect(cel(a, 4, 1)).toMatchObject({ valor: "#DIV/0!", erro: true });
      expect(cel(a, 5, 0)?.valor).toBe(99);
      expect(txt(a, 5, 1)).toBe("resultado");
      expect(txt(a, 6, 0)).toBe("Olá ✓");
      const cab = est(p, a, 0, 0);
      expect(cab).toMatchObject({ negrito: true, italico: true, fonte: "Verdana", cor: "#FF0000", fundo: "#FFFF00", alinhamentoH: "center", quebra: true });
      expect(est(p, a, 7, 0).bordas).toEqual({ esq: { estilo: "thin", cor: "#000000" }, baixo: { estilo: "medium", cor: "#0000FF" } });
      expect(cel(a, 7, 1)).toBeUndefined();
      expect(a.mesclagens).toEqual([{ l1: 8, l2: 8, c1: 0, c2: 2 }]);
      expect([a.congelarLinhas, a.congelarColunas]).toEqual([1, 1]);
      expect(a.largurasColunas.get(0)).toBe(145);
      expect(a.ocultaColunas.has(5)).toBe(true);
      expect(a.alturasLinhas.get(1)).toBe(40);
      expect(a.ocultaLinhas.has(9)).toBe(true);
    });
  }
  it("documento OLE que não é planilha dá aviso claro", () => {
    const bytes = ole(workbookDeTeste());
    // troca o nome do fluxo: vira "outro documento do Office"
    const i = bytes.findIndex((_, k) => bytes[k] === 0x57 && bytes[k + 2] === 0x6f && bytes[k + 4] === 0x72);
    bytes[i] = 0x58;
    expect(() => lerArquivo(bytes)).toThrow(/xls inválido/);
  });
});

describe("ODS", () => {
  const conteudo = `<?xml version="1.0"?><office:document-content xmlns:office="o" xmlns:table="t" xmlns:text="x" xmlns:style="s" xmlns:fo="f" xmlns:number="n">
<office:automatic-styles>
<number:percentage-style style:name="N1"><number:number number:decimal-places="1" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>
<number:currency-style style:name="N2"><number:currency-symbol>R$</number:currency-symbol><number:text> </number:text><number:number number:decimal-places="2" number:grouping="true"/></number:currency-style>
<number:date-style style:name="N3"><number:day number:style="long"/><number:text>/</number:text><number:month number:style="long"/><number:text>/</number:text><number:year number:style="long"/></number:date-style>
<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="3cm"/></style:style>
<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="1cm"/></style:style>
<style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>
<style:style style:name="ce1" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffff00" fo:border="0.06pt solid #000000" fo:wrap-option="wrap"/><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-weight="bold" fo:color="#ff0000" fo:font-size="14pt" style:font-name="Liberation Sans"/></style:style>
<style:style style:name="ce2" style:family="table-cell" style:data-style-name="N1"/>
<style:style style:name="ce3" style:family="table-cell" style:data-style-name="N2"/>
<style:style style:name="ce4" style:family="table-cell" style:data-style-name="N3"/>
</office:automatic-styles>
<office:body><office:spreadsheet>
<table:table table:name="Folha 1"><table:table-column table:style-name="co1"/><table:table-column table:number-columns-repeated="1023"/>
<table:table-row table:style-name="ro1"><table:table-cell table:style-name="ce1" office:value-type="string" table:number-columns-spanned="2"><text:p>Título &amp; <text:span>meio</text:span><text:s text:c="2"/>fim</text:p></table:table-cell><table:covered-table-cell/><table:table-cell table:number-columns-repeated="1022"/></table:table-row>
<table:table-row><table:table-cell office:value-type="float" office:value="10"><text:p>10</text:p></table:table-cell><table:table-cell table:formula="of:=[.A2]*2+SUM([.A2:.A3];1)" office:value-type="float" office:value="21"><text:p>21</text:p></table:table-cell><table:table-cell table:style-name="ce2" office:value-type="percentage" office:value="0.125"/><table:table-cell table:style-name="ce3" office:value-type="currency" office:currency="BRL" office:value="1500"/></table:table-row>
<table:table-row table:number-rows-repeated="2"><table:table-cell office:value-type="boolean" office:boolean-value="true"/><table:table-cell table:style-name="ce4" office:value-type="date" office:date-value="2026-12-17"/><table:table-cell office:value-type="time" office:time-value="PT08H30M00S"/></table:table-row>
<table:table-row table:visibility="collapse"><table:table-cell office:value-type="string"><text:p>linha 1</text:p><text:p>linha 2</text:p><office:annotation><text:p>comentário</text:p></office:annotation></table:table-cell></table:table-row>
<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>
</table:table>
<table:table table:name="Escondida" table:style-name="ta2"><table:table-row><table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row></table:table>
<table:table table:name="Outra"><table:table-row><table:table-cell table:formula="of:=['Folha 1'.A2]" office:value-type="float" office:value="10"/></table:table-row></table:table>
</office:spreadsheet></office:body></office:document-content>`;
  const settings = `<config:config-item-map-entry config:name="Folha 1"><config:config-item config:name="HorizontalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="HorizontalSplitPosition" config:type="int">1</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">1</config:config-item></config:config-item-map-entry>`;
  const ods = zipSync({ mimetype: strToU8("application/vnd.oasis.opendocument.spreadsheet"), "content.xml": strToU8(conteudo), "settings.xml": strToU8(settings) });

  it("lê valores, formatos, estilos, mesclagem, tamanhos e painéis", () => {
    expect(detectarFormato(ods, "x.ods")).toBe("ods");
    const p = lerArquivo(ods);
    expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Folha 1", undefined], ["Escondida", "hidden"], ["Outra", undefined]]);
    const a = p.abas[0]!;
    expect(txt(a, 0, 0)).toBe("Título & meio  fim");
    expect(est(p, a, 0, 0)).toMatchObject({ negrito: true, cor: "#FF0000", fundo: "#FFFF00", tamanho: 14, fonte: "Liberation Sans", alinhamentoH: "center", quebra: true });
    expect(est(p, a, 0, 0).bordas.esq).toEqual({ estilo: "thin", cor: "#000000" });
    expect(a.mesclagens).toEqual([{ l1: 0, c1: 0, l2: 0, c2: 1 }]);
    expect(cel(a, 1, 1)).toMatchObject({ valor: 21, formula: "A2*2+SUM(A2:A3,1)" });
    expect(txt(a, 1, 2)).toBe("12,5%");
    expect(txt(a, 1, 3)).toBe("R$ 1.500,00");
    expect(txt(a, 2, 1)).toBe("17/12/2026");
    expect(txt(a, 3, 1)).toBe("17/12/2026");
    expect(txt(a, 2, 2)).toBe("08:30:00");
    expect(cel(a, 2, 0)?.valor).toBe(true);
    expect(txt(a, 4, 0)).toBe("linha 1\nlinha 2");
    expect(a.ocultaLinhas.has(4)).toBe(true);
    expect(a.linhas).toBe(5);
    expect(a.largurasColunas.get(0)).toBe(113);
    expect(a.alturasLinhas.get(0)).toBe(38);
    expect([a.congelarLinhas, a.congelarColunas]).toEqual([1, 1]);
    expect(cel(p.abas[2]!, 0, 0)?.formula).toBe("'Folha 1'!A2");
  });
  it("converte fórmulas OpenFormula sem mexer em texto entre aspas", () => {
    expect(formulaDeOds('of:=IF([.A1]>0;"a;b";[$Plan2.B1:.C3])')).toBe('IF(A1>0,"a;b",Plan2!B1:C3)');
    expect(formulaDeOds("texto")).toBeNull();
  });
  it("abre e salva como .xlsx", () => {
    const volta = lerXlsx(escreverXlsx(lerArquivo(ods))).abas[0]!;
    expect(cel(volta, 1, 1)?.formula).toBe("A2*2+SUM(A2:A3,1)");
  });
});

describe("HTML e XML 2003", () => {
  it("tabela HTML com cabeçalho, colspan, rowspan e números", () => {
    const html = `<html><body><table><tr><th>Nome</th><th colspan="2">Valores</th></tr><tr><td rowspan="2">Ana</td><td>1.200,50</td><td>x&amp;y<br>z</td></tr><tr><td style="mso-number-format:'\\@'">007</td><td>31/12/2026</td></tr></table></body></html>`;
    const p = lerArquivo(strToU8(html), { nome: "relatorio.xls" });
    const a = p.abas[0]!;
    expect(est(p, a, 0, 0).negrito).toBe(true);
    expect(a.mesclagens).toEqual([{ l1: 0, c1: 1, l2: 0, c2: 2 }, { l1: 1, c1: 0, l2: 2, c2: 0 }]);
    expect(cel(a, 1, 1)?.valor).toBe(1200.5);
    expect(txt(a, 1, 2)).toBe("x&y\nz");
    expect(txt(a, 2, 1)).toBe("007");
    expect(txt(a, 2, 2)).toBe("31/12/2026");
  });
  it("Planilha XML 2003", () => {
    const xml = `<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Styles><Style ss:ID="s1"><Font ss:Bold="1" ss:Color="#FF0000"/><Interior ss:Color="#FFFF00" ss:Pattern="Solid"/></Style><Style ss:ID="s2"><NumberFormat ss:Format="Percent"/></Style><Style ss:ID="s3"><NumberFormat ss:Format="Short Date"/></Style></Styles>
<Worksheet ss:Name="Plan1"><Table><Column ss:Width="90"/><Row><Cell ss:StyleID="s1" ss:MergeAcross="1"><Data ss:Type="String">Título</Data></Cell></Row>
<Row><Cell><Data ss:Type="Number">2</Data></Cell><Cell ss:Formula="=RC[-1]*R1C1"><Data ss:Type="Number">0</Data></Cell><Cell ss:StyleID="s2"><Data ss:Type="Number">0.25</Data></Cell><Cell ss:Index="5" ss:StyleID="s3"><Data ss:Type="DateTime">2026-12-17T00:00:00.000</Data></Cell></Row></Table>
<WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><FreezePanes/><SplitHorizontal>1</SplitHorizontal></WorksheetOptions></Worksheet>
<Worksheet ss:Name="Esconde"><Table/><WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><Visible>SheetHidden</Visible></WorksheetOptions></Worksheet></Workbook>`;
    const p = lerArquivo(strToU8(xml), { nome: "x.xml" });
    expect(p.abas.map((a) => [a.nome, a.oculta])).toEqual([["Plan1", undefined], ["Esconde", "hidden"]]);
    const a = p.abas[0]!;
    expect(est(p, a, 0, 0)).toMatchObject({ negrito: true, cor: "#FF0000", fundo: "#FFFF00" });
    expect(a.mesclagens).toEqual([{ l1: 0, c1: 0, l2: 0, c2: 1 }]);
    expect(cel(a, 1, 1)?.formula).toBe("A2*$A$1");
    expect(txt(a, 1, 2)).toBe("25,00%");
    expect(txt(a, 1, 4)).toBe("17/12/2026");
    expect(a.largurasColunas.get(0)).toBe(120);
    expect(a.congelarLinhas).toBe(1);
  });
  it("R1C1 → A1", () => {
    expect(formulaDeR1C1("=SUM(R[-2]C:R[-1]C)", 5, 2)).toBe("SUM(C4:C5)");
    expect(formulaDeR1C1('="RC"&RC[1]', 0, 0)).toBe('"RC"&B1');
  });
});

describe("detecção", () => {
  it("o conteúdo vence a extensão", () => {
    expect(detectarFormato(xlsxDeTeste(), "dados.csv")).toBe("xlsx");
    expect(detectarFormato(strToU8("a;b\n1;2"), "dados.xlsx")).toBe("csv");
    expect(detectarFormato(strToU8("a\tb"), "x.tsv")).toBe("tsv");
    expect(detectarFormato(strToU8("<!-- x --><!DOCTYPE html><table>"), "x.xls")).toBe("html");
    expect(detectarFormato(strToU8("%PDF-1.7 ..."), "x.csv")).toBeNull();
    expect(detectarFormato(zipSync({ "xl/workbook.bin": new Uint8Array(1) }))).toBe("xlsb");
    expect(() => lerArquivo(zipSync({ "xl/workbook.bin": new Uint8Array(1) }))).toThrow(/xlsb/);
    expect(() => lerArquivo(strToU8("%PDF-1.7"))).toThrow(/não parece ser uma planilha/);
  });
  it("só CSV e TSV são gravados no próprio formato", () => {
    expect(formatoDeGravacao("a.csv")).toBe("csv");
    expect(formatoDeGravacao("a.tsv")).toBe("tsv");
    expect(formatoDeGravacao("a.xls")).toBe("xlsx");
    expect(formatoDeGravacao("a.ods")).toBe("xlsx");
  });
});

describe("limite de células", () => {
  it("marca a aba cortada em vez de cortar em silêncio", () => {
    const csv = Array.from({ length: 50 }, (_, i) => `${i};x`).join("\n");
    const a = lerCsv(csv, { maxCelulas: 20 }).abas[0]!;
    expect(a.cortada).toBe(true);
    expect(lerCsv(csv).abas[0]!.cortada).toBeUndefined();
  });
});

describe("fórmula compartilhada do Excel", () => {
  it("as células seguidoras ganham a fórmula ajustada (antes ficavam só com o valor)", () => {
    const z = unzipSync(escreverXlsx(lerCsv("1;2")));
    const xml = strFromU8(z["xl/worksheets/sheet1.xml"]!).replace(/<sheetData>[\s\S]*<\/sheetData>/, `<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f t="shared" ref="C1:C3" si="0">A1*B1</f><v>2</v></c></row>
<row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c><c r="C2"><f t="shared" si="0"/><v>12</v></c></row>
<row r="3"><c r="A3"><v>5</v></c><c r="B3"><v>6</v></c><c r="C3"><f t="shared" si="0"/><v>30</v></c></row></sheetData>`);
    z["xl/worksheets/sheet1.xml"] = strToU8(xml);
    const a = lerXlsx(zipSync(z)).abas[0]!;
    expect(a.celulas.get("1,2")?.formula).toBe("A2*B2");
    expect(a.celulas.get("2,2")).toMatchObject({ formula: "A3*B3", valor: 30 });
  });
});
