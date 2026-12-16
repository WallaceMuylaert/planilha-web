import { describe, expect, it } from "vitest";
import { analisar, avaliar, deslocarReferencias, ErroDeSintaxe, formulaDeTela, formulaParaTela, MODO_ARQUIVO, paraTexto, recalcular, type Contexto } from "../src/formulas";
import { Historico, comandoCelulas, excluirLinhas, inserirColunas, inserirLinhas, mudancaTexto } from "../src/edicao";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { EN_US, PT_BR } from "../src/numfmt";
import { chave, type Planilha } from "../src/model";
import { xlsxDeTeste } from "./helpers";

/** Planilha pequena para calcular: A1:A4 = 1..4, B1:B4 = a,b,c,a, C1:C4 = 10,20,30,40, D1 vazio. */
function base(): Planilha {
  const p = lerXlsx(xlsxDeTeste());
  const a = p.abas[0]!;
  a.celulas.clear();
  a.mesclagens = [];
  const h = new Historico();
  const dados: Array<[number, number, string]> = [];
  [1, 2, 3, 4].forEach((n, l) => dados.push([l, 0, String(n)]));
  ["a", "b", "c", "a"].forEach((t, l) => dados.push([l, 1, t]));
  [10, 20, 30, 40].forEach((n, l) => dados.push([l, 2, String(n)]));
  h.executar(comandoCelulas("d", dados.map(([l, c, t]) => mudancaTexto(p, a, l, c, t))));
  p.abas.push({ ...a, nome: "Outra", celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(), mesclagens: [], ocultaLinhas: new Set(), ocultaColunas: new Set() });
  return p;
}
function calc(formula: string, regiao = EN_US, p = base()): unknown {
  const a = p.abas[0]!;
  new Historico().executar(comandoCelulas("f", [mudancaTexto(p, a, 20, 5, `=${formula}`, regiao)]));
  recalcular(p, { regiao });
  const c = a.celulas.get(chave(20, 5))!;
  return c.erro ? c.texto : c.valor;
}

describe("ler e escrever fórmulas", () => {
  it("precedência como no Excel", () => {
    expect(calc("2+3*4")).toBe(14);
    expect(calc("(2+3)*4")).toBe(20);
    expect(calc("2^3^2")).toBe(64); // ^ associa à esquerda no Excel: (2^3)^2
    expect(calc("-2^2")).toBe(4);
    expect(calc("10-4-3")).toBe(3);
    expect(calc("50%+1")).toBe(1.5);
    expect(calc('"a"&"b"&1')).toBe("ab1");
    expect(calc("1<2")).toBe(true);
    expect(calc('"a"="A"')).toBe(true);
    expect(calc("1<>1")).toBe(false);
  });
  it("texto com aspas duplas e números decimais", () => {
    expect(calc('"diz ""oi"""')).toBe('diz "oi"');
    expect(calc("1.5*2")).toBe(3);
    expect(calc("1,5*2", PT_BR)).toBe(3);
  });
  it("nomes e separadores em português viram o formato do arquivo e voltam", () => {
    expect(formulaDeTela("SOMA(A1:A3;2,5)", PT_BR)).toBe("SUM(A1:A3,2.5)");
    expect(formulaParaTela("SUM(A1:A3,2.5)", PT_BR)).toBe("SOMA(A1:A3;2,5)");
    expect(formulaParaTela("IF(A1>1,AVERAGE(A1:A3),0)", PT_BR)).toBe("SE(A1>1;MÉDIA(A1:A3);0)");
    expect(formulaDeTela("SE(A1>1;MÉDIA(A1:A3);0)", PT_BR)).toBe("IF(A1>1,AVERAGE(A1:A3),0)");
    expect(formulaDeTela("SOMA(A1;", PT_BR)).toBeNull();
  });
  it("não adiciona nem perde parênteses ao reescrever", () => {
    for (const f of ["(A1+B1)*C1", "A1+B1*C1", "-(A1+1)", "A1-(B1-C1)", "A1/(B1*C1)", "Planilha2!A1+'Minha aba'!B2", "SUM($A$1:B$2)", "A:A", "1:3", "IF(A1=\"\",,1)"]) {
      expect(paraTexto(analisar(f), MODO_ARQUIVO), f).toBe(f);
    }
    expect(() => analisar("1+")).toThrow(ErroDeSintaxe);
    expect(() => analisar("(1")).toThrow(ErroDeSintaxe);
    expect(() => analisar('"aberto')).toThrow(ErroDeSintaxe);
  });
});

describe("funções", () => {
  it("somas e estatística", () => {
    expect(calc("SUM(A1:A4)")).toBe(10);
    expect(calc("SUM(A1:A4,C1,5)")).toBe(25);
    expect(calc("SUM(B1:B4)")).toBe(0); // texto em intervalo é ignorado
    expect(calc("AVERAGE(A1:A4)")).toBe(2.5);
    expect(calc("MIN(C1:C4)")).toBe(10);
    expect(calc("MAX(A1:A4,100)")).toBe(100);
    expect(calc("MEDIAN(A1:A4)")).toBe(2.5);
    expect(calc("COUNT(A1:B4)")).toBe(4);
    expect(calc("COUNTA(A1:D4)")).toBe(12);
    expect(calc("COUNTBLANK(A1:D4)")).toBe(4);
    expect(calc("LARGE(C1:C4,2)")).toBe(30);
    expect(calc("SMALL(C1:C4,2)")).toBe(20);
    expect(calc("RANK(30,C1:C4)")).toBe(2);
    expect(calc("SUMPRODUCT(A1:A4,C1:C4)")).toBe(300);
    expect(calc("SUMPRODUCT(A1:A4*C1:C4)")).toBe(300);
    expect(calc("SUM(A:A)")).toBe(10);
  });
  it("SOMASE, CONT.SE e família", () => {
    expect(calc('SUMIF(B1:B4,"a",C1:C4)')).toBe(50);
    expect(calc('SUMIF(A1:A4,">2")')).toBe(7);
    expect(calc('SUMIF(A1:A4,"<>3")')).toBe(7);
    expect(calc('COUNTIF(B1:B4,"a")')).toBe(2);
    expect(calc('COUNTIF(B1:B4,"A")')).toBe(2);
    expect(calc('COUNTIF(B1:B4,"?")')).toBe(4);
    expect(calc('COUNTIF(A1:A4,">=2")')).toBe(3);
    expect(calc("COUNTIF(A1:A4,3)")).toBe(1);
    expect(calc('SUMIFS(C1:C4,B1:B4,"a",A1:A4,">1")')).toBe(40);
    expect(calc('COUNTIFS(B1:B4,"a",A1:A4,">1")')).toBe(1);
    expect(calc('AVERAGEIF(B1:B4,"a",C1:C4)')).toBe(25);
  });
  it("lógicas", () => {
    expect(calc('IF(A1>0,"sim","não")')).toBe("sim");
    expect(calc("IF(A1>5,1)")).toBe(false);
    expect(calc("IF(A1>5,1,2)")).toBe(2);
    expect(calc("IFERROR(1/0,\"x\")")).toBe("x");
    expect(calc("IFERROR(5,\"x\")")).toBe(5);
    expect(calc("IFS(A1>5,\"g\",A1>0,\"p\")")).toBe("p");
    expect(calc("AND(A1>0,A2>0)")).toBe(true);
    expect(calc("OR(A1>5,A2>5)")).toBe(false);
    expect(calc("NOT(A1>5)")).toBe(true);
    expect(calc("CHOOSE(2,\"a\",\"b\")")).toBe("b");
  });
  it("só avalia o ramo escolhido do SE (erro no outro não atrapalha)", () => {
    expect(calc("IF(TRUE,1,1/0)")).toBe(1);
    expect(calc("IF(FALSE,1/0,2)")).toBe(2);
  });
  it("matemática", () => {
    expect(calc("ROUND(2.567,2)")).toBe(2.57);
    expect(calc("ROUND(2.5,0)")).toBe(3);
    expect(calc("ROUND(-2.5,0)")).toBe(-3);
    expect(calc("ROUND(1234,-2)")).toBe(1200);
    expect(calc("ROUNDUP(2.1,0)")).toBe(3);
    expect(calc("ROUNDDOWN(2.9,0)")).toBe(2);
    expect(calc("INT(-1.5)")).toBe(-2);
    expect(calc("MOD(-7,3)")).toBe(2);
    expect(calc("MOD(5,0)")).toBe("#DIV/0!");
    expect(calc("POWER(2,10)")).toBe(1024);
    expect(calc("SQRT(16)")).toBe(4);
    expect(calc("SQRT(-1)")).toBe("#NUM!");
    expect(calc("ABS(-3)")).toBe(3);
    expect(calc("PI()")).toBeCloseTo(3.14159265, 6);
  });
  it("busca", () => {
    expect(calc('VLOOKUP(2,A1:C4,3,FALSE)')).toBe(20);
    expect(calc('VLOOKUP("c",B1:C4,2,FALSE)')).toBe(30);
    expect(calc('VLOOKUP(9,A1:C4,3,FALSE)')).toBe("#N/A");
    expect(calc('VLOOKUP(2.5,A1:C4,3)')).toBe(20); // aproximado: último menor ou igual
    expect(calc('VLOOKUP(1,A1:C4,9,FALSE)')).toBe("#REF!");
    expect(calc('MATCH("c",B1:B4,0)')).toBe(3);
    expect(calc('MATCH(25,C1:C4,1)')).toBe(2);
    expect(calc('INDEX(C1:C4,3)')).toBe(30);
    expect(calc('INDEX(A1:C4,2,3)')).toBe(20);
    expect(calc('INDEX(C1:C4,MATCH("c",B1:B4,0))')).toBe(30);
    expect(calc('XLOOKUP("b",B1:B4,C1:C4)')).toBe(20);
    expect(calc('XLOOKUP("z",B1:B4,C1:C4,"nada")')).toBe("nada");
    expect(calc('HLOOKUP(2,A1:C2,2,FALSE)')).toBe("#N/A");
  });
  it("texto", () => {
    expect(calc('LEFT("abcdef",2)')).toBe("ab");
    expect(calc('RIGHT("abcdef",2)')).toBe("ef");
    expect(calc('MID("abcdef",2,3)')).toBe("bcd");
    expect(calc('LEN("olá")')).toBe(3);
    expect(calc('UPPER("ab")&LOWER("CD")')).toBe("ABcd");
    expect(calc('PROPER("maria da silva")')).toBe("Maria Da Silva");
    expect(calc('TRIM("  a   b  ")')).toBe("a b");
    expect(calc('CONCATENATE("a",1,"b")')).toBe("a1b");
    expect(calc('CONCAT(B1:B4)')).toBe("abca");
    expect(calc('TEXTJOIN("-",TRUE,B1:B4)')).toBe("a-b-c-a");
    expect(calc('SUBSTITUTE("a-b-c","-","+")')).toBe("a+b+c");
    expect(calc('SUBSTITUTE("a-b-c","-","+",2)')).toBe("a-b+c");
    expect(calc('FIND("c","abc")')).toBe(3);
    expect(calc('SEARCH("C","abc")')).toBe(3);
    expect(calc('FIND("z","abc")')).toBe("#VALUE!");
    expect(calc('REPT("ab",3)')).toBe("ababab");
    expect(calc('EXACT("a","A")')).toBe(false);
    expect(calc('TEXT(1234.5,"#,##0.00")')).toBe("1,234.50");
    expect(calc('VALUE("12.5")')).toBe(12.5);
    expect(calc('VALUE("x")')).toBe("#VALUE!");
    expect(calc('"5"+1')).toBe(6);
  });
  it("verificações e datas", () => {
    expect(calc("ISNUMBER(A1)")).toBe(true);
    expect(calc("ISTEXT(B1)")).toBe(true);
    expect(calc("ISBLANK(D1)")).toBe(true);
    expect(calc("ISERROR(1/0)")).toBe(true);
    expect(calc("ISNA(NA())")).toBe(true);
    expect(calc("DATE(2024,1,31)")).toBe(45322);
    expect(calc("DATE(2024,14,1)")).toBe(45689); // mês 14 -> fev/2025
    expect(calc("YEAR(45292)")).toBe(2024);
    expect(calc("MONTH(45292)")).toBe(1);
    expect(calc("DAY(45322)")).toBe(31);
    expect(calc("WEEKDAY(45292)")).toBe(2); // 01/01/2024 foi segunda
    expect(calc("WEEKDAY(45292,2)")).toBe(1);
    expect(calc("DATE(2024,3,1)-DATE(2024,2,1)")).toBe(29);
  });
  it("função em português", () => {
    expect(calc("SOMA(A1:A4)", PT_BR)).toBe(10);
    expect(calc('SE(A1>0;"ok";"não")', PT_BR)).toBe("ok");
    expect(calc('PROCV(2;A1:C4;3;FALSO)', PT_BR)).toBe(20);
    expect(calc('SOMASE(B1:B4;"a";C1:C4)', PT_BR)).toBe(50);
    expect(calc('CONT.SE(B1:B4;"a")', PT_BR)).toBe(2);
    expect(calc('MÉDIA(A1:A4)', PT_BR)).toBe(2.5);
    expect(calc('MAIÚSCULA("a")', PT_BR)).toBe("A");
    expect(calc('ESQUERDA("abc";2)', PT_BR)).toBe("ab");
    expect(calc('HOJE()>0', PT_BR)).toBe(true);
  });
});

describe("erros", () => {
  it("propagam e têm o código certo", () => {
    expect(calc("1/0")).toBe("#DIV/0!");
    expect(calc("1/0+1")).toBe("#DIV/0!");
    expect(calc("SUM(1/0,1)")).toBe("#DIV/0!");
    expect(calc('"a"+1')).toBe("#VALUE!");
    expect(calc("NOMEQUENAOEXISTE")).toBe("#NAME?");
    expect(calc("Aba404!A1")).toBe("#REF!");
  });
  it("referência circular não trava e vira erro", () => {
    const p = base();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("c", [mudancaTexto(p, a, 10, 0, "=A12", EN_US), mudancaTexto(p, a, 11, 0, "=A11+1", EN_US)]));
    recalcular(p, { regiao: EN_US });
    expect(a.celulas.get(chave(10, 0))!.erro).toBe(true);
  });
  it("função desconhecida (ainda não suportada) mantém o valor guardado no arquivo", () => {
    const p = base();
    const a = p.abas[0]!;
    a.celulas.set(chave(10, 0), { valor: 42, texto: "42", estilo: 0, formula: "FUNCAOFUTURA(A1)" });
    a.celulas.set(chave(10, 1), { valor: null, texto: "", estilo: 0, formula: "A11+1" });
    recalcular(p, { regiao: EN_US });
    expect(a.celulas.get(chave(10, 0))).toMatchObject({ valor: 42, texto: "42" });
    expect(a.celulas.get(chave(10, 1))!.valor).toBe(43);
  });
});

describe("recalcular", () => {
  it("depende de outras fórmulas, em qualquer ordem, e entre abas", () => {
    const p = base();
    const a = p.abas[0]!;
    const b = p.abas[1]!;
    b.celulas.set(chave(0, 0), { valor: null, texto: "", estilo: 0, formula: `SUM(${a.nome}!A1:A4)*2` });
    a.celulas.set(chave(5, 0), { valor: null, texto: "", estilo: 0, formula: "A7+1" });
    a.celulas.set(chave(6, 0), { valor: null, texto: "", estilo: 0, formula: `'${b.nome}'!A1+1` });
    recalcular(p, { regiao: EN_US });
    expect(b.celulas.get(chave(0, 0))!.valor).toBe(20);
    expect(a.celulas.get(chave(6, 0))!.valor).toBe(21);
    expect(a.celulas.get(chave(5, 0))!.valor).toBe(22);
  });
  it("ao abrir (somenteSemValor) não mexe no que o Excel já calculou, mas preenche o que veio vazio", () => {
    const p = base();
    const a = p.abas[0]!;
    a.celulas.set(chave(10, 0), { valor: 999, texto: "999", estilo: 0, formula: "SUM(A1:A4)" });
    a.celulas.set(chave(10, 1), { valor: null, texto: "", estilo: 0, formula: "SUM(A1:A4)" });
    const n = recalcular(p, { regiao: EN_US, somenteSemValor: true });
    expect(a.celulas.get(chave(10, 0))!.valor).toBe(999);
    expect(a.celulas.get(chave(10, 1))!.valor).toBe(10);
    expect(n).toBe(1);
  });
  it("o texto segue o formato da célula e o resultado em texto vira string", () => {
    const p = base();
    const a = p.abas[0]!;
    const est = p.estilos.findIndex((e) => e.formato === '"R$" #,##0.00');
    a.celulas.set(chave(10, 0), { valor: null, texto: "", estilo: est, formula: "SUM(C1:C4)" });
    recalcular(p, { regiao: PT_BR });
    expect(a.celulas.get(chave(10, 0))!.texto).toBe("R$ 100,00");
  });
  it("avaliar direto: intervalo vira matriz e escalar fora de função usa a 1ª célula", () => {
    const p = base();
    const ctx: Contexto = { p, aba: 0, regiao: EN_US, agora: new Date(0), valorDe: (ai, l, c) => p.abas[ai]!.celulas.get(chave(l, c))?.valor ?? null };
    expect(avaliar(analisar("A1:A2"), ctx)).toEqual([[1], [2]]);
    expect(avaliar(analisar("A1:A2*2"), ctx)).toEqual([[2], [4]]);
  });
});

describe("inserir e excluir linhas e colunas acertam as fórmulas", () => {
  it("reescreve referências", () => {
    const r = (f: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir", aba = "S") => deslocarReferencias(f, "S", aba, eixo, em, n, modo);
    expect(r("A1+A5", "l", 2, 1, "inserir")).toBe("A1+A6");
    expect(r("SUM(A1:A5)", "l", 2, 1, "inserir")).toBe("SUM(A1:A6)");
    expect(r("SUM(A1:A5)", "l", 0, 1, "inserir")).toBe("SUM(A2:A6)");
    expect(r("SUM(A1:A5)", "l", 5, 1, "inserir")).toBe("SUM(A1:A5)");
    expect(r("$B$2", "c", 0, 1, "inserir")).toBe("$C$2");
    expect(r("A1+A5", "l", 1, 2, "excluir")).toBe("A1+A3");
    expect(r("A3", "l", 2, 1, "excluir")).toBe("#REF!");
    expect(r("SUM(A1:A5)", "l", 1, 2, "excluir")).toBe("SUM(A1:A3)");
    expect(r("SUM(A2:A3)", "l", 1, 2, "excluir")).toBe("SUM(#REF!)");
    expect(r("Outra!A5", "l", 0, 1, "inserir")).toBe("Outra!A5");
    expect(r("Outra!A5", "l", 0, 1, "inserir", "Outra")).toBe("Outra!A6");
    expect(r("A5", "l", 0, 1, "inserir", "Outra")).toBe("A5");
  });
  it("na planilha: valores continuam certos depois de inserir, excluir e desfazer", () => {
    const p = base();
    const a = p.abas[0]!;
    const h = new Historico();
    h.executar(comandoCelulas("f", [mudancaTexto(p, a, 6, 0, "=SUM(A1:A4)", EN_US), mudancaTexto(p, a, 6, 1, "=A2*C2", EN_US)]));
    recalcular(p, { regiao: EN_US });
    expect([a.celulas.get(chave(6, 0))!.valor, a.celulas.get(chave(6, 1))!.valor]).toEqual([10, 40]);
    h.executar(inserirLinhas(a, 0, 2, p));
    recalcular(p, { regiao: EN_US });
    expect(a.celulas.get(chave(8, 0))).toMatchObject({ formula: "SUM(A3:A6)", valor: 10 });
    expect(a.celulas.get(chave(8, 1))).toMatchObject({ formula: "A4*C4", valor: 40 });
    h.executar(excluirLinhas(a, 0, 2, p));
    recalcular(p, { regiao: EN_US });
    expect(a.celulas.get(chave(6, 0))).toMatchObject({ formula: "SUM(A1:A4)", valor: 10 });
    h.desfazer();
    h.desfazer();
    recalcular(p, { regiao: EN_US });
    expect(a.celulas.get(chave(6, 0))).toMatchObject({ formula: "SUM(A1:A4)", valor: 10 });
    h.executar(inserirColunas(a, 0, 1, p));
    recalcular(p, { regiao: EN_US });
    expect(a.celulas.get(chave(6, 2))).toMatchObject({ formula: "B2*D2", valor: 40 });
  });
  it("fórmulas em outras abas acompanham e voltam ao desfazer", () => {
    const p = base();
    const a = p.abas[0]!;
    const b = p.abas[1]!;
    b.celulas.set(chave(0, 0), { valor: null, texto: "", estilo: 0, formula: `SUM(${a.nome}!A1:A4)` });
    const h = new Historico();
    h.executar(inserirLinhas(a, 0, 1, p));
    expect(b.celulas.get(chave(0, 0))!.formula).toBe(`SUM(${a.nome}!A2:A5)`);
    h.desfazer();
    expect(b.celulas.get(chave(0, 0))!.formula).toBe(`SUM(${a.nome}!A1:A4)`);
  });
});

describe("fórmulas no arquivo", () => {
  it("vão e voltam pelo .xlsx e abrem calculadas", () => {
    const p = base();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("f", [mudancaTexto(p, a, 6, 0, "=SOMA(A1:A4)", PT_BR)]));
    recalcular(p, { regiao: PT_BR });
    const q = lerXlsx(escreverXlsx(p));
    expect(q.abas[0]!.celulas.get(chave(6, 0))).toMatchObject({ formula: "SUM(A1:A4)", valor: 10 });
  });
});
