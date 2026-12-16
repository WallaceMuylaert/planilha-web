import { describe, expect, it } from "vitest";
import { recalcular } from "../src/formulas";
import { ajustarCasasDecimais } from "../src/numfmt";
import { mudancasAutoSoma, mudancasLimparFormato, mudancasBordas, mudancasOrdenar, mudancasPreencher, ocultarReexibir, Historico, alternarEstilo, comandoCelulas, desmesclar, estiloDerivado, excluirColunas, excluirLinhas, inserirColunas, inserirLinhas, interpretar, mesclar, mudancaEstilo, mudancaLimpar, mudancaTexto, serialDeData } from "../src/edicao";
import { lerXlsx } from "../src/xlsx";
import { EN_US, PT_BR } from "../src/numfmt";
import { chave } from "../src/model";
import { xlsxDeTeste } from "./helpers";

const nova = () => lerXlsx(xlsxDeTeste());
const textoDe = (a: ReturnType<typeof nova>["abas"][number], l: number, c: number) => a.celulas.get(chave(l, c))?.texto;

describe("interpretar o que foi digitado", () => {
  it("números no padrão brasileiro e americano", () => {
    expect(interpretar("12,5").valor).toBe(12.5);
    expect(interpretar("1.234,56").valor).toBe(1234.56);
    expect(interpretar("-3").valor).toBe(-3);
    expect(interpretar("12.5", EN_US).valor).toBe(12.5);
    expect(interpretar("1,234.5", EN_US).valor).toBe(1234.5);
  });
  it("texto que parece número mas não é continua texto", () => {
    expect(interpretar("1.23,4").valor).toBe("1.23,4");
    expect(interpretar("12abc").valor).toBe("12abc");
    expect(interpretar("  olá  ").valor).toBe("olá");
  });
  it("porcentagem, verdadeiro/falso, vazio e fórmula", () => {
    expect(interpretar("25%")).toEqual({ valor: 0.25, formato: "0%" });
    expect(interpretar("12,5%")).toEqual({ valor: 0.125, formato: "0.00%" });
    expect(interpretar("verdadeiro").valor).toBe(true);
    expect(interpretar("FALSE").valor).toBe(false);
    expect(interpretar("   ").valor).toBeNull();
    expect(interpretar("=A1+1")).toEqual({ valor: null, formula: "A1+1" });
    expect(interpretar("=").valor).toBe("=");
  });
  it("datas viram número de série com formato de data", () => {
    expect(interpretar("01/01/2024")).toEqual({ valor: 45292, formato: "dd/mm/yyyy" });
    expect(interpretar("01/02/2024", EN_US)).toEqual({ valor: 45293, formato: "mm/dd/yyyy" });
    expect(interpretar("31/02/2024").valor).toBe("31/02/2024");
    expect(serialDeData(1900, 3, 1)).toBe(61);
  });
});

describe("editar células e desfazer", () => {
  it("escreve, formata e desfaz/refaz", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    h.executar(comandoCelulas("x", [mudancaTexto(p, a, 5, 5, "1.234,5")]));
    expect(textoDe(a, 5, 5)).toBe("1234,5");
    expect(a.celulas.get(chave(5, 5))?.valor).toBe(1234.5);
    expect(a.linhas).toBeGreaterThanOrEqual(6);
    h.desfazer();
    expect(a.celulas.has(chave(5, 5))).toBe(false);
    h.refazer();
    expect(textoDe(a, 5, 5)).toBe("1234,5");
  });
  it("não mexe nas outras células nem no estilo ao digitar por cima", () => {
    const p = nova();
    const a = p.abas[0]!;
    const antes = a.celulas.get(chave(0, 3))!;
    const h = new Historico();
    h.executar(comandoCelulas("x", [mudancaTexto(p, a, 0, 3, "99")]));
    const dep = a.celulas.get(chave(0, 3))!;
    expect(dep.estilo).toBe(antes.estilo);
    expect(dep.texto).toBe("R$ 99,00");
    expect(textoDe(a, 0, 0)).toBe("Região");
    h.desfazer();
    expect(a.celulas.get(chave(0, 3))).toBe(antes);
  });
  it("digitar porcentagem em célula Geral aplica o formato; em célula já formatada não troca", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("x", [mudancaTexto(p, a, 8, 0, "30%")]));
    expect(textoDe(a, 8, 0)).toBe("30%");
    new Historico().executar(comandoCelulas("x", [mudancaTexto(p, a, 0, 3, "30%")]));
    expect(a.celulas.get(chave(0, 3))?.texto).toBe("R$ 0,30");
  });
  it("fórmula digitada é guardada no formato do arquivo e calculada", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("x", [mudancaTexto(p, a, 9, 0, "=SOMA(2;3)*2")]));
    expect(a.celulas.get(chave(9, 0))!.formula).toBe("SUM(2,3)*2");
    recalcular(p);
    expect(a.celulas.get(chave(9, 0))).toMatchObject({ valor: 10, texto: "10" });
  });
  it("fórmula mal escrita vira #NAME? em vez de travar", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("x", [mudancaTexto(p, a, 9, 0, "=SOMA(2;")]));
    expect(a.celulas.get(chave(9, 0))).toMatchObject({ erro: true, texto: "#NAME?" });
  });
  it("limpar mantém o estilo; fazer algo novo apaga o 'refazer'", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    const est = a.celulas.get(chave(0, 3))!.estilo;
    h.executar(comandoCelulas("x", [mudancaLimpar(a, 0, 3)]));
    expect(a.celulas.get(chave(0, 3))).toMatchObject({ valor: null, texto: "", estilo: est });
    h.desfazer();
    expect(h.podeRefazer).toBe(true);
    h.executar(comandoCelulas("y", [mudancaTexto(p, a, 20, 0, "a")]));
    expect(h.podeRefazer).toBe(false);
  });
  it("limite do histórico", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico(3);
    for (let i = 0; i < 5; i++) h.executar(comandoCelulas("x", [mudancaTexto(p, a, 30 + i, 0, String(i))]));
    let n = 0;
    while (h.desfazer()) n++;
    expect(n).toBe(3);
  });
});

describe("formatação", () => {
  it("reaproveita estilos iguais em vez de criar um novo a cada clique", () => {
    const p = nova();
    const n = p.estilos.length;
    const i = estiloDerivado(p, 0, { negrito: true });
    expect(estiloDerivado(p, 0, { negrito: true })).toBe(i);
    expect(p.estilos.length).toBe(n + 1);
    expect(estiloDerivado(p, 0, {})).toBe(0);
  });
  it("negrito liga se alguma célula não tem e desliga se todas têm", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    const area = { l1: 0, c1: 0, l2: 0, c2: 1 };
    h.executar(comandoCelulas("n", alternarEstilo(p, a, area, "negrito")));
    expect(p.estilos[a.celulas.get(chave(0, 0))!.estilo]!.negrito).toBe(true);
    expect(p.estilos[a.celulas.get(chave(0, 1))!.estilo]!.negrito).toBe(true);
    h.executar(comandoCelulas("n", alternarEstilo(p, a, area, "negrito")));
    expect(p.estilos[a.celulas.get(chave(0, 0))!.estilo]!.negrito).toBe(false);
  });
  it("mudar o formato numérico refaz o texto e não mexe no valor", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("f", [mudancaEstilo(p, a, 0, 3, { formato: "0.0" })]));
    expect(a.celulas.get(chave(0, 3))).toMatchObject({ valor: 1234.5, texto: "1234,5" });
  });
  it("cor de fonte escolhida deixa de ser 'automática'", () => {
    const p = nova();
    const i = estiloDerivado(p, 0, { cor: "#ff0000" });
    expect(p.estilos[i]).toMatchObject({ cor: "#ff0000", corAutomatica: false });
  });
});

describe("mesclagem", () => {
  it("mescla, desfaz e desmescla", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    const n = a.mesclagens.length;
    h.executar(mesclar(a, { l1: 0, c1: 0, l2: 0, c2: 1 }));
    expect(a.mesclagens).toContainEqual({ l1: 0, c1: 0, l2: 0, c2: 1 });
    expect(a.celulas.has(chave(0, 1))).toBe(false); // só o canto superior esquerdo fica
    h.desfazer();
    expect(a.mesclagens.length).toBe(n);
    expect(textoDe(a, 0, 1)).toBeDefined();
    h.executar(desmesclar(a, { l1: 4, c1: 0, l2: 5, c2: 2 }));
    expect(a.mesclagens.find((m) => m.l1 === 4)).toBeUndefined();
  });
});

describe("inserir e excluir linhas e colunas", () => {
  it("inserir linha empurra células, alturas e mesclagens; desfazer volta ao exato estado", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    const antes = JSON.stringify([...a.celulas]) + JSON.stringify(a.mesclagens) + JSON.stringify([...a.alturasLinhas]);
    h.executar(inserirLinhas(a, 1, 2));
    expect(textoDe(a, 0, 0)).toBe("Região");
    expect(textoDe(a, 2, 0)).toBeUndefined();
    expect(textoDe(a, 4, 0)).toBe("Total geral");
    expect(a.mesclagens[0]).toEqual({ l1: 6, c1: 0, l2: 7, c2: 2 });
    expect(a.alturasLinhas.get(0)).toBe(40);
    h.desfazer();
    expect(JSON.stringify([...a.celulas]) + JSON.stringify(a.mesclagens) + JSON.stringify([...a.alturasLinhas])).toBe(antes);
    h.refazer();
    expect(textoDe(a, 4, 0)).toBe("Total geral");
  });
  it("excluir linha remove o conteúdo e sobe o resto", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(excluirLinhas(a, 0, 1));
    expect(textoDe(a, 1, 0)).toBe("Total geral");
    expect(textoDe(a, 0, 0)).toBeUndefined();
    expect(a.alturasLinhas.has(0)).toBe(false);
  });
  it("excluir linhas dentro de uma mesclagem encolhe; excluir toda ela remove", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(excluirLinhas(a, 4, 1));
    expect(a.mesclagens[0]).toEqual({ l1: 4, c1: 0, l2: 4, c2: 2 });
    new Historico().executar(excluirLinhas(a, 4, 1));
    expect(a.mesclagens).toHaveLength(0);
  });
  it("inserir/excluir coluna ajusta larguras e o painel congelado", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    h.executar(inserirColunas(a, 0, 1));
    expect(a.congelarColunas).toBe(2);
    expect(a.largurasColunas.get(0)).toBeUndefined();
    expect(a.largurasColunas.get(1)).toBe(a.largurasColunas.get(2));
    expect(textoDe(a, 0, 1)).toBe("Região");
    h.executar(excluirColunas(a, 0, 1));
    expect(a.congelarColunas).toBe(1);
    expect(textoDe(a, 0, 0)).toBe("Região");
    h.desfazer();
    h.desfazer();
    expect(a.congelarColunas).toBe(1);
    expect(textoDe(a, 0, 0)).toBe("Região");
  });
});

describe("bordas e formatos da faixa", () => {
  it("contorno marca só as bordas de fora; nenhuma limpa; todas marca tudo", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    const area = { l1: 10, c1: 0, l2: 11, c2: 1 };
    h.executar(comandoCelulas("b", mudancasBordas(p, a, area, "contorno")));
    const b = (l: number, c: number) => p.estilos[a.celulas.get(chave(l, c))!.estilo]!.bordas;
    expect(b(10, 0)).toMatchObject({ esq: { estilo: "thin" }, cima: { estilo: "thin" } });
    expect(b(10, 0).dir).toBeUndefined();
    expect(b(11, 1)).toMatchObject({ dir: { estilo: "thin" }, baixo: { estilo: "thin" } });
    h.executar(comandoCelulas("b", mudancasBordas(p, a, area, "todas")));
    expect(b(10, 0).dir).toBeDefined();
    h.executar(comandoCelulas("b", mudancasBordas(p, a, area, "nenhuma")));
    expect(b(10, 0)).toEqual({});
  });
  it("todos os formatos oferecidos na faixa formatam sem quebrar", async () => {
    const { FORMATOS_DA_FAIXA } = await import("../src/faixa");
    const { formatarValor } = await import("../src/numfmt");
    const esperado: Record<string, string> = { General: "1234,5", "0.00": "1234,50", "#,##0.00": "1.234,50", '"R$" #,##0.00': "R$ 1.234,50", "0%": "123450%", "0.00%": "123450,00%" };
    for (const [, cod] of FORMATOS_DA_FAIXA) {
      const t = formatarValor(1234.5, cod);
      expect(t, cod).not.toBe("");
      if (esperado[cod]) expect(t, cod).toBe(esperado[cod]);
    }
    expect(formatarValor(45292, "dd/mm/yyyy")).toBe("01/01/2024");
    expect(formatarValor(0.5, "hh:mm")).toBe("12:00");
  });
});

describe("ordenar, preencher e ocultar", () => {
  const montar = () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    const dados: Array<[string, string]> = [["b", "3"], ["a", "10"], ["c", ""], ["d", "2"]];
    h.executar(comandoCelulas("d", dados.flatMap(([t, n], k) => [mudancaTexto(p, a, 20 + k, 5, t), ...(n ? [mudancaTexto(p, a, 20 + k, 6, n)] : [])])));
    return { p, a, h };
  };
  const col = (a: ReturnType<typeof nova>["abas"][number], c: number) => [20, 21, 22, 23].map((l) => a.celulas.get(chave(l, c))?.valor ?? null);

  it("ordena as linhas inteiras pela coluna, vazias por último, e desfaz", () => {
    const { a, h } = montar();
    h.executar(comandoCelulas("o", mudancasOrdenar(a, { l1: 20, c1: 5, l2: 23, c2: 6 }, 6, true)));
    expect(col(a, 6)).toEqual([2, 3, 10, null]);
    expect(col(a, 5)).toEqual(["d", "b", "a", "c"]);
    h.executar(comandoCelulas("o", mudancasOrdenar(a, { l1: 20, c1: 5, l2: 23, c2: 6 }, 6, false)));
    expect(col(a, 6)).toEqual([10, 3, 2, null]);
    h.desfazer();
    h.desfazer();
    expect(col(a, 5)).toEqual(["b", "a", "c", "d"]);
  });
  it("texto ordena sem diferenciar maiúsculas/acentos (empate mantém a ordem) e números vêm antes de texto", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("d", ["b", "Á", "5", "a"].map((t, k) => mudancaTexto(p, a, 20 + k, 5, t))));
    new Historico().executar(comandoCelulas("o", mudancasOrdenar(a, { l1: 20, c1: 5, l2: 23, c2: 5 }, 5, true)));
    expect([20, 21, 22, 23].map((l) => a.celulas.get(chave(l, 5))?.valor)).toEqual([5, "Á", "a", "b"]);
  });
  it("não ordena se a área tem células mescladas", () => {
    const a = nova().abas[0]!;
    expect(mudancasOrdenar(a, { l1: 3, c1: 0, l2: 6, c2: 2 }, 0, true)).toEqual([]);
  });
  it("preenche para baixo e à direita copiando valor e estilo", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("p", mudancasPreencher(a, { l1: 0, c1: 3, l2: 2, c2: 3 }, "baixo")));
    expect(a.celulas.get(chave(2, 3))).toMatchObject({ valor: 1234.5, texto: "R$ 1.234,50" });
    new Historico().executar(comandoCelulas("p", mudancasPreencher(a, { l1: 0, c1: 0, l2: 0, c2: 2 }, "direita")));
    expect(a.celulas.get(chave(0, 2))?.valor).toBe("Região");
  });
  it("oculta e reexibe linhas e colunas, com desfazer", () => {
    const a = nova().abas[0]!;
    const h = new Historico();
    h.executar(ocultarReexibir(a, "linhas", 2, 3, true));
    expect([...a.ocultaLinhas].sort()).toEqual([2, 3]);
    h.executar(ocultarReexibir(a, "linhas", 4, 4, false)); // alcança a vizinha de cima (3)
    expect(a.ocultaLinhas.has(3)).toBe(false);
    h.desfazer();
    expect(a.ocultaLinhas.has(3)).toBe(true);
    h.executar(ocultarReexibir(a, "colunas", 1, 1, true));
    expect(a.ocultaColunas.has(1)).toBe(true);
  });
});

describe("casas decimais, limpar formato e Σ", () => {
  it("aumentar e diminuir casas decimais", () => {
    expect(ajustarCasasDecimais("General", 1)).toBe("0.0");
    expect(ajustarCasasDecimais("General", -1)).toBe("General");
    expect(ajustarCasasDecimais("0", 1)).toBe("0.0");
    expect(ajustarCasasDecimais("0.00", 1)).toBe("0.000");
    expect(ajustarCasasDecimais("0.00", -1)).toBe("0.0");
    expect(ajustarCasasDecimais("0.0", -1)).toBe("0");
    expect(ajustarCasasDecimais("0", -1)).toBe("0");
    expect(ajustarCasasDecimais('"R$" #,##0.00', 1)).toBe('"R$" #,##0.000');
    expect(ajustarCasasDecimais('"R$" #,##0.00', -1)).toBe('"R$" #,##0.0');
    expect(ajustarCasasDecimais("0%", 1)).toBe("0.0%");
    expect(ajustarCasasDecimais('"0,0" 0.0', 1)).toBe('"0,0" 0.00');
    expect(ajustarCasasDecimais("dd/mm/yyyy", 1)).toBe("dd/mm/yyyy");
  });
  it("limpar formato volta ao padrão e mantém o valor", () => {
    const p = nova();
    const a = p.abas[0]!;
    new Historico().executar(comandoCelulas("l", mudancasLimparFormato(p, a, { l1: 0, c1: 3, l2: 0, c2: 3 })));
    expect(a.celulas.get(chave(0, 3))).toMatchObject({ valor: 1234.5, texto: "1234,5", estilo: 0 });
  });
  it("Σ soma a coluna acima, ou a linha à esquerda, ou cada coluna da seleção", () => {
    const p = nova();
    const a = p.abas[0]!;
    const h = new Historico();
    h.executar(comandoCelulas("d", [mudancaTexto(p, a, 20, 5, "1"), mudancaTexto(p, a, 21, 5, "2"), mudancaTexto(p, a, 22, 5, "3"), mudancaTexto(p, a, 20, 6, "10"), mudancaTexto(p, a, 21, 6, "20")]));
    h.executar(comandoCelulas("s", mudancasAutoSoma(p, a, { l1: 23, c1: 5, l2: 23, c2: 5 })));
    expect(a.celulas.get(chave(23, 5))!.formula).toBe("SUM(F21:F23)");
    h.executar(comandoCelulas("s", mudancasAutoSoma(p, a, { l1: 20, c1: 5, l2: 22, c2: 6 })));
    expect(a.celulas.get(chave(23, 6))!.formula).toBe("SUM(G21:G23)");
    h.executar(comandoCelulas("d", [mudancaTexto(p, a, 30, 0, "4"), mudancaTexto(p, a, 30, 1, "5")]));
    h.executar(comandoCelulas("s", mudancasAutoSoma(p, a, { l1: 30, c1: 2, l2: 30, c2: 2 })));
    expect(a.celulas.get(chave(30, 2))!.formula).toBe("SUM(A31:B31)");
    expect(mudancasAutoSoma(p, a, { l1: 50, c1: 9, l2: 50, c2: 9 })).toEqual([]);
  });
});
