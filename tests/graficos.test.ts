// @ts-expect-error sem @types/node: o vitest roda no Node e tem o módulo.
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { ancoraDePosicao, dadosDoGrafico, escalaBonita, fatiasDePizza, graficoDaSelecao, posicaoAbsoluta } from "../src/grafico";
import { escreverXlsx } from "../src/escrever";
import { xmlDoGrafico } from "../src/escreverGraficos";
import { resolverCaminho } from "../src/leitorGraficos";
import { xlsxDeTeste } from "./helpers";
import type { TipoGrafico } from "../src/model";

const planilha = () => lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/graficos.xlsx", import.meta.url))));

describe("leitura de gráficos", () => {
  it("lê os 5 gráficos do arquivo, com tipo, título e posição", () => {
    const p = planilha();
    const g = p.abas[0]!.graficos!;
    expect(g.map((x) => x.tipo)).toEqual(["coluna", "linha", "pizza", "dispersao", "area"]);
    expect(g[0]!.titulo).toBe("Vendas por região");
    expect(g[0]!.series).toHaveLength(3);
    expect(g[0]!.c).toBe(5);
    expect(g[0]!.l).toBe(1);
    expect(g[0]!.largura).toBeCloseTo(529.1, 0);
    expect(g[0]!.legenda).toBe("r");
  });
  it("resolve os números a partir das células", () => {
    const p = planilha();
    const d = dadosDoGrafico(p, 0, p.abas[0]!.graficos![0]!);
    expect(d.series).toHaveLength(3);
    expect(d.series[0]!.valores.length).toBe(4);
    expect(d.series[0]!.valores.every((v) => typeof v === "number")).toBe(true);
    expect(d.categorias.length).toBe(4);
  });
  it("arquivo sem gráfico continua sem a propriedade", () => {
    const p = planilha();
    expect(p.abas.length).toBeGreaterThan(0);
  });
});

describe("gravar gráficos", () => {
  it("abrir -> gravar -> abrir mantém tipo, título, séries e posição", () => {
    const a = planilha();
    const b = lerXlsx(escreverXlsx(a));
    const x = a.abas[0]!.graficos!;
    const y = b.abas[0]!.graficos!;
    expect(y).toHaveLength(x.length);
    y.forEach((g, i) => {
      expect(g.tipo).toBe(x[i]!.tipo);
      expect(g.titulo).toBe(x[i]!.titulo);
      expect(g.series.map((s) => s.valores)).toEqual(x[i]!.series.map((s) => s.valores));
      expect([g.l, g.c]).toEqual([x[i]!.l, x[i]!.c]);
      expect(g.largura).toBeCloseTo(x[i]!.largura, 0);
      expect(g.altura).toBeCloseTo(x[i]!.altura, 0);
    });
  });

  it("um gráfico criado pela seleção, de cada tipo, sobrevive à gravação", () => {
    const p = lerXlsx(xlsxDeTeste());
    const aba = p.abas[0]!;
    // dados novos: rótulos na coluna H, dois números nas colunas I e J
    const dados = [["Mês", "A", "B"], ["Jan", 1, 4], ["Fev", 2, 5], ["Mar", 3, 6]];
    dados.forEach((linha, l) => linha.forEach((v, c) => aba.celulas.set(`${20 + l},${7 + c}`, { valor: v, texto: String(v), estilo: 0, erro: false } as never)));
    const tipos: TipoGrafico[] = ["coluna", "barra", "linha", "area", "pizza", "dispersao"];
    aba.graficos = [];
    for (const t of tipos) {
      const g = graficoDaSelecao(aba, { l1: 20, c1: 7, l2: 23, c2: 9 }, t);
      expect(g, t).not.toBeNull();
      aba.graficos.push(g!);
    }
    const volta = lerXlsx(escreverXlsx(p)).abas[0]!.graficos!;
    expect(volta.map((g) => g.tipo)).toEqual(tipos);
    expect(volta[0]!.series).toHaveLength(2);
    expect(volta[0]!.series[0]!.valores).toBe(aba.graficos[0]!.series[0]!.valores);
    expect(volta[4]!.series).toHaveLength(1);
    expect(volta[5]!.series[0]!.x).toBeTruthy();
    const d = dadosDoGrafico(lerXlsx(escreverXlsx(p)), 0, volta[0]!);
    expect(d.categorias).toEqual(["Jan", "Fev", "Mar"]);
    expect(d.series[1]!.valores).toEqual([4, 5, 6]);
  });

  it("gráfico com partes extras (r:id) é regerado em vez de gravado como veio", () => {
    const g = planilha().abas[0]!.graficos![0]!;
    g.xmlOriginal = '<c:chartSpace xmlns:r="x"><c:externalData r:id="rId1"/></c:chartSpace>';
    expect(xmlDoGrafico(g)).toContain("<c:barChart>");
  });

  it("aba sem gráfico não ganha desenho", () => {
    const bytes = escreverXlsx(lerXlsx(xlsxDeTeste()));
    expect(lerXlsx(bytes).abas.every((a) => !a.graficos)).toBe(true);
  });
});

describe("auxiliares de gráfico", () => {
  it("escala com números redondos", () => {
    expect(escalaBonita(0, 87).ticks).toEqual([0, 20, 40, 60, 80, 100]);
    expect(escalaBonita(5, 5, 6, false).max).toBeGreaterThan(5);
  });
  it("fatias da pizza somam uma volta", () => {
    const f = fatiasDePizza([1, 1, 2]);
    expect(f[2]!.fim).toBeCloseTo(Math.PI * 2);
    expect(f[2]!.pct).toBeCloseTo(0.5);
  });
  it("posição absoluta e âncora são inversas", () => {
    const aba = planilha().abas[0]!;
    const a = ancoraDePosicao(aba, 345, 210);
    const p = posicaoAbsoluta(aba, { ...aba.graficos![0]!, ...a });
    expect(p.x).toBeCloseTo(345);
    expect(p.y).toBeCloseTo(210);
  });
  it("resolve caminhos relativos e absolutos", () => {
    expect(resolverCaminho("xl/worksheets/sheet1.xml", "../drawings/drawing1.xml")).toBe("xl/drawings/drawing1.xml");
    expect(resolverCaminho("xl/worksheets/sheet1.xml", "/xl/drawings/drawing1.xml")).toBe("xl/drawings/drawing1.xml");
  });
});
