// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { criarAvaliador } from "../src/condicional";
import { regraRapida } from "../src/regrasRapidas";
import { Historico, excluirLinhas, inserirLinhas } from "../src/edicao";

const planilha = () => lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/condicional.xlsx", import.meta.url))));
const VERMELHO = "#FFC7CE";
// linhas 2..6 (índices 1..5); notas em B: 9, 4, 7, 2, 8
const retrato = (p = planilha()) => {
  const a = criarAvaliador(p, 0);
  return [1, 2, 3, 4, 5].map((l) => [0, 1, 2, 3, 4, 5].map((c) => a(l, c)));
};

describe("formatação condicional", () => {
  it("lê as regras e os estilos do arquivo", () => {
    const r = planilha().abas[0]!.condicionais!;
    expect(r.map((x) => x.tipo)).toEqual(["cellIs", "duplicateValues", "expression", "dataBar", "iconSet", "colorScale"]);
    expect(r[0]!.estilo).toEqual({ fundo: VERMELHO, cor: "#9C0006" });
  });

  it("aplica cada tipo de regra na célula certa", () => {
    const v = retrato();
    expect(v.map((l) => l[1]?.fundo ?? null)).toEqual([null, VERMELHO, null, VERMELHO, null]); // menor que 5
    expect(v.map((l) => l[0]?.fundo ?? null)).toEqual([VERMELHO, null, null, null, VERMELHO]); // "Ana" repetida
    expect(v.map((l) => l[3]?.negrito ?? false)).toEqual([true, false, false, false, true]); // $B2>7
    expect(v.map((l) => l[2]!.barra!.fracao)).toEqual([0.2, 0.4, 0.6, 0.8, 1]); // barra a partir de zero
    expect(v.map((l) => l[4]!.icone!.nivel)).toEqual([2, 0, 2, 0, 2]);
    expect(v[0]![5]!.fundo).toBe("#63BE7B");
    expect(v[3]![5]!.fundo).toBe("#F8696B");
  });

  it("abrir -> gravar -> abrir mantém o mesmo resultado", () => {
    const b = lerXlsx(escreverXlsx(planilha()));
    expect(retrato(b)).toEqual(retrato());
    expect(b.abas[0]!.condicionais).toEqual(planilha().abas[0]!.condicionais);
  });

  it("regras prontas do menu funcionam e sobrevivem à gravação", () => {
    const i = { l1: 1, c1: 1, l2: 5, c2: 1 };
    const marcadas = (tipo: Parameters<typeof regraRapida>[0], respostas: string[] = []) => {
      const p = planilha();
      p.abas[0]!.condicionais = [regraRapida(tipo, i, respostas, 1)];
      const a = criarAvaliador(lerXlsx(escreverXlsx(p)), 0);
      return [1, 2, 3, 4, 5].filter((l) => a(l, 1) !== null);
    };
    expect(marcadas("maior", ["7"])).toEqual([1, 5]);
    expect(marcadas("menor", ["4,5"])).toEqual([2, 4]);
    expect(marcadas("entre", ["8", "4"])).toEqual([2, 3, 5]);
    expect(marcadas("igual", ["7"])).toEqual([3]);
    expect(marcadas("duplicados")).toEqual([]);
    expect(marcadas("top10")).toEqual([1, 2, 3, 4, 5]);
    expect(marcadas("acimaMedia")).toEqual([1, 3, 5]);
    for (const t of ["barras", "escala", "icones"] as const) expect(marcadas(t)).toHaveLength(5);
  });

  it("texto que contém", () => {
    const p = planilha();
    p.abas[0]!.condicionais = [regraRapida("contem", { l1: 1, c1: 0, l2: 5, c2: 0 }, ["an"], 1)];
    const a = criarAvaliador(p, 0);
    expect([1, 2, 3, 4, 5].filter((l) => a(l, 0))).toEqual([1, 5]);
  });

  it("inserir e excluir linhas leva as regras e a imagem junto, e desfaz", () => {
    const p = planilha();
    const aba = p.abas[0]!;
    const h = new Historico();
    const linhaDaImagem = aba.imagens![0]!.l;
    h.executar(inserirLinhas(aba, 0, 2, p));
    expect(aba.condicionais![0]!.intervalos[0]).toEqual({ l1: 3, c1: 1, l2: 7, c2: 1 });
    expect(aba.condicionais![2]!.formulas).toEqual(["$B4>7"]);
    expect(aba.imagens![0]!.l).toBe(linhaDaImagem + 2);
    h.desfazer();
    expect(aba.condicionais![0]!.intervalos[0]).toEqual({ l1: 1, c1: 1, l2: 5, c2: 1 });
    expect(aba.imagens![0]!.l).toBe(linhaDaImagem);
    h.executar(excluirLinhas(aba, 1, 5, p));
    expect(aba.condicionais).toHaveLength(0);
    h.desfazer();
    expect(aba.condicionais).toHaveLength(6);
  });
});

describe("imagens", () => {
  it("lê a imagem do arquivo com posição e tamanho", () => {
    const [img] = planilha().abas[0]!.imagens!;
    expect(img!.mime).toBe("image/png");
    expect([img!.l, img!.c]).toEqual([1, 7]);
    expect([Math.round(img!.largura), Math.round(img!.altura)]).toEqual([160, 100]);
  });

  it("gravar mantém os bytes, a posição e o tamanho, junto com gráficos", () => {
    const p = planilha();
    const antes = p.abas[0]!.imagens![0]!;
    p.abas[0]!.graficos = [{ tipo: "coluna", titulo: null, series: [{ valores: "Regras!$B$2:$B$6" }], legenda: null, empilhado: false, l: 8, c: 1, dx: 0, dy: 0, largura: 300, altura: 200 }];
    const aba = lerXlsx(escreverXlsx(p)).abas[0]!;
    const depois = aba.imagens![0]!;
    expect([...depois.dados]).toEqual([...antes.dados]);
    expect([depois.l, depois.c, Math.round(depois.largura)]).toEqual([antes.l, antes.c, Math.round(antes.largura)]);
    expect(aba.graficos).toHaveLength(1);
  });
});
