import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { recalcular } from "../src/formulas";
import { comandoCelulas, mudancaTexto, mudancaRemover } from "../src/edicao";
import { PT_BR } from "../src/numfmt";
import type { Planilha } from "../src/model";

function montar(): Planilha {
  const p = lerCsv("a,b,c\n1,2,3\n4,5,6\n7,8,9\n");
  const outra = lerCsv("x\n10\n20\n").abas[0]!;
  outra.nome = "Outra";
  p.abas.push(outra);
  const a = p.abas[0]!;
  const f = (k: string, formula: string) => a.celulas.set(k, { valor: null, texto: "", estilo: 0, formula });
  f("1,3", "A2+B2");            // D2
  f("2,3", "D2*2");             // D3 (cadeia)
  f("3,3", "SUM(A2:A4)");       // D4 (faixa)
  f("5,0", "SUM(D2:D4)");       // A6 (faixa sobre fórmulas)
  f("5,1", "Outra!A2+Outra!A3");// B6 (outra aba)
  f("5,2", "IF(A2>100,\"grande\",\"pequeno\")");
  f("6,0", "SUM(A:A)");         // coluna inteira
  f("6,1", "A7+B6");            // lê a anterior
  a.linhas = 8; a.colunas = 4;
  recalcular(p, { regiao: PT_BR });
  return p;
}
const fotografia = (p: Planilha) => p.abas.map((a) => [...a.celulas].map(([k, c]) => `${k}=${c.valor}|${c.texto}`).sort().join(";"));

describe("recálculo por dependência", () => {
  it("dá o mesmo resultado que recalcular tudo, em edições variadas", () => {
    const parcial = montar();
    const total = montar();
    const edicoes: Array<[number, number, number, string]> = [
      [0, 1, 0, "50"], [0, 2, 1, "0"], [1, 1, 0, "99"], [0, 1, 0, "500"], [0, 3, 0, "7"], [0, 6, 0, "=A2*2"],
      [0, 1, 0, ""], [0, 5, 3, "=D2+1"], [0, 1, 1, "x"], [0, 4, 0, "3"],
    ];
    for (const [ai, l, c, t] of edicoes) {
      for (const [p, modo] of [[parcial, true], [total, false]] as const) {
        const aba = p.abas[ai]!;
        const m = t === "" ? mudancaRemover(aba, l, c) : mudancaTexto(p, aba, l, c, t, PT_BR);
        const cmd = comandoCelulas("e", [m]);
        cmd.fazer();
        recalcular(p, modo ? { regiao: PT_BR, mudadas: cmd.afetadas! } : { regiao: PT_BR });
      }
      expect(fotografia(parcial), `depois de editar ${ai},${l},${c} = ${t}`).toEqual(fotografia(total));
    }
  });

  it("desfazer e refazer também batem com o recálculo completo", () => {
    const parcial = montar();
    const total = montar();
    const cmds = [parcial, total].map((p) => comandoCelulas("e", [mudancaTexto(p, p.abas[0]!, 1, 0, "1000", PT_BR)]));
    cmds[0]!.fazer();
    recalcular(parcial, { regiao: PT_BR, mudadas: cmds[0]!.afetadas! });
    cmds[0]!.desfazer();
    recalcular(parcial, { regiao: PT_BR, mudadas: cmds[0]!.afetadas! });
    expect(fotografia(parcial)).toEqual(fotografia(montar()));
    cmds[0]!.fazer();
    recalcular(parcial, { regiao: PT_BR, mudadas: cmds[0]!.afetadas! });
    cmds[1]!.fazer();
    recalcular(total, { regiao: PT_BR });
    expect(fotografia(parcial)).toEqual(fotografia(total));
  });

  it("só recalcula o que depende (as outras fórmulas nem são tocadas)", () => {
    const p = montar();
    const a = p.abas[0]!;
    const antes = a.celulas.get("5,1")!; // lê só a outra aba
    antes.texto = "marca";
    const cmd = comandoCelulas("e", [mudancaTexto(p, a, 1, 0, "50", PT_BR)]);
    cmd.fazer();
    recalcular(p, { regiao: PT_BR, mudadas: cmd.afetadas! });
    expect(a.celulas.get("5,1")!.texto).toBe("marca"); // não dependia de A2
    expect(a.celulas.get("1,3")!.valor).toBe(52);
    expect(a.celulas.get("5,0")!.valor).toBe(52 + 104 + 61);
  });

  it("funções que mudam sozinhas (NOW, RAND) são sempre recalculadas", () => {
    const p = montar();
    const a = p.abas[0]!;
    a.celulas.set("7,0", { valor: null, texto: "", estilo: 0, formula: "RAND()" });
    a.linhas = 9;
    recalcular(p, { regiao: PT_BR });
    const v1 = a.celulas.get("7,0")!.valor;
    const cmd = comandoCelulas("e", [mudancaTexto(p, a, 3, 0, "1", PT_BR)]);
    cmd.fazer();
    recalcular(p, { regiao: PT_BR, mudadas: cmd.afetadas! });
    expect(a.celulas.get("7,0")!.valor).not.toBe(v1);
  });

  it("aba que mudou de tamanho por fora não é confiável: cai para o recálculo completo", () => {
    const p = montar();
    const a = p.abas[0]!;
    recalcular(p, { regiao: PT_BR, mudadas: [{ aba: a, chaves: ["1,0"] }] }); // monta o índice
    a.celulas.set("1,2", { valor: 9, texto: "9", estilo: 0 }); // mudança de fora: ninguém avisou
    a.celulas.set("9,0", { valor: null, texto: "", estilo: 0, formula: "C2*2" });
    a.celulas.set("9,1", { valor: 1, texto: "1", estilo: 0 });
    a.linhas = 10;
    recalcular(p, { regiao: PT_BR, mudadas: [{ aba: a, chaves: ["9,1"] }] });
    expect(a.celulas.get("9,0")!.valor).toBe(18);
  });
});
