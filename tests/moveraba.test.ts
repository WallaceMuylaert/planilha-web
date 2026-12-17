import { describe, expect, it } from "vitest";
import { comandoMoverAba } from "../src/abas";
import { Historico, comandoCelulas, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import type { Planilha } from "../src/model";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function tresAbas(): Planilha {
  const p = lerXlsx(xlsxDeTeste());
  const base = p.abas[0]!;
  p.abas = ["A", "B", "C"].map((nome, i) => ({ ...base, nome, celulas: new Map(), comentarios: undefined, links: undefined, impressao: i === 2 ? { paisagem: true, area: { l1: 0, c1: 0, l2: 4, c2: 2 } } : undefined }) as typeof base);
  return p;
}
const nomes = (p: Planilha) => p.abas.map((a) => a.nome).join("");

describe("mover aba", () => {
  it("move para a frente e para trás, e desfaz e refaz", () => {
    const p = tresAbas();
    const h = new Historico();
    h.executar(comandoMoverAba(p, p.abas[0]!, 2)!);
    expect(nomes(p)).toBe("BCA");
    h.executar(comandoMoverAba(p, p.abas[2]!, 0)!);
    expect(nomes(p)).toBe("ABC");
    h.desfazer();
    expect(nomes(p)).toBe("BCA");
    h.desfazer();
    expect(nomes(p)).toBe("ABC");
    h.refazer();
    expect(nomes(p)).toBe("BCA");
  });
  it("sem mudança não cria comando; posição fora do limite vai para a ponta", () => {
    const p = tresAbas();
    expect(comandoMoverAba(p, p.abas[1]!, 1)).toBeNull();
    comandoMoverAba(p, p.abas[0]!, 99)!.fazer();
    expect(nomes(p)).toBe("BCA");
  });
  it("as fórmulas entre abas continuam valendo (usam o nome)", () => {
    const p = tresAbas();
    comandoCelulas("x", [mudancaTexto(p, p.abas[1]!, 0, 0, "5")]).fazer();
    comandoCelulas("x", [mudancaTexto(p, p.abas[0]!, 0, 0, "=B!A1*2")]).fazer();
    recalcular(p);
    comandoMoverAba(p, p.abas[1]!, 0)!.fazer();
    recalcular(p);
    expect(p.abas.find((a) => a.nome === "A")!.celulas.get("0,0")?.valor).toBe(10);
  });
  it("gravada e relida: a ordem nova vale e a área de impressão fica com a aba certa", () => {
    const p = tresAbas();
    comandoMoverAba(p, p.abas[2]!, 0)!.fazer(); // C, A, B
    const lido = lerXlsx(escreverXlsx(p));
    expect(nomes(lido)).toBe("CAB");
    expect(lido.abas[0]!.impressao?.paisagem).toBe(true);
    expect(lido.abas[1]!.impressao?.area).toBeUndefined();
  });
});
