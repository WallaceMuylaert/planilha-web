import { describe, expect, it } from "vitest";
import { comandoCelulas, copiarCelulas, mudancaEstilo, mudancaTexto, mudancasColar } from "../src/edicao";
import { recalcular } from "../src/formulas";
import { chave } from "../src/model";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

function montar() {
  const p = lerXlsx(xlsxDeTeste());
  const aba = p.abas[0]!;
  aba.celulas.clear();
  const poe = (l: number, c: number, t: string) => comandoCelulas("x", [mudancaTexto(p, aba, l, c, t)]).fazer();
  poe(0, 0, "5");
  poe(0, 1, "=A1*2");
  poe(1, 0, "7");
  comandoCelulas("negrito", [mudancaEstilo(p, aba, 0, 1, { negrito: true })]).fazer();
  recalcular(p);
  const c = (l: number, k: number) => aba.celulas.get(chave(l, k));
  const colar = (modo: Parameters<typeof mudancasColar>[4], alvo: { l1: number; c1: number; l2: number; c2: number }, origem = { l1: 0, c1: 1, l2: 0, c2: 1 }) => {
    comandoCelulas("colar", mudancasColar(p, aba, copiarCelulas(aba, origem), alvo, modo)).fazer();
    recalcular(p);
  };
  return { p, aba, c, colar };
}

describe("colar dentro da planilha", () => {
  it("colar tudo leva a fórmula (com as referências deslocadas) e o formato", () => {
    const { c, colar, p } = montar();
    colar("tudo", { l1: 1, c1: 1, l2: 1, c2: 1 });
    expect(c(1, 1)?.formula).toBe("A2*2");
    expect(c(1, 1)?.valor).toBe(14);
    expect(p.estilos[c(1, 1)!.estilo]?.negrito).toBe(true);
  });
  it("só valores: leva o resultado, sem a fórmula e sem o formato", () => {
    const { c, colar, p } = montar();
    colar("valores", { l1: 1, c1: 1, l2: 1, c2: 1 });
    expect(c(1, 1)?.formula).toBeUndefined();
    expect(c(1, 1)?.valor).toBe(10);
    expect(p.estilos[c(1, 1)!.estilo]?.negrito).toBeFalsy();
  });
  it("só fórmulas: leva a fórmula deslocada e mantém o formato de quem recebe", () => {
    const { c, colar, p } = montar();
    colar("formulas", { l1: 1, c1: 1, l2: 1, c2: 1 });
    expect(c(1, 1)?.formula).toBe("A2*2");
    expect(c(1, 1)?.valor).toBe(14);
    expect(p.estilos[c(1, 1)!.estilo]?.negrito).toBeFalsy();
  });
  it("só formatos: muda o formato e mantém o conteúdo", () => {
    const { c, colar, p } = montar();
    colar("formatos", { l1: 1, c1: 0, l2: 1, c2: 0 });
    expect(c(1, 0)?.valor).toBe(7);
    expect(p.estilos[c(1, 0)!.estilo]?.negrito).toBe(true);
  });
  it("uma célula copiada se repete por toda a seleção", () => {
    const { c, colar } = montar();
    colar("tudo", { l1: 2, c1: 1, l2: 4, c2: 1 });
    expect(c(2, 1)?.formula).toBe("A3*2");
    expect(c(4, 1)?.formula).toBe("A5*2");
  });
  it("copiar um bloco cola um bloco do mesmo tamanho", () => {
    const { c, colar } = montar();
    colar("tudo", { l1: 3, c1: 0, l2: 3, c2: 0 }, { l1: 0, c1: 0, l2: 1, c2: 1 });
    expect(c(3, 0)?.valor).toBe(5);
    expect(c(3, 1)?.formula).toBe("A4*2");
    expect(c(4, 0)?.valor).toBe(7);
    expect(c(4, 1)).toBeUndefined();
  });
  it("a cópia é um retrato: editar a origem depois não muda o que será colado", () => {
    const { aba, p } = montar();
    const copia = copiarCelulas(aba, { l1: 0, c1: 0, l2: 0, c2: 0 });
    comandoCelulas("x", [mudancaTexto(p, aba, 0, 0, "99")]).fazer();
    expect(copia.celulas[0]![0]!.valor).toBe(5);
  });
  it("célula vazia copiada limpa o destino (colar tudo)", () => {
    const { c, colar } = montar();
    colar("tudo", { l1: 0, c1: 0, l2: 0, c2: 0 }, { l1: 7, c1: 7, l2: 7, c2: 7 });
    expect(c(0, 0)).toBeUndefined();
  });
});
