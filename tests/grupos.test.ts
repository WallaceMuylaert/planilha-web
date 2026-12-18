import { describe, expect, it } from "vitest";
import { Historico, excluirLinhas, inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { comandoAgrupar, comandoAlternarGrupo, comandoDesagrupar, comandoMostrarNivel, grupoDoResumo, nivelDe, nivelMaximo, recolhido } from "../src/grupos";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

const nova = () => {
  const p = lerXlsx(xlsxDeTeste());
  return { p, aba: p.abas[0]! };
};
const ocultas = (a: { ocultaLinhas: Set<number> }) => [...a.ocultaLinhas].sort((x, y) => x - y);

describe("agrupar linhas e colunas", () => {
  it("agrupa, aninha e desagrupa; desfazer volta", () => {
    const { aba } = nova();
    comandoAgrupar(aba, "linhas", 2, 5).fazer();
    expect([2, 5, 6].map((k) => nivelDe(aba, "linhas", k))).toEqual([1, 1, 0]);
    const interno = comandoAgrupar(aba, "linhas", 3, 4);
    interno.fazer();
    expect(nivelDe(aba, "linhas", 3)).toBe(2);
    expect(nivelMaximo(aba, "linhas")).toBe(2);
    interno.desfazer();
    expect(nivelDe(aba, "linhas", 3)).toBe(1);
    comandoDesagrupar(aba, "linhas", 2, 5).fazer();
    expect(aba.nivelLinhas).toBeUndefined();
  });

  it("no máximo 7 níveis", () => {
    const { aba } = nova();
    for (let i = 0; i < 10; i++) comandoAgrupar(aba, "colunas", 1, 2).fazer();
    expect(nivelDe(aba, "colunas", 1)).toBe(7);
  });

  it("recolher e expandir pelo resumo (a linha depois do grupo)", () => {
    const { aba } = nova();
    comandoAgrupar(aba, "linhas", 2, 5).fazer();
    expect(grupoDoResumo(aba, "linhas", 6)).toEqual([2, 3, 4, 5]);
    expect(grupoDoResumo(aba, "linhas", 3)).toBeNull();
    const fechar = comandoAlternarGrupo(aba, "linhas", 6)!;
    fechar.fazer();
    expect(ocultas(aba)).toEqual([2, 3, 4, 5]);
    expect(recolhido(aba, "linhas", [2, 3, 4, 5])).toBe(true);
    const abrir = comandoAlternarGrupo(aba, "linhas", 6)!;
    abrir.fazer();
    expect(ocultas(aba)).toEqual([]);
    abrir.desfazer();
    expect(ocultas(aba)).toEqual([2, 3, 4, 5]);
  });

  it("grupos aninhados: expandir mostra só o nível de baixo", () => {
    const { aba } = nova();
    comandoAgrupar(aba, "linhas", 1, 8).fazer(); // grupo externo (nível 1), resumo = 9
    comandoAgrupar(aba, "linhas", 3, 5).fazer(); // interno (nível 2), resumo = 6
    comandoAlternarGrupo(aba, "linhas", 6)!.fazer(); // recolhe o interno
    comandoAlternarGrupo(aba, "linhas", 9)!.fazer(); // recolhe o externo
    expect(ocultas(aba)).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
    comandoAlternarGrupo(aba, "linhas", 9)!.fazer(); // expande o externo
    // 1,2,6,7,8 voltam (nível 1) e o interno (3..5, nível 2) continua recolhido
    expect(ocultas(aba)).toEqual([3, 4, 5]);
  });

  it("mostrar nível N", () => {
    const { aba } = nova();
    comandoAgrupar(aba, "linhas", 1, 8).fazer();
    comandoAgrupar(aba, "linhas", 3, 5).fazer();
    comandoMostrarNivel(aba, "linhas", 1).fazer();
    expect(ocultas(aba)).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
    comandoMostrarNivel(aba, "linhas", 2).fazer();
    expect(ocultas(aba)).toEqual([3, 4, 5]);
    comandoMostrarNivel(aba, "linhas", 3).fazer();
    expect(ocultas(aba)).toEqual([]);
  });

  it("desagrupar um grupo recolhido mostra as linhas de volta", () => {
    const { aba } = nova();
    comandoAgrupar(aba, "linhas", 2, 4).fazer();
    comandoMostrarNivel(aba, "linhas", 1).fazer();
    comandoDesagrupar(aba, "linhas", 2, 4).fazer();
    expect(ocultas(aba)).toEqual([]);
  });

  it("inserir e excluir linhas levam os níveis junto; desfazer devolve", () => {
    const { p, aba } = nova();
    comandoAgrupar(aba, "linhas", 4, 6).fazer();
    const h = new Historico();
    h.executar(inserirLinhas(aba, 2, 2, p));
    expect([6, 8, 9].map((k) => nivelDe(aba, "linhas", k))).toEqual([1, 1, 0]);
    h.executar(excluirLinhas(aba, 0, 1, p));
    expect([5, 7].map((k) => nivelDe(aba, "linhas", k))).toEqual([1, 1]);
    h.desfazer();
    h.desfazer();
    expect([4, 5, 6, 7].map((k) => nivelDe(aba, "linhas", k))).toEqual([1, 1, 1, 0]);
  });

  it("vai para o .xlsx (outlineLevel, collapsed, outlineLevelRow) e volta", () => {
    const { p, aba } = nova();
    comandoAgrupar(aba, "linhas", 2, 4).fazer();
    comandoAgrupar(aba, "colunas", 1, 2).fazer();
    comandoAlternarGrupo(aba, "linhas", 5)!.fazer();
    const bytes = escreverXlsx(p);
    const q = lerXlsx(bytes);
    const b = q.abas[0]!;
    expect([2, 3, 4].map((k) => nivelDe(b, "linhas", k))).toEqual([1, 1, 1]);
    expect([1, 2].map((k) => nivelDe(b, "colunas", k))).toEqual([1, 1]);
    expect(ocultas(b)).toEqual([2, 3, 4]);
    const xml = new TextDecoder().decode(bytes);
    void xml;
  });
});
