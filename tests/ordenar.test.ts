import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, mudancasOrdenar, mudancasOrdenarPor } from "../src/edicao";

const coluna = (a: ReturnType<typeof lerCsv>["abas"][number], c: number) => Array.from({ length: a.linhas - 1 }, (_, i) => a.celulas.get(`${i + 1},${c}`)?.texto ?? "");

describe("classificar por várias colunas", () => {
  const base = () => lerCsv("Setor;Nome;Valor\nPS;Bia;3\nPG;Caio;1\nPS;Ana;2\nPG;Ana;5\n;Zé;4\nPG;ana;0").abas[0]!;
  const area = { l1: 1, c1: 0, l2: 6, c2: 2 };

  it("o 2º critério desempata o 1º; vazias vão para o fim", () => {
    const a = base();
    comandoCelulas("", mudancasOrdenarPor(a, area, [{ c: 0, crescente: true }, { c: 1, crescente: true }])).fazer();
    expect(coluna(a, 0)).toEqual(["PG", "PG", "PG", "PS", "PS", ""]);
    expect(coluna(a, 1)).toEqual(["Ana", "ana", "Caio", "Ana", "Bia", "Zé"]); // "Ana" e "ana" empatam: mantém a ordem
  });

  it("sentidos diferentes em cada critério", () => {
    const a = base();
    comandoCelulas("", mudancasOrdenarPor(a, area, [{ c: 0, crescente: false }, { c: 2, crescente: false }])).fazer();
    expect(coluna(a, 2)).toEqual(["3", "2", "5", "1", "0", "4"]);
  });

  it("um critério só continua igual ao botão A→Z", () => {
    const a = base();
    const b = base();
    comandoCelulas("", mudancasOrdenar(a, area, 1, true)).fazer();
    comandoCelulas("", mudancasOrdenarPor(b, area, [{ c: 1, crescente: true }])).fazer();
    expect(coluna(a, 1)).toEqual(coluna(b, 1));
  });
});

describe("palpite de cabeçalho", async () => {
  const { pareceCabecalho } = await import("../src/selecao");
  it("texto em cima e número embaixo, ou cabeçalho em negrito", () => {
    const a = lerCsv("Nome;Valor\nAna;3").abas[0]!;
    expect(pareceCabecalho(a, { l1: 0, c1: 0, l2: 1, c2: 1 }, () => false)).toBe(true);
    const b = lerCsv("Setor;Nome\nPS;Ana").abas[0]!;
    expect(pareceCabecalho(b, { l1: 0, c1: 0, l2: 1, c2: 1 }, () => false)).toBe(false);
    b.celulas.get("0,0")!.estilo = 1;
    b.celulas.get("0,1")!.estilo = 1;
    expect(pareceCabecalho(b, { l1: 0, c1: 0, l2: 1, c2: 1 }, (e) => e === 1)).toBe(true);
  });
});
