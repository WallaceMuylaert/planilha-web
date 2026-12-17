import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, mudancasOrdenar } from "../src/edicao";

describe("classificar leva notas e links junto com a linha", () => {
  it("move, desfaz e refaz", () => {
    const p = lerCsv("Nome\nCaio\nAna\nBia\n");
    const a = p.abas[0]!;
    a.comentarios = new Map([["1,0", { autor: "x", texto: "nota do Caio" }]]);
    a.links = new Map([["3,0", { url: "https://exemplo.com/bia" }]]);
    const c = comandoCelulas("o", mudancasOrdenar(a, { l1: 1, c1: 0, l2: 3, c2: 0 }, 0, true));
    c.fazer();
    expect(a.celulas.get("1,0")!.texto).toBe("Ana");
    expect(a.celulas.get("3,0")!.texto).toBe("Caio");
    expect(a.comentarios!.get("3,0")?.texto).toBe("nota do Caio");
    expect(a.comentarios!.has("1,0")).toBe(false);
    expect(a.links!.get("2,0")?.url).toBe("https://exemplo.com/bia");
    expect(a.links!.has("3,0")).toBe(false);
    c.desfazer();
    expect(a.celulas.get("1,0")!.texto).toBe("Caio");
    expect(a.comentarios!.get("1,0")?.texto).toBe("nota do Caio");
    expect(a.comentarios!.has("3,0")).toBe(false);
    expect(a.links!.get("3,0")?.url).toBe("https://exemplo.com/bia");
    c.fazer();
    expect(a.comentarios!.get("3,0")?.texto).toBe("nota do Caio");
  });
  it("sem notas nem links não cria mapas à toa", () => {
    const p = lerCsv("Nome\nB\nA\n");
    const a = p.abas[0]!;
    comandoCelulas("o", mudancasOrdenar(a, { l1: 1, c1: 0, l2: 2, c2: 0 }, 0, true)).fazer();
    expect(a.comentarios).toBeUndefined();
    expect(a.links).toBeUndefined();
  });
});
