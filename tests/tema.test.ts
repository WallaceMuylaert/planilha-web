import { describe, expect, it } from "vitest";
import { corContraste, legivelNoFundo, razaoContraste, resolverTema, TEMAS } from "../src/tema";

describe("tema", () => {
  it("auto segue o sistema; escolha explícita vale sempre", () => {
    expect(resolverTema("auto", true)).toBe("escuro");
    expect(resolverTema("auto", false)).toBe("claro");
    expect(resolverTema(undefined, true)).toBe("escuro");
    expect(resolverTema("claro", true)).toBe("claro");
    expect(resolverTema("escuro", false)).toBe("escuro");
  });
  it("contraste: texto escuro em fundo claro e o contrário", () => {
    expect(corContraste("#FFFFFF")).toBe("#000000");
    expect(corContraste("#FFF2CC")).toBe("#000000");
    expect(corContraste("#1F6F8B")).toBe("#ffffff");
    expect(corContraste("#000000")).toBe("#ffffff");
    expect(corContraste("lixo")).toBe("#000000");
  });
  it("os dois temas definem as mesmas cores", () => {
    expect(Object.keys(TEMAS.escuro).sort()).toEqual(Object.keys(TEMAS.claro).sort());
  });
  it("razão de contraste", () => {
    expect(razaoContraste("#000000", "#ffffff")).toBeCloseTo(21, 0);
    expect(razaoContraste("#777777", "#777777")).toBeCloseTo(1, 5);
  });
  it("clareia texto escuro em fundo escuro e mantém o que já lê bem", () => {
    const novo = legivelNoFundo("#1F4E78", "#1f1f1f");
    expect(razaoContraste(novo, "#1f1f1f")).toBeGreaterThanOrEqual(3);
    expect(novo).not.toBe("#1F4E78");
    expect(legivelNoFundo("#ffffff", "#1f1f1f")).toBe("#ffffff");
    expect(legivelNoFundo("#ffffff", "#ffffff")).not.toBe("#ffffff"); // some no claro: escurece
    expect(legivelNoFundo("rgb(1,2,3)", "#1f1f1f")).toBe("rgb(1,2,3)");
  });
});
