import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, mudancaTexto } from "../src/edicao";
import { recalcular } from "../src/formulas";

// Limites folgados (máquina lenta não deve falhar); o que se quer pegar é a volta de algo que cresce com o tamanho da planilha.
describe("desempenho com planilha grande", () => {
  const linhas = 60_000;
  const csv = Array.from({ length: linhas }, (_, i) => `${i};Pessoa ${i};${i * 1.5}`).join("\n");
  const p = lerCsv(csv);
  const a = p.abas[0]!;
  for (let l = 0; l < linhas; l++) a.celulas.set(`${l},3`, { valor: null, texto: "", estilo: 0, formula: `A${l + 1}*C${l + 1}` });

  it("editar células não varre a planilha inteira (regressão: cada edição levava segundos)", () => {
    const t = performance.now();
    for (let i = 0; i < 200; i++) comandoCelulas("e", [mudancaTexto(p, a, i, 1, `x${i}`)]).fazer();
    expect(performance.now() - t).toBeLessThan(1000);
  });

  it("recalcular de novo reaproveita as fórmulas já lidas", () => {
    recalcular(p);
    const t = performance.now();
    recalcular(p);
    expect(performance.now() - t).toBeLessThan(3000);
    expect(a.celulas.get("10,3")?.valor).toBe(150);
  });
});
