import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { lerEmSegundoPlano } from "../src/segundoPlano";

const bytes = (t: string) => new TextEncoder().encode(t);

describe("leitura em segundo plano", () => {
  it("sem Worker (Node) lê na hora e dá o mesmo resultado", async () => {
    const csv = bytes("a;b\n1;2\n3;4\n");
    const a = await lerEmSegundoPlano(csv, { nome: "x.csv" });
    expect(a).toEqual(lerArquivo(csv, { nome: "x.csv" }));
  });
  it("arquivo grande também (acima do mínimo para usar Worker)", async () => {
    const linhas = Array.from({ length: 30000 }, (_, i) => `${i};texto ${i};${i * 2}`).join("\n");
    const csv = bytes(`n;t;d\n${linhas}\n`);
    expect(csv.length).toBeGreaterThan(256 * 1024);
    const p = await lerEmSegundoPlano(csv, { nome: "g.csv" });
    expect(p.abas[0]!.celulas.size).toBe(30001 * 3);
  });
  it("erro do arquivo continua sendo o mesmo erro", async () => {
    await expect(lerEmSegundoPlano(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0, 0, 1, 2]), { nome: "x.pdf" })).rejects.toThrow();
  });
  it("opções com funções (as da tela) não atrapalham", async () => {
    const opcoes = { nome: "x.csv", aoAlterar: () => {} } as never;
    await expect(lerEmSegundoPlano(bytes("a\n1\n"), opcoes)).resolves.toBeTruthy();
  });
});
