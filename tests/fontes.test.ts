import { describe, expect, it } from "vitest";
import { carregarFonte, fonteParaBaixar, fontesDoComputador, pilhaDeFonte, urlDoGoogleFonts } from "../src/fontes";

describe("fontes", () => {
  it("põe a equivalente gratuita logo depois da fonte pedida", () => {
    expect(pilhaDeFonte("Calibri")).toBe('"Calibri", "Carlito", "Arial", sans-serif');
    expect(pilhaDeFonte("Times New Roman").startsWith('"Times New Roman", "Tinos"')).toBe(true);
    expect(pilhaDeFonte('Ru"im').startsWith('"Ruim"')).toBe(true);
  });
  it("só baixa nomes conhecidos: fonte qualquer do arquivo não sai do navegador", () => {
    expect(fonteParaBaixar("arial")).toBe("Arimo");
    expect(fonteParaBaixar("roboto")).toBe("Roboto");
    expect(fonteParaBaixar("Fonte Secreta da Firma")).toBeNull();
    expect(urlDoGoogleFonts("Open Sans")).toContain("family=Open+Sans:");
  });
  it("sem navegador não baixa nem lê fontes", async () => {
    expect(await carregarFonte("Roboto")).toBe(false);
    expect(await fontesDoComputador()).toBeNull();
  });
});
