import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/index";
import { desenhoDaAba, dicaDeLink, grupoComPng, hlink, ole, workbookComFormulas } from "./biff";

const PNG = [137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0, 144, 119, 83, 222, 0, 0, 0, 12, 73, 68, 65, 84, 120, 156, 99, 248, 207, 192, 0, 0, 3, 1, 1, 0, 201, 254, 146, 239, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130];
const abrir = (extras: { globais?: number[][]; aba?: number[][] }) => lerArquivo(ole(workbookComFormulas([], [], extras)), { nome: "d.xls" });

describe(".xls: links", () => {
  it("lê link externo, interno, com texto de exibição e com dica", () => {
    const p = abrir({
      aba: [
        hlink(0, 0, 0, 0, { url: "https://exemplo.com/a", exibicao: "Exemplo" }),
        dicaDeLink(0, 0, "Abre o site"),
        hlink(1, 1, 0, 0, { local: "Dados!B5" }),
        hlink(2, 3, 1, 1, { url: "mailto:a@b.com" }),
        hlink(4, 4, 0, 0, { url: "https://x.org/p", local: "topo" }),
      ],
    });
    const links = p.abas[0]!.links!;
    expect(links.get("0,0")).toEqual({ url: "https://exemplo.com/a", dica: "Abre o site" });
    expect(links.get("1,0")).toEqual({ local: "Dados!B5" });
    expect(links.get("2,1")?.url).toBe("mailto:a@b.com");
    expect(links.get("3,1")?.url).toBe("mailto:a@b.com");
    expect(links.get("4,0")?.url).toBe("https://x.org/p#topo");
  });

  it("registro cortado não derruba a leitura", () => {
    const p = abrir({ aba: [[...hlink(0, 0, 0, 0, { url: "https://x.org" }).slice(0, 30)]] });
    expect(p.abas[0]!.links).toBeUndefined();
  });
});

describe(".xls: imagens", () => {
  it("lê uma figura PNG e a posição entre duas células", () => {
    const p = abrir({
      globais: grupoComPng(PNG),
      aba: desenhoDaAba(1, { c1: 1, dx1: 512, l1: 2, dy1: 128, c2: 3, dx2: 0, l2: 6, dy2: 0 }),
    });
    const a = p.abas[0]!;
    expect(a.imagens).toHaveLength(1);
    const img = a.imagens![0]!;
    expect(img.mime).toBe("image/png");
    expect([...img.dados]).toEqual(PNG);
    expect(img.c).toBe(1);
    expect(img.l).toBe(2);
    expect(img.dx).toBeCloseTo(a.larguraPadrao / 2, 0);
    expect(img.dy).toBeCloseTo(a.alturaPadrao / 2, 0);
    expect(img.largura).toBeGreaterThan(40);
    expect(img.altura).toBeGreaterThan(40);
  });

  it("forma sem figura ou figura inexistente é ignorada", () => {
    const sem = abrir({ aba: desenhoDaAba(0, { c1: 0, dx1: 0, l1: 0, dy1: 0, c2: 2, dx2: 0, l2: 2, dy2: 0 }) });
    expect(sem.abas[0]!.imagens).toBeUndefined();
    const fora = abrir({ globais: grupoComPng(PNG), aba: desenhoDaAba(5, { c1: 0, dx1: 0, l1: 0, dy1: 0, c2: 2, dx2: 0, l2: 2, dy2: 0 }) });
    expect(fora.abas[0]!.imagens).toBeUndefined();
  });

  it("desenho truncado ou sem sentido não derruba a abertura", () => {
    const lixo = [[...new Array(40).fill(0xff)], [0x00, 0x00, 0x04, 0xf0, 0xff, 0xff, 0xff, 0x7f]];
    const p = abrir({ globais: lixo.map((d) => [0xeb, 0x00, d.length, 0, ...d]), aba: lixo.map((d) => [0xec, 0x00, d.length, 0, ...d]) });
    expect(p.abas[0]!.imagens).toBeUndefined();
  });
});
