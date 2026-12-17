// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { excluirLinhas, inserirColunas } from "../src/edicao";
import { destinoLocal, lerComentarios, urlSegura } from "../src/notas";
import { chave } from "../src/model";

const ler = () => lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/notas.xlsx", import.meta.url))));

describe("notas e links", () => {
  it("lê as notas com autor e várias linhas", () => {
    const a = ler().abas[0]!;
    expect(a.comentarios?.get(chave(0, 0))).toEqual({ autor: "Wallace", texto: "Conferir com o PGE Digital\nsegunda linha" });
    expect(a.comentarios?.get(chave(1, 1))?.texto).toBe("sem autor");
  });

  it("lê comentário em conversa (Excel 365) pelo texto de compatibilidade", () => {
    const xml = `<comments><authors><author>tc={1}</author></authors><commentList><comment ref="D4" authorId="0"><text><t>[Threaded comment]

Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924

Comment:
    Revisar o valor
Reply:
    Revisado</t></text></comment></commentList></comments>`;
    expect(lerComentarios(xml, () => ({ l: 3, c: 3 })).get(chave(3, 3))?.texto).toBe("Revisar o valor\n— Revisado");
  });

  it("lê links externos, internos e guarda a dica", () => {
    const a = ler().abas[0]!;
    expect(a.links?.get(chave(2, 2))).toEqual({ url: "https://www.pge.rj.gov.br/", dica: "Portal da PGE" });
    expect(a.links?.get(chave(3, 2))).toEqual({ local: "'Outra aba'!B5" });
    expect(a.links?.get(chave(5, 2))?.url).toBe("mailto:pge@rj.gov.br");
  });

  it("só abre endereços seguros", () => {
    expect(urlSegura("javascript:alert(1)")).toBeNull();
    expect(urlSegura(" JavaScript:alert(1)")).toBeNull();
    expect(urlSegura("file:///C:/Windows")).toBeNull();
    expect(urlSegura("data:text/html,oi")).toBeNull();
    expect(urlSegura("www.pge.rj.gov.br")).toBe("https://www.pge.rj.gov.br");
    expect(urlSegura("pge@rj.gov.br")).toBe("mailto:pge@rj.gov.br");
    expect(urlSegura("http://x.com/a?b=1")).toBe("http://x.com/a?b=1");
    expect(destinoLocal("'Outra aba'!$B$5")).toEqual({ aba: "Outra aba", ref: "B5" });
    expect(destinoLocal("Plan1!A1")).toEqual({ aba: "Plan1", ref: "A1" });
  });

  it("grava de volta (notas com o desenho que o Excel exige)", () => {
    const p = ler();
    const bytes = escreverXlsx(p);
    const volta = lerXlsx(bytes);
    expect(volta.abas[0]!.comentarios).toEqual(p.abas[0]!.comentarios);
    expect(volta.abas[0]!.links).toEqual(p.abas[0]!.links);
    const z = unzipSync(bytes);
    const aba = strFromU8(z["xl/worksheets/sheet1.xml"]!);
    // ordem do Excel: hyperlinks, (pageMargins/pageSetup, que o arquivo de teste tem), legacyDrawing
    expect(aba).toMatch(/<hyperlinks>.*<\/hyperlinks>(<pageMargins[^>]*\/>)?(<pageSetup[^>]*\/>)?<legacyDrawing r:id="rId\d+"\/><\/worksheet>$/);
    expect(strFromU8(z["xl/drawings/vmlDrawing1.vml"]!)).toContain("<x:Row>0</x:Row><x:Column>0</x:Column>");
    expect(strFromU8(z["xl/worksheets/_rels/sheet1.xml.rels"]!)).toContain('TargetMode="External"');
  });

  it("notas e links andam com as células", () => {
    const p = ler();
    const a = p.abas[0]!;
    const c = inserirColunas(a, 0, 1, p);
    c.fazer();
    expect(a.comentarios?.has(chave(0, 1))).toBe(true);
    expect(a.links?.has(chave(2, 3))).toBe(true);
    c.desfazer();
    const l = excluirLinhas(a, 0, 1, p);
    l.fazer();
    expect(a.comentarios?.has(chave(0, 0))).toBe(false);
    expect(a.comentarios?.get(chave(0, 1))?.texto).toBe("sem autor");
    l.desfazer();
    expect(a.comentarios?.get(chave(0, 0))?.autor).toBe("Wallace");
  });
});
