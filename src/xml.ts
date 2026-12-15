/** Leitura mínima de XML do OOXML (bem formado, sem DOM: roda igual no navegador e no Node). */

export interface El {
  attrs: string;
  miolo: string;
}

export function decodificar(t: string): string {
  return t
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

/** Todos os elementos `nome` (com ou sem prefixo), em ordem. Não serve para elementos que se aninham. */
export function els(xml: string, nome: string): El[] {
  const re = new RegExp(`<(?:\\w+:)?${nome}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${nome}>)`, "g");
  const saida: El[] = [];
  for (const m of xml.matchAll(re)) saida.push({ attrs: m[1] ?? "", miolo: m[2] ?? "" });
  return saida;
}

export function primeiro(xml: string, nome: string): El | undefined {
  return els(xml, nome)[0];
}

export function attr(e: El | undefined, nome: string): string | null {
  if (!e) return null;
  const m = new RegExp(`(?:^|\\s)(?:\\w+:)?${nome}="([^"]*)"`).exec(e.attrs);
  return m ? decodificar(m[1] ?? "") : null;
}

export function textoT(miolo: string): string {
  // Ignora texto fonético (<rPh>) e junta os <t> dos trechos de formatação.
  const limpo = miolo.replace(/<(?:\w+:)?rPh[\s\S]*?<\/(?:\w+:)?rPh>/g, "");
  return els(limpo, "t")
    .map((t) => decodificar(t.miolo))
    .join("");
}
