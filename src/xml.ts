/** Leitura mínima de XML do OOXML (bem formado, sem DOM: roda igual no navegador e no Node). */

export interface El {
  attrs: string;
  miolo: string;
}

export function decodificar(t: string): string {
  if (!t.includes("&")) return t;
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
// expressões montadas uma vez por nome (montar a cada chamada pesava em planilhas grandes)
const RE_ELS = new Map<string, RegExp>();
const RE_ATTR = new Map<string, RegExp>();

export function els(xml: string, nome: string): El[] {
  let re = RE_ELS.get(nome);
  if (!re) RE_ELS.set(nome, (re = new RegExp(`<(?:\\w+:)?${nome}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${nome}>)`, "g")));
  const saida: El[] = [];
  for (const m of xml.matchAll(re)) saida.push({ attrs: m[1] ?? "", miolo: m[2] ?? "" });
  return saida;
}

export function primeiro(xml: string, nome: string): El | undefined {
  if (!RE_ELS.has(nome)) els("", nome);
  const re = RE_ELS.get(nome)!;
  re.lastIndex = 0;
  const m = re.exec(xml);
  re.lastIndex = 0;
  return m ? { attrs: m[1] ?? "", miolo: m[2] ?? "" } : undefined;
}

export function attr(e: El | undefined, nome: string): string | null {
  if (!e) return null;
  let re = RE_ATTR.get(nome);
  if (!re) RE_ATTR.set(nome, (re = new RegExp(`(?:^|\\s)(?:\\w+:)?${nome}="([^"]*)"`)));
  const m = re.exec(e.attrs);
  return m ? decodificar(m[1] ?? "") : null;
}

export function textoT(miolo: string): string {
  // Ignora texto fonético (<rPh>) e junta os <t> dos trechos de formatação.
  const limpo = miolo.replace(/<(?:\w+:)?rPh[\s\S]*?<\/(?:\w+:)?rPh>/g, "");
  return els(limpo, "t")
    .map((t) => decodificar(t.miolo))
    .join("");
}
