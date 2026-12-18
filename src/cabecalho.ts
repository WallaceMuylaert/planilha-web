/**
 * Cabeçalho e rodapé de impressão no formato do Excel: `&L` esquerda, `&C` centro, `&R` direita; `&P` página,
 * `&N` total de páginas, `&D` data, `&T` hora, `&F` arquivo, `&A` aba, `&&` um "&". Códigos de formatação
 * (`&B`, `&I`, `&"fonte"`, `&12`, `&Kcor`…) são mantidos no texto, mas não aparecem no papel.
 */

export interface PartesDoTexto {
  esq: string;
  cen: string;
  dir: string;
}

/** Quebra o texto cru nas três partes (o que vem antes de qualquer &L, &C ou &R fica no centro). */
export function dividirCabecalho(cru: string): PartesDoTexto {
  const p: PartesDoTexto = { esq: "", cen: "", dir: "" };
  let atual: keyof PartesDoTexto = "cen";
  for (let i = 0; i < cru.length; i++) {
    const ch = cru[i]!;
    if (ch !== "&") {
      p[atual] += ch;
      continue;
    }
    const n = cru[i + 1] ?? "";
    if (n === "L" || n === "C" || n === "R") {
      atual = n === "L" ? "esq" : n === "C" ? "cen" : "dir";
      i++;
    } else if (n === '"') {
      const fim = cru.indexOf('"', i + 2);
      const ate = fim < 0 ? cru.length - 1 : fim;
      p[atual] += cru.slice(i, ate + 1); // nome da fonte: guardado, não dividido
      i = ate;
    } else {
      p[atual] += `&${n}`;
      i++;
    }
  }
  return p;
}

/** Monta o texto cru de volta; partes vazias não geram código. */
export function juntarCabecalho(p: PartesDoTexto): string {
  return (p.esq ? `&L${p.esq}` : "") + (p.cen ? `&C${p.cen}` : "") + (p.dir ? `&R${p.dir}` : "");
}

export type PedacoDoCabecalho = string | { codigo: "P" | "N" | "D" | "T" | "F" | "A" };

/** Troca os códigos de uma parte por texto e marcadores (página, total, data…). Formatação é descartada. */
export function pedacosDoCabecalho(parte: string): PedacoDoCabecalho[] {
  const out: PedacoDoCabecalho[] = [];
  let texto = "";
  const solta = (): void => {
    if (texto) out.push(texto);
    texto = "";
  };
  for (let i = 0; i < parte.length; i++) {
    const ch = parte[i]!;
    if (ch !== "&") {
      texto += ch;
      continue;
    }
    const n = parte[i + 1] ?? "";
    if (n === "&") {
      texto += "&";
      i++;
    } else if ("PNDTFA".includes(n) && n) {
      solta();
      out.push({ codigo: n as "P" });
      i++;
    } else if (n === '"') {
      const fim = parte.indexOf('"', i + 2);
      i = fim < 0 ? parte.length : fim;
    } else if (n === "K") {
      i += 7; // &K e seis dígitos hexadecimais
    } else if (/\d/.test(n)) {
      while (/\d/.test(parte[i + 1] ?? "")) i++;
    } else if ("BIUSEXYZ".includes(n) && n) {
      // formatação ou caminho: sem efeito no papel
      i++;
    }
  }
  solta();
  return out;
}

export interface ContextoDoCabecalho {
  arquivo?: string | undefined;
  aba: string;
  agora: Date;
}

/** Valor do atributo CSS `content` de uma parte (usa counter(page) e counter(pages) para as páginas). Null se vazio. */
export function conteudoCss(parte: string, ctx: ContextoDoCabecalho): string | null {
  const itens: string[] = [];
  const lit = (t: string): string => `"${t.replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\r?\n/g, "\\A ")}"`;
  for (const p of pedacosDoCabecalho(parte)) {
    if (typeof p === "string") itens.push(lit(p));
    else if (p.codigo === "P") itens.push("counter(page)");
    else if (p.codigo === "N") itens.push("counter(pages)");
    else if (p.codigo === "D") itens.push(lit(ctx.agora.toLocaleDateString("pt-BR")));
    else if (p.codigo === "T") itens.push(lit(ctx.agora.toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })));
    else if (p.codigo === "F") itens.push(lit(ctx.arquivo ?? ""));
    else itens.push(lit(ctx.aba));
  }
  return itens.length ? itens.join(" ") : null;
}

/** As regras `@top-*` ou `@bottom-*` de uma das faixas. Com `zerar`, as partes vazias apagam o que a regra geral poria. */
export function cssDaFaixa(cru: string | undefined, lado: "top" | "bottom", ctx: ContextoDoCabecalho, zerar = false): string {
  if (!cru) return zerar ? (["left", "center", "right"] as const).map((n) => `@${lado}-${n}{content:none}`).join("") : "";
  const p = dividirCabecalho(cru);
  const caixas: Array<[string, string, string]> = [["left", p.esq, "left"], ["center", p.cen, "center"], ["right", p.dir, "right"]];
  return caixas
    .map(([nome, parte, alinha]) => {
      const c = conteudoCss(parte, ctx);
      return c ? `@${lado}-${nome}{content:${c};font:9pt sans-serif;color:#444;text-align:${alinha};white-space:pre}` : zerar ? `@${lado}-${nome}{content:none}` : "";
    })
    .join("");
}

export interface TextosDePagina {
  cabecalho?: string | undefined;
  rodape?: string | undefined;
  primeiraDiferente?: boolean | undefined;
  cabecalhoPrimeira?: string | undefined;
  rodapePrimeira?: string | undefined;
  paresDiferentes?: boolean | undefined;
  cabecalhoPar?: string | undefined;
  rodapePar?: string | undefined;
}

/**
 * CSS de cabeçalho e rodapé: `dentro` vai dentro do `@page` (páginas ímpares, que valem para todas), `fora` são as
 * regras `@page :left` (páginas pares) e `@page :first` (primeira), que vêm depois e vencem.
 */
export function cssDeCabecalhoRodape(cfg: TextosDePagina, ctx: ContextoDoCabecalho): { dentro: string; fora: string } {
  const dentro = cssDaFaixa(cfg.cabecalho, "top", ctx) + cssDaFaixa(cfg.rodape, "bottom", ctx);
  let fora = "";
  if (cfg.paresDiferentes) fora += `@page :left{${cssDaFaixa(cfg.cabecalhoPar, "top", ctx, true)}${cssDaFaixa(cfg.rodapePar, "bottom", ctx, true)}}`;
  if (cfg.primeiraDiferente) fora += `@page :first{${cssDaFaixa(cfg.cabecalhoPrimeira, "top", ctx, true)}${cssDaFaixa(cfg.rodapePrimeira, "bottom", ctx, true)}}`;
  return { dentro, fora };
}
