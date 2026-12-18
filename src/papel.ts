/** Tamanhos de papel (código do `paperSize` do .xlsx, medidas em polegadas e nome no CSS `@page`). */
export type Papel = "A4" | "A3" | "A5" | "Carta" | "Legal";

export const PAPEIS: Record<Papel, { codigo: number; larg: number; alt: number; css: string }> = {
  A4: { codigo: 9, larg: 8.27, alt: 11.69, css: "A4" },
  A3: { codigo: 8, larg: 11.69, alt: 16.54, css: "A3" },
  A5: { codigo: 11, larg: 5.83, alt: 8.27, css: "A5" },
  Carta: { codigo: 1, larg: 8.5, alt: 11, css: "letter" },
  Legal: { codigo: 5, larg: 8.5, alt: 14, css: "legal" },
};

export const PAPEL_PADRAO: Papel = "A4";

/** Papel do código `paperSize` do arquivo; um código que não conhecemos vira undefined (fica o A4). */
export function papelDoCodigo(codigo: number): Papel | undefined {
  return (Object.keys(PAPEIS) as Papel[]).find((p) => PAPEIS[p].codigo === codigo);
}

/** Margens prontas, em polegadas (as três do Excel). */
export const MARGENS_PRONTAS = {
  Normal: { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 },
  Larga: { esq: 1, dir: 1, cima: 1, baixo: 1 },
  Estreita: { esq: 0.25, dir: 0.25, cima: 0.75, baixo: 0.75 },
} as const;

export const POLEGADA_EM_CM = 2.54;
