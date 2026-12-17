/** Cores do Office: tema, índices antigos e "tint". */

const TEMA_PADRAO = ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#0563C1", "#954F72"];

export function lerTema(themeXml: string | null): string[] {
  if (!themeXml) return TEMA_PADRAO;
  const ordem = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  const saida: string[] = [];
  for (const nome of ordem) {
    const m = new RegExp(`<a:${nome}>([\\s\\S]*?)</a:${nome}>`).exec(themeXml);
    const rgb = m ? /(?:val|lastClr)="([0-9A-Fa-f]{6})"/.exec(m[1] ?? "") : null;
    saida.push(rgb ? `#${rgb[1]!.toUpperCase()}` : (TEMA_PADRAO[saida.length] ?? "#000000"));
  }
  return saida;
}

export const INDEXADAS = [
  "#000000", "#FFFFFF", "#FF0000", "#00FF00", "#0000FF", "#FFFF00", "#FF00FF", "#00FFFF",
  "#000000", "#FFFFFF", "#FF0000", "#00FF00", "#0000FF", "#FFFF00", "#FF00FF", "#00FFFF",
  "#800000", "#008000", "#000080", "#808000", "#800080", "#008080", "#C0C0C0", "#808080",
];

function aplicarTint(hex: string, tint: number): string {
  if (!tint) return hex;
  const n = parseInt(hex.slice(1), 16);
  let r = (n >> 16) & 255;
  let g = (n >> 8) & 255;
  let b = n & 255;
  // HLS simplificado, como o Excel faz.
  const max = Math.max(r, g, b) / 255;
  const min = Math.min(r, g, b) / 255;
  let l = (max + min) / 2;
  let h = 0;
  let s = 0;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    const rr = r / 255, gg = g / 255, bb = b / 255;
    if (max === rr) h = (gg - bb) / d + (gg < bb ? 6 : 0);
    else if (max === gg) h = (bb - rr) / d + 2;
    else h = (rr - gg) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t: number): number => {
    let x = t;
    if (x < 0) x += 1;
    if (x > 1) x -= 1;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  if (s === 0) r = g = b = Math.round(l * 255);
  else {
    r = Math.round(f(h + 1 / 3) * 255);
    g = Math.round(f(h) * 255);
    b = Math.round(f(h - 1 / 3) * 255);
  }
  return `#${[r, g, b].map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
}

export interface CorXml {
  rgb: string | null;
  theme: string | null;
  indexed: string | null;
  tint: string | null;
}

export function resolverCor(c: CorXml | null, tema: string[]): string | null {
  if (!c) return null;
  let hex: string | null = null;
  if (c.rgb) hex = `#${c.rgb.slice(-6).toUpperCase()}`;
  else if (c.theme !== null) hex = tema[Number(c.theme)] ?? null;
  else if (c.indexed !== null) hex = INDEXADAS[Number(c.indexed)] ?? null;
  if (!hex) return null;
  return aplicarTint(hex, c.tint ? Number(c.tint) : 0);
}
