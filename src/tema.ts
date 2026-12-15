/** Temas claro e escuro. As cores do DOM saem por variáveis CSS (--pl-*); as do canvas, direto do objeto. */

export type NomeTema = "claro" | "escuro";
export type OpcaoTema = NomeTema | "auto";

export interface Tema {
  fundo: string;
  textoAuto: string; // cor do texto quando o arquivo não define uma
  grade: string;
  cab: string;
  cabTexto: string;
  cabLinha: string;
  cabAtivo: string;
  selecao: string;
  separador: string;
  barraBg: string;
  barraTexto: string;
  borda: string;
  abasBg: string;
  abaTexto: string;
  abaAtivaBg: string;
  faixaBg: string;
  faixaAbasBg: string;
  faixaBorda: string;
  hover: string;
  marcado: string;
  marcadoBorda: string;
  rotulo: string;
  botaoTexto: string;
}

export const TEMAS: Record<NomeTema, Tema> = {
  claro: {
    fundo: "#ffffff", textoAuto: "#000000", grade: "#d4d4d4", cab: "#f3f3f3", cabTexto: "#444444", cabLinha: "#c8c8c8",
    cabAtivo: "#d3e8dc", selecao: "#107c41", separador: "#999999", barraBg: "#fafafa", barraTexto: "#333333", borda: "#dddddd",
    abasBg: "#f3f3f3", abaTexto: "#333333", abaAtivaBg: "#ffffff", faixaBg: "#f3f3f3", faixaAbasBg: "#ffffff", faixaBorda: "#d0d0d0",
    hover: "#e6e6e6", marcado: "#d3e8dc", marcadoBorda: "#9cc8ac", rotulo: "#666666", botaoTexto: "#222222",
  },
  escuro: {
    fundo: "#1f1f1f", textoAuto: "#e8e8e8", grade: "#3a3a3a", cab: "#2b2b2b", cabTexto: "#bdbdbd", cabLinha: "#444444",
    cabAtivo: "#1e4630", selecao: "#3fb06b", separador: "#7a7a7a", barraBg: "#262626", barraTexto: "#dddddd", borda: "#3c3c3c",
    abasBg: "#2b2b2b", abaTexto: "#cccccc", abaAtivaBg: "#1f1f1f", faixaBg: "#2b2b2b", faixaAbasBg: "#1f1f1f", faixaBorda: "#444444",
    hover: "#3a3a3a", marcado: "#1e4630", marcadoBorda: "#2f7a4e", rotulo: "#aaaaaa", botaoTexto: "#e8e8e8",
  },
};

/** "auto" segue a preferência do sistema. */
export function resolverTema(opcao: OpcaoTema | undefined, sistemaEscuro: boolean): NomeTema {
  if (opcao === "claro" || opcao === "escuro") return opcao;
  return sistemaEscuro ? "escuro" : "claro";
}

/** Preto ou branco, o que contrasta mais com o fundo (#rrggbb). */
export function corContraste(fundoHex: string): "#000000" | "#ffffff" {
  const n = parseInt(fundoHex.replace("#", "").slice(0, 6), 16);
  if (Number.isNaN(n)) return "#000000";
  const lin = (v: number): number => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  };
  const l = 0.2126 * lin((n >> 16) & 255) + 0.7152 * lin((n >> 8) & 255) + 0.0722 * lin(n & 255);
  return l > 0.4 ? "#000000" : "#ffffff";
}

/** Escreve o tema como variáveis CSS no elemento (os filhos herdam). */
export function aplicarVariaveis(el: HTMLElement, t: Tema): void {
  for (const [k, v] of Object.entries(t)) el.style.setProperty(`--pl-${k}`, v);
}

export const v = (nome: keyof Tema): string => `var(--pl-${nome})`;

function luminancia(hex: string): number {
  const n = parseInt(hex.replace("#", "").slice(0, 6), 16);
  const lin = (v: number): number => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * lin((n >> 16) & 255) + 0.7152 * lin((n >> 8) & 255) + 0.0722 * lin(n & 255);
}

/** Razão de contraste (1 a 21) entre duas cores #rrggbb, como na WCAG. */
export function razaoContraste(a: string, b: string): number {
  const [x, y] = [luminancia(a), luminancia(b)].sort((p, q) => q - p) as [number, number];
  return (x + 0.05) / (y + 0.05);
}

/** Se a cor do texto some no fundo, clareia (fundo escuro) ou escurece (fundo claro) até ficar legível. */
export function legivelNoFundo(cor: string, fundo: string): string {
  if (!/^#[0-9a-f]{6}$/i.test(cor) || !/^#[0-9a-f]{6}$/i.test(fundo)) return cor;
  if (razaoContraste(cor, fundo) >= 3) return cor;
  const alvo = luminancia(fundo) < 0.4 ? 255 : 0;
  const n = parseInt(cor.slice(1), 16);
  for (let t = 0.2; t <= 1.0001; t += 0.1) {
    const mix = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => Math.round(c + (alvo - c) * t));
    const hex = `#${mix.map((c) => c.toString(16).padStart(2, "0")).join("")}`;
    if (razaoContraste(hex, fundo) >= 3) return hex;
  }
  return alvo ? "#ffffff" : "#000000";
}
