/** Fontes: as instaladas no computador (com permissão) e um conjunto fixo de gratuitas do Google Fonts. */

/** Gratuitas oferecidas na lista. Só estes nomes (e as substitutas) são pedidos à internet. */
export const FONTES_GRATUITAS = [
  "Arimo", "Caladea", "Carlito", "Cousine", "Fira Code", "Inconsolata", "Inter", "Lato", "Lora", "Merriweather",
  "Montserrat", "Noto Sans", "Noto Serif", "Nunito", "Open Sans", "Oswald", "Playfair Display", "Poppins", "PT Sans",
  "PT Serif", "Raleway", "Roboto", "Roboto Mono", "Source Sans 3", "Tinos", "Ubuntu",
];

/** Gratuitas com as mesmas medidas das fontes do Office: o texto ocupa o mesmo espaço quando a original não existe. */
const SUBSTITUTAS: Record<string, string> = {
  calibri: "Carlito",
  cambria: "Caladea",
  arial: "Arimo",
  helvetica: "Arimo",
  "times new roman": "Tinos",
  "courier new": "Cousine",
};

export const substitutaDe = (familia: string): string | null => SUBSTITUTAS[familia.trim().toLowerCase()] ?? null;

/** Lista de famílias para o CSS/canvas: a pedida, a substituta e as reservas. */
export function pilhaDeFonte(familia: string): string {
  const nomes = [familia.replace(/["\\]/g, ""), substitutaDe(familia), "Calibri", "Carlito", "Arial"].filter((n): n is string => !!n);
  return `${[...new Set(nomes)].map((n) => `"${n}"`).join(", ")}, sans-serif`;
}

/** Qual fonte baixar para mostrar `familia`; null se ela não está no conjunto conhecido (o nome não sai do navegador). */
export function fonteParaBaixar(familia: string): string | null {
  const nome = familia.trim().toLowerCase();
  return substitutaDe(familia) ?? FONTES_GRATUITAS.find((f) => f.toLowerCase() === nome) ?? null;
}

export const urlDoGoogleFonts = (familia: string): string =>
  `https://fonts.googleapis.com/css2?family=${encodeURIComponent(familia).replace(/%20/g, "+")}:ital,wght@0,400;0,700;1,400;1,700&display=swap`;

const pedidos = new Map<string, Promise<boolean>>();

/** Baixa uma fonte gratuita (uma vez por página). false se não for conhecida ou se não houver acesso. */
export function carregarFonte(familia: string): Promise<boolean> {
  const baixar = fonteParaBaixar(familia);
  if (!baixar || typeof document === "undefined" || !document.fonts) return Promise.resolve(false);
  let p = pedidos.get(baixar);
  if (!p) {
    p = new Promise<boolean>((responder) => {
      const link = document.createElement("link");
      link.rel = "stylesheet";
      link.href = urlDoGoogleFonts(baixar);
      link.dataset.fonte = baixar;
      link.onload = () => {
        // o canvas não dispara o download sozinho: pede as quatro variações
        Promise.all(["", "bold ", "italic ", "italic bold "].map((v) => document.fonts.load(`${v}16px "${baixar}"`))).then(
          () => responder(true),
          () => responder(false),
        );
      };
      link.onerror = () => {
        link.remove();
        pedidos.delete(baixar); // sem rede agora: pode tentar de novo depois
        responder(false);
      };
      document.head.append(link);
    });
    pedidos.set(baixar, p);
  }
  return p;
}

type ConsultarFontes = () => Promise<Array<{ family?: string }>>;
const consultar = (): ConsultarFontes | undefined => (globalThis as { queryLocalFonts?: ConsultarFontes }).queryLocalFonts;

/** Só Chrome/Edge no computador, em página HTTPS (ou localhost). */
export const podeLerFontesDoComputador = (): boolean => typeof consultar() === "function";

/** Pede a permissão (se preciso, dentro de um clique) e devolve as famílias instaladas; null se negada ou indisponível. */
export async function fontesDoComputador(): Promise<string[] | null> {
  const ler = consultar();
  if (!ler) return null;
  try {
    const nomes = (await ler()).map((f) => f.family?.trim() ?? "").filter(Boolean);
    // o Chrome devolve lista vazia quando a pessoa nega
    return nomes.length ? [...new Set(nomes)].sort((a, b) => a.localeCompare(b)) : null;
  } catch {
    return null;
  }
}

/** A permissão já foi dada antes? (nunca abre o pedido) */
export async function permissaoDeFontesConcedida(): Promise<boolean> {
  try {
    const p = await navigator.permissions.query({ name: "local-fonts" as PermissionName });
    return p.state === "granted";
  } catch {
    return false;
  }
}
