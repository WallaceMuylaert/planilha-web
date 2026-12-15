import { v } from "./tema";

/** Tela de carregamento (como a do oasis-editor): logo, texto e barra de progresso. Tudo configurável. */
export interface OpcoesCarregando {
  /** Texto padrão. Padrão: "Abrindo a planilha…". */
  rotulo?: string;
  /** Classe CSS extra na camada. */
  classe?: string;
  /** Estilo extra na camada (ex.: { background: "#000" }). */
  estilo?: Partial<CSSStyleDeclaration>;
  /** Endereço de uma imagem para o logo. Sem isso, usa o ícone de planilha. */
  logo?: string;
}

export interface Carregando {
  el: HTMLElement;
  /** `progresso`: 0 a 1 para barra com porcentagem; omitido/null para barra sem fim. */
  mostrar(rotulo?: string, progresso?: number | null): void;
  ocultar(): void;
}

const ESTILO_ID = "pl-estilos";

function garantirEstilos(): void {
  if (document.getElementById(ESTILO_ID)) return;
  const s = document.createElement("style");
  s.id = ESTILO_ID;
  s.textContent = "@keyframes pl-vai-e-vem{0%{left:-40%}100%{left:100%}}";
  document.head.appendChild(s);
}

const ICONE = `<svg width="44" height="44" viewBox="0 0 44 44" aria-hidden="true"><rect x="4" y="6" width="36" height="32" rx="4" fill="none" stroke="currentColor" stroke-width="2.5"/><path d="M4 16h36M4 27h36M16 6v32M28 6v32" stroke="currentColor" stroke-width="2"/></svg>`;

export function criarCarregando(opcoes: OpcoesCarregando = {}): Carregando {
  garantirEstilos();
  const raiz = document.createElement("div");
  if (opcoes.classe) raiz.className = opcoes.classe;
  raiz.setAttribute("role", "status");
  raiz.setAttribute("aria-live", "polite");
  Object.assign(raiz.style, {
    position: "absolute", inset: "0", zIndex: "10", display: "none", alignItems: "center", justifyContent: "center",
    background: v("fundo"), color: v("barraTexto"),
  });
  Object.assign(raiz.style, opcoes.estilo ?? {});

  const cartao = document.createElement("div");
  Object.assign(cartao.style, { display: "flex", flexDirection: "column", alignItems: "center", gap: "12px", width: "min(320px, 80%)" });
  const marca = document.createElement("div");
  marca.style.color = v("selecao");
  if (opcoes.logo) {
    const img = document.createElement("img");
    img.src = opcoes.logo;
    img.alt = "";
    img.style.height = "44px";
    marca.append(img);
  } else marca.innerHTML = ICONE;
  const titulo = document.createElement("div");
  Object.assign(titulo.style, { font: "14px system-ui, sans-serif", textAlign: "center" });
  const trilho = document.createElement("div");
  Object.assign(trilho.style, { position: "relative", overflow: "hidden", height: "4px", width: "100%", borderRadius: "2px", background: v("borda") });
  const barra = document.createElement("div");
  Object.assign(barra.style, { position: "absolute", top: "0", bottom: "0", background: v("selecao"), borderRadius: "2px" });
  trilho.append(barra);
  cartao.append(marca, titulo, trilho);
  raiz.append(cartao);

  return {
    el: raiz,
    mostrar(rotulo, progresso) {
      titulo.textContent = rotulo ?? opcoes.rotulo ?? "Abrindo a planilha…";
      if (progresso === undefined || progresso === null) {
        Object.assign(barra.style, { left: "-40%", width: "40%", animation: "pl-vai-e-vem 1.1s ease-in-out infinite" });
        raiz.setAttribute("aria-busy", "true");
      } else {
        const pct = Math.min(100, Math.max(0, Math.round(progresso * 100)));
        Object.assign(barra.style, { left: "0", width: `${pct}%`, animation: "none" });
        raiz.setAttribute("aria-busy", pct < 100 ? "true" : "false");
      }
      raiz.style.display = "flex";
    },
    ocultar() {
      raiz.style.display = "none";
      raiz.setAttribute("aria-busy", "false");
    },
  };
}
