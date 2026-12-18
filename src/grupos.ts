import type { Comando } from "./edicao";
import type { Aba } from "./model";

/**
 * Agrupar linhas e colunas (estrutura de tópicos). Cada linha ou coluna tem um nível (0 = fora de grupos, até 7).
 * Recolher um grupo é ocultar as linhas dele; o "resumo" é a linha ou coluna logo depois do grupo (como no padrão do Excel).
 */
export type Eixo = "linhas" | "colunas";
export const NIVEL_MAXIMO = 7;

const niveis = (aba: Aba, eixo: Eixo): Map<number, number> | undefined => (eixo === "linhas" ? aba.nivelLinhas : aba.nivelColunas);
const ocultas = (aba: Aba, eixo: Eixo): Set<number> => (eixo === "linhas" ? aba.ocultaLinhas : aba.ocultaColunas);

export const nivelDe = (aba: Aba, eixo: Eixo, k: number): number => niveis(aba, eixo)?.get(k) ?? 0;

/** O maior nível em uso (0 se não há grupos). */
export function nivelMaximo(aba: Aba, eixo: Eixo): number {
  let m = 0;
  for (const n of niveis(aba, eixo)?.values() ?? []) m = Math.max(m, n);
  return m;
}

function guardar(aba: Aba, eixo: Eixo, m: Map<number, number>): void {
  const v = m.size ? m : undefined;
  if (eixo === "linhas") aba.nivelLinhas = v;
  else aba.nivelColunas = v;
}

interface Foto {
  niveis: Map<number, number> | undefined;
  ocultas: Set<number>;
}
const tirar = (aba: Aba, eixo: Eixo): Foto => ({ niveis: niveis(aba, eixo) ? new Map(niveis(aba, eixo)) : undefined, ocultas: new Set(ocultas(aba, eixo)) });
function voltar(aba: Aba, eixo: Eixo, f: Foto): void {
  if (eixo === "linhas") {
    aba.nivelLinhas = f.niveis ? new Map(f.niveis) : undefined;
    aba.ocultaLinhas = new Set(f.ocultas);
  } else {
    aba.nivelColunas = f.niveis ? new Map(f.niveis) : undefined;
    aba.ocultaColunas = new Set(f.ocultas);
  }
}

function comando(aba: Aba, eixo: Eixo, rotulo: string, f: (m: Map<number, number>, o: Set<number>) => void): Comando {
  let antes: Foto | null = null;
  return {
    rotulo,
    fazer() {
      antes = tirar(aba, eixo);
      const m = new Map(niveis(aba, eixo) ?? []);
      const o = new Set(ocultas(aba, eixo));
      f(m, o);
      guardar(aba, eixo, m);
      if (eixo === "linhas") aba.ocultaLinhas = o;
      else aba.ocultaColunas = o;
    },
    desfazer() {
      if (antes) voltar(aba, eixo, antes);
    },
  };
}

/** Sobe um nível em cada linha/coluna de `de` a `ate`. Passa de 7: o Excel também para aí. */
export function comandoAgrupar(aba: Aba, eixo: Eixo, de: number, ate: number): Comando {
  return comando(aba, eixo, "Agrupar", (m) => {
    for (let k = de; k <= ate; k++) m.set(k, Math.min(NIVEL_MAXIMO, (m.get(k) ?? 0) + 1));
  });
}

/** Desce um nível. Quem volta ao nível 0 e estava oculto por um grupo recolhido reaparece. */
export function comandoDesagrupar(aba: Aba, eixo: Eixo, de: number, ate: number): Comando {
  return comando(aba, eixo, "Desagrupar", (m, o) => {
    for (let k = de; k <= ate; k++) {
      const n = m.get(k) ?? 0;
      if (n <= 1) {
        m.delete(k);
        if (n === 1) o.delete(k);
      } else m.set(k, n - 1);
    }
  });
}

/** Mostra só até o nível `n` (1 = só o que está fora dos grupos). Não mexe no que nunca esteve em grupo. */
export function comandoMostrarNivel(aba: Aba, eixo: Eixo, n: number): Comando {
  return comando(aba, eixo, "Mostrar nível", (m, o) => {
    for (const [k, nivel] of m) {
      if (nivel >= n) o.add(k);
      else o.delete(k);
    }
  });
}

/** O resumo é a linha/coluna logo depois de um grupo: devolve as linhas/colunas do grupo, ou null se `k` não resume nada. */
export function grupoDoResumo(aba: Aba, eixo: Eixo, k: number): number[] | null {
  const nivel = nivelDe(aba, eixo, k);
  if (k < 1 || nivelDe(aba, eixo, k - 1) <= nivel) return null;
  const grupo: number[] = [];
  for (let i = k - 1; i >= 0 && nivelDe(aba, eixo, i) > nivel; i--) grupo.push(i);
  return grupo.reverse();
}

/** Um grupo está recolhido quando a última linha/coluna dele está oculta. */
export const recolhido = (aba: Aba, eixo: Eixo, grupo: number[]): boolean => grupo.length > 0 && ocultas(aba, eixo).has(grupo[grupo.length - 1]!);

/** Clicar no sinal de + ou − do resumo: recolhe o grupo, ou mostra os itens do nível logo abaixo (os de dentro seguem como estavam). */
export function comandoAlternarGrupo(aba: Aba, eixo: Eixo, resumo: number): Comando | null {
  const grupo = grupoDoResumo(aba, eixo, resumo);
  if (!grupo) return null;
  const nivel = nivelDe(aba, eixo, resumo);
  const fechar = !recolhido(aba, eixo, grupo);
  return comando(aba, eixo, fechar ? "Recolher grupo" : "Expandir grupo", (m, o) => {
    for (const k of grupo) {
      if (fechar) o.add(k);
      else if ((m.get(k) ?? 0) === nivel + 1) o.delete(k);
    }
  });
}
