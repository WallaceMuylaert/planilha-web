import type { Aba, Celula, Estilo, Planilha, Valor } from "./model";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { ESTILO_PADRAO } from "./xlsx";

/** Monta uma Planilha a partir de leitores de outros formatos (CSV, ODS, XLS...). */
export class Construtor {
  readonly planilha: Planilha = { abas: [], estilos: [{ ...ESTILO_PADRAO, bordas: {} }] };
  readonly #indice = new Map<string, number>([[JSON.stringify(this.planilha.estilos[0]), 0]]);
  readonly regiao: Regiao;

  constructor(regiao: Regiao = PT_BR) {
    this.regiao = regiao;
  }

  /** Índice de um estilo (reaproveita um igual). */
  estilo(parcial: Partial<Estilo>): number {
    const e: Estilo = { ...ESTILO_PADRAO, ...parcial, bordas: { ...(parcial.bordas ?? {}) } };
    if (parcial.cor !== undefined && parcial.corAutomatica === undefined) e.corAutomatica = false;
    const k = JSON.stringify(e);
    let i = this.#indice.get(k);
    if (i === undefined) {
      i = this.planilha.estilos.length;
      this.planilha.estilos.push(e);
      this.#indice.set(k, i);
    }
    return i;
  }

  aba(nome: string): Aba {
    const a: Aba = {
      nome, linhas: 0, colunas: 0, celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(),
      larguraPadrao: 64, alturaPadrao: 20, mesclagens: [], congelarLinhas: 0, congelarColunas: 0,
      ocultaLinhas: new Set(), ocultaColunas: new Set(), mostrarGrade: true,
    };
    this.planilha.abas.push(a);
    return a;
  }

  celula(aba: Aba, l: number, c: number, valor: Valor, estilo = 0, extra: { erro?: boolean; formula?: string; texto?: string } = {}): Celula {
    const cel: Celula = { valor, texto: "", estilo };
    if (extra.erro) cel.erro = true;
    if (extra.formula) cel.formula = extra.formula;
    cel.texto = extra.texto ?? (extra.erro ? String(valor) : formatarValor(valor, this.planilha.estilos[estilo]?.formato ?? "General", this.regiao));
    aba.celulas.set(`${l},${c}`, cel);
    if (l + 1 > aba.linhas) aba.linhas = l + 1;
    if (c + 1 > aba.colunas) aba.colunas = c + 1;
    return cel;
  }
}
