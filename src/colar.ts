import type { Aba, Intervalo } from "./model";

/** Texto separado por tabulações, como o Excel copia e cola. */

function escapar(t: string): string {
  return /[\t\n\r"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t;
}

/** O que vai para a área de transferência: o texto como aparece na tela, linhas por \n, colunas por tabulação. */
export function paraTSV(aba: Aba, i: Intervalo): string {
  const linhas: string[] = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const cols: string[] = [];
    for (let c = i.c1; c <= i.c2; c++) cols.push(escapar(aba.celulas.get(`${l},${c}`)?.texto ?? ""));
    linhas.push(cols.join("\t"));
  }
  return linhas.join("\n");
}

/** Lê texto colado. Entende aspas (campo com tabulação ou quebra de linha dentro) e ignora a quebra final. */
export function deTSV(texto: string): string[][] {
  const t = texto.replace(/\r\n?/g, "\n");
  const linhas: string[][] = [];
  let linha: string[] = [];
  let campo = "";
  let aspas = false;
  for (let k = 0; k < t.length; k++) {
    const ch = t[k]!;
    if (aspas) {
      if (ch === '"' && t[k + 1] === '"') {
        campo += '"';
        k++;
      } else if (ch === '"') aspas = false;
      else campo += ch;
    } else if (ch === '"' && campo === "") aspas = true;
    else if (ch === "\t") {
      linha.push(campo);
      campo = "";
    } else if (ch === "\n") {
      linha.push(campo);
      linhas.push(linha);
      linha = [];
      campo = "";
    } else campo += ch;
  }
  if (campo !== "" || linha.length > 0) {
    linha.push(campo);
    linhas.push(linha);
  }
  return linhas;
}
