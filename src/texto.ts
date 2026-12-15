/** Regras de texto na célula (sem DOM, para testar). `medir` devolve a largura em px de um trecho. */

type Medir = (texto: string) => number;

/** Parte uma palavra maior que a largura em pedaços que cabem (pelo menos 1 caractere por pedaço). */
function partirPalavra(medir: Medir, palavra: string, largura: number): string[] {
  const pedacos: string[] = [];
  let atual = "";
  for (const ch of palavra) {
    if (atual && medir(atual + ch) > largura) {
      pedacos.push(atual);
      atual = ch;
    } else atual += ch;
  }
  if (atual) pedacos.push(atual);
  return pedacos;
}

/** Quebra o texto em linhas que cabem na largura, palavra a palavra, respeitando \n. Palavra comprida demais é partida. */
export function quebrarTexto(medir: Medir, texto: string, largura: number): string[] {
  const linhas: string[] = [];
  for (const par of texto.split("\n")) {
    let atual = "";
    for (const palavra of par.split(" ")) {
      const partes = medir(palavra) > largura ? partirPalavra(medir, palavra, largura) : [palavra];
      partes.forEach((parte, i) => {
        if (atual === "") atual = parte;
        else if (i === 0 && medir(`${atual} ${parte}`) <= largura) atual = `${atual} ${parte}`;
        else {
          linhas.push(atual);
          atual = parte;
        }
      });
    }
    linhas.push(atual);
  }
  return linhas;
}

/**
 * Número que não cabe vira "####" do tamanho que cabe, como no Excel. `tolerancia` evita "####" falso quando a
 * fonte do arquivo (Calibri) não está instalada e a de reserva é um pouco mais larga.
 */
export function textoDeNumero(medir: Medir, texto: string, largura: number, tolerancia = 1.15): string {
  if (medir(texto) <= largura * tolerancia) return texto;
  const hash = medir("#") || 1;
  return "#".repeat(Math.max(1, Math.floor(largura / hash)));
}
