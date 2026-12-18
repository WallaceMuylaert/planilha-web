/** Gera .xls (BIFF8 em arquivo composto OLE) para os testes: não há Excel aqui para criar arquivos reais. */

const u16 = (n: number): number[] => [n & 255, (n >> 8) & 255];
const u32 = (n: number): number[] => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
const f64 = (n: number): number[] => [...new Uint8Array(new Float64Array([n]).buffer)];
export const rec = (tipo: number, dados: number[]): number[] => [...u16(tipo), ...u16(dados.length), ...dados];
const texto16 = (s: string, largo = false): number[] => [...u16(s.length), largo ? 1 : 0, ...[...s].flatMap((c) => (largo ? u16(c.charCodeAt(0)) : [c.charCodeAt(0)]))];
const texto8 = (s: string): number[] => [s.length, 0, ...[...s].map((c) => c.charCodeAt(0))];
const celula = (l: number, c: number, xf: number): number[] => [...u16(l), ...u16(c), ...u16(xf)];
const rkInt = (n: number): number => ((n << 2) | 2) >>> 0;

export function workbookDeTeste(): Uint8Array {
  const fonte = (nome: string, negrito = false, cor = 0x7fff, italico = false): number[] => rec(0x0031, [...u16(200), ...u16(italico ? 2 : 0), ...u16(cor), ...u16(negrito ? 700 : 400), ...u16(0), 0, 0, 0, 0, ...texto8(nome)]);
  const xf = (ifnt: number, ifmt: number, al = 0x20, b1 = 0, b2 = 0, cores = 0x20c0): number[] => rec(0x00e0, [...u16(ifnt), ...u16(ifmt), ...u16(1), al, 0, 0, 0, ...u32(b1), ...u32(b2), ...u16(cores)]);
  // SST com um texto longo partido entre o registro e um CONTINUE (a continuação vem em 16 bits)
  const longo = "Procuradoria Geral do Estado — texto que atravessa o CONTINUE";
  const corte = 20;
  const sstInicio = [...u32(4), ...u32(3), ...texto16("Nome"), ...texto16("Ação"), ...u16(longo.length), 0, ...[...longo.slice(0, corte)].map((c) => c.charCodeAt(0))];
  const sstResto = [1, ...[...longo.slice(corte)].flatMap((c) => u16(c.charCodeAt(0)))];
  const globais = (pos1: number, pos2: number): number[] => [
    ...rec(0x0809, [...u16(0x0600), ...u16(0x0005), ...u16(0), ...u16(1997), ...u32(0), ...u32(0)]),
    ...fonte("Arial"), ...fonte("Arial"), ...fonte("Arial"), ...fonte("Arial"), ...fonte("Verdana", true, 10, true),
    ...rec(0x041e, [...u16(164), ...texto16("0.0%")]),
    ...xf(0, 0),
    ...xf(5, 0, 0x22 | 0x08, 0, (1 << 26) >>> 0, 13), // negrito, vermelho, centro, quebra, fundo amarelo
    ...xf(0, 164),
    ...xf(0, 14),
    ...xf(0, 0, 0x20, (1 | (2 << 12) | (8 << 16)) >>> 0, (12 << 7) >>> 0), // borda fina à esquerda, média embaixo
    ...rec(0x00fc, sstInicio), ...rec(0x003c, sstResto),
    ...rec(0x0085, [...u32(pos1), 0, 0, ...texto8("Dados")]),
    ...rec(0x0085, [...u32(pos2), 1, 0, ...texto8("Oculta")]),
    ...rec(0x000a, []),
  ];
  const aba1 = [
    ...rec(0x0809, [...u16(0x0600), ...u16(0x0010), ...u16(0), ...u16(1997), ...u32(0), ...u32(0)]),
    ...rec(0x0055, u16(10)),
    ...rec(0x007d, [...u16(0), ...u16(0), ...u16(20 * 256), ...u16(0), ...u16(0), ...u16(0)]),
    ...rec(0x007d, [...u16(5), ...u16(5), ...u16(8 * 256), ...u16(0), ...u16(1), ...u16(0)]),
    ...rec(0x0208, [...u16(1), ...u16(0), ...u16(5), ...u16(600), ...u16(0), ...u16(0), ...u32(0x40)]),
    ...rec(0x0208, [...u16(9), ...u16(0), ...u16(1), ...u16(300), ...u16(0), ...u16(0), ...u32(0x60)]),
    ...rec(0x00fd, [...celula(0, 0, 1), ...u32(0)]),
    ...rec(0x00fd, [...celula(1, 0, 0), ...u32(1)]),
    ...rec(0x00fd, [...celula(2, 0, 0), ...u32(2)]),
    ...rec(0x0203, [...celula(0, 1, 0), ...f64(1234.5)]),
    ...rec(0x027e, [...celula(1, 1, 0), ...u32(rkInt(-42))]),
    ...rec(0x027e, [...celula(2, 1, 0), ...u32(((1234 << 2) | 3) >>> 0)]), // 12,34
    ...rec(0x00bd, [...u16(3), ...u16(0), ...u16(0), ...u32(rkInt(1)), ...u16(2), ...u32(rkInt(1)), ...u16(3), ...u32(rkInt(46000)), ...u16(2)]),
    ...rec(0x0205, [...celula(4, 0, 0), 1, 0]),
    ...rec(0x0205, [...celula(4, 1, 0), 0x07, 1]),
    ...rec(0x0006, [...celula(5, 0, 0), ...f64(99), ...u16(0), ...u32(0), ...u16(0)]),
    ...rec(0x0006, [...celula(5, 1, 0), 0, 0, 0, 0, 0, 0, 0xff, 0xff, ...u16(0), ...u32(0), ...u16(0)]),
    ...rec(0x0207, texto16("resultado")),
    ...rec(0x0204, [...celula(6, 0, 0), ...texto16("Olá ✓", true)]),
    ...rec(0x0201, celula(7, 0, 4)),
    ...rec(0x0201, celula(7, 1, 0)),
    ...rec(0x00e5, [...u16(1), ...u16(8), ...u16(8), ...u16(0), ...u16(2)]),
    ...rec(0x023e, [...u16(0x08 | 0x02), ...u16(0), ...u16(0), ...u32(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0)]),
    ...rec(0x0041, [...u16(1), ...u16(1), ...u16(1), ...u16(1), 3, 0]),
    ...rec(0x000a, []),
  ];
  const aba2 = [...rec(0x0809, [...u16(0x0600), ...u16(0x0010), ...u16(0), ...u16(1997), ...u32(0), ...u32(0)]), ...rec(0x00fd, [...celula(0, 0, 0), ...u32(0)]), ...rec(0x000a, [])];
  const tamGlobais = globais(0, 0).length;
  return new Uint8Array([...globais(tamGlobais, tamGlobais + aba1.length), ...aba1, ...aba2]);
}

/** Fórmulas BIFF8: `celulas` são registros já montados da aba "Dados"; a aba "Outra" tem 9 em A1. */
export const biff = { u16, u32, f64, celula, texto16 };
export function workbookComFormulas(celulas: number[][], nomes: number[][] = []): Uint8Array {
  const fonte = rec(0x0031, [...u16(200), ...u16(0), ...u16(0x7fff), ...u16(400), ...u16(0), 0, 0, 0, 0, ...texto8("Arial")]);
  const globais = (pos1: number, pos2: number): number[] => [
    ...rec(0x0809, [...u16(0x0600), ...u16(0x0005), ...u16(0), ...u16(1997), ...u32(0), ...u32(0)]),
    ...fonte, ...fonte, ...fonte, ...fonte, ...fonte,
    ...rec(0x00e0, [...u16(0), ...u16(0), ...u16(1), 0x20, 0, 0, 0, ...u32(0), ...u32(0), ...u16(0x20c0)]),
    ...rec(0x01ae, [...u16(2), ...u16(0x0401)]),
    ...rec(0x0017, [...u16(2), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u16(1), ...u16(1)]),
    ...nomes.flat(),
    ...rec(0x0085, [...u32(pos1), 0, 0, ...texto8("Dados")]),
    ...rec(0x0085, [...u32(pos2), 0, 0, ...texto8("Minha aba")]),
    ...rec(0x000a, []),
  ];
  const bof = rec(0x0809, [...u16(0x0600), ...u16(0x0010), ...u16(0), ...u16(1997), ...u32(0), ...u32(0)]);
  const aba1 = [...bof, ...celulas.flat(), ...rec(0x000a, [])];
  const aba2 = [...bof, ...rec(0x0203, [...celula(0, 0, 0), ...f64(9)]), ...rec(0x000a, [])];
  const tam = globais(0, 0).length;
  return new Uint8Array([...globais(tam, tam + aba1.length), ...aba1, ...aba2]);
}

/** Embrulha um fluxo "Workbook" num arquivo composto. `mini`: fluxo pequeno, guardado no mini-fluxo (como em .xls pequenos). */
export function ole(fluxo: Uint8Array, mini = false): Uint8Array {
  const S = 512;
  const FREE = 0xffffffff, END = 0xfffffffe, FATSECT = 0xfffffffd;
  const setores: Uint8Array[] = [];
  const fat: number[] = [FATSECT, END];
  const dir = new Uint8Array(S);
  const entrada = (i: number, nome: string, tipo: number, inicio: number, tamanho: number, filho = FREE): void => {
    const o = i * 128;
    [...nome].forEach((c, k) => dir.set(u16(c.charCodeAt(0)), o + k * 2));
    dir.set(u16((nome.length + 1) * 2), o + 64);
    dir[o + 66] = tipo;
    dir[o + 67] = 1;
    dir.set(u32(FREE), o + 68);
    dir.set(u32(FREE), o + 72);
    dir.set(u32(filho), o + 76);
    dir.set(u32(inicio), o + 116);
    dir.set(u32(tamanho), o + 120);
  };
  let primeiroMiniFat = END;
  let numMiniFat = 0;
  const encadear = (dados: Uint8Array): number => {
    const n = Math.max(1, Math.ceil(dados.length / S));
    const inicio = 2 + setores.length;
    for (let k = 0; k < n; k++) {
      const s = new Uint8Array(S);
      s.set(dados.subarray(k * S, (k + 1) * S));
      setores.push(s);
      fat.push(k === n - 1 ? END : inicio + k + 1);
    }
    return inicio;
  };
  if (mini) {
    const n = Math.ceil(fluxo.length / 64);
    const miniFat = new Uint8Array(S).fill(0xff);
    for (let k = 0; k < n; k++) miniFat.set(u32(k === n - 1 ? END : k + 1), k * 4);
    primeiroMiniFat = encadear(miniFat);
    numMiniFat = 1;
    const container = new Uint8Array(n * 64);
    container.set(fluxo);
    const raiz = encadear(container);
    entrada(0, "Root Entry", 5, raiz, container.length, 1);
    entrada(1, "Workbook", 2, 0, fluxo.length);
  } else {
    const dados = new Uint8Array(Math.max(fluxo.length, 4096));
    dados.set(fluxo);
    const inicio = encadear(dados);
    entrada(0, "Root Entry", 5, END, 0, 1);
    entrada(1, "Workbook", 2, inicio, dados.length);
  }
  const fatSetor = new Uint8Array(S).fill(0xff);
  fat.forEach((v, i) => fatSetor.set(u32(v), i * 4));
  const cab = new Uint8Array(S).fill(0);
  cab.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  cab.set(u16(0x3e), 0x18);
  cab.set(u16(3), 0x1a);
  cab.set(u16(0xfffe), 0x1c);
  cab.set(u16(9), 0x1e);
  cab.set(u16(6), 0x20);
  cab.set(u32(1), 0x2c);
  cab.set(u32(1), 0x30);
  cab.set(u32(4096), 0x38);
  cab.set(u32(primeiroMiniFat), 0x3c);
  cab.set(u32(numMiniFat), 0x40);
  cab.set(u32(END), 0x44);
  for (let i = 0; i < 109; i++) cab.set(u32(i === 0 ? 0 : FREE), 0x4c + i * 4);
  const partes = [cab, fatSetor, dir, ...setores];
  const saida = new Uint8Array(partes.length * S);
  partes.forEach((p, i) => saida.set(p, i * S));
  return saida;
}
