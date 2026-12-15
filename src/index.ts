export { VisualizadorPlanilha, type OpcoesVisualizador } from "./viewer";
export { limitarZoom, proximoZoom } from "./zoom";
export { divisaProxima, tamanhoArrastado, larguraIdeal } from "./redimensionar";
export { lerXlsx, indiceParaColuna, colunaParaIndice, lerReferencia, type OpcoesLeitura } from "./xlsx";
export { formatarValor, PT_BR, EN_US, type Regiao } from "./numfmt";
export type { Planilha, Aba, Celula, Estilo } from "./model";
export { TEMAS, resolverTema, corContraste, type Tema, type NomeTema, type OpcaoTema } from "./tema";
export type { OpcoesCarregando } from "./carregando";
