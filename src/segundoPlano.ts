import { lerArquivo, type OpcoesArquivo } from "./arquivo";
import type { Planilha } from "./model";

/** Arquivos menores que isto abrem na hora: criar o Worker custaria mais que a leitura. */
export const TAMANHO_MINIMO_PARA_SEGUNDO_PLANO = 256 * 1024;

/**
 * Lê o arquivo num Worker (a página continua respondendo, com a tela de carregamento animada).
 * Sem Worker (Node, testes, navegador antigo) ou se ele falhar ao iniciar, lê na própria página.
 * Erro do arquivo (formato inválido, corrompido) é o mesmo nos dois caminhos.
 */
export async function lerEmSegundoPlano(bytes: Uint8Array, opcoes: OpcoesArquivo = {}): Promise<Planilha> {
  // só dados vão para o Worker: o objeto de opções da tela pode ter funções, que não atravessam
  const dados: OpcoesArquivo = {
    ...(opcoes.regiao ? { regiao: opcoes.regiao } : {}),
    ...(opcoes.maxCelulas !== undefined ? { maxCelulas: opcoes.maxCelulas } : {}),
    ...(opcoes.nome ? { nome: opcoes.nome } : {}),
  };
  if (typeof Worker === "undefined" || bytes.length < TAMANHO_MINIMO_PARA_SEGUNDO_PLANO) return lerArquivo(bytes, dados);
  let w: Worker;
  try {
    w = new Worker(new URL("./leitor.worker.ts", import.meta.url), { type: "module" });
  } catch {
    return lerArquivo(bytes, dados);
  }
  return new Promise<Planilha>((resolve, reject) => {
    const fim = (): void => w.terminate();
    w.onmessage = (e: MessageEvent<{ planilha?: Planilha; erro?: string }>) => {
      fim();
      if (e.data.planilha) resolve(e.data.planilha);
      else reject(new Error(e.data.erro ?? "Não foi possível ler o arquivo."));
    };
    // o Worker não subiu (arquivo não encontrado, CSP...): lê aqui mesmo
    w.onerror = (e) => {
      e.preventDefault();
      fim();
      try {
        resolve(lerArquivo(bytes, dados));
      } catch (erro) {
        reject(erro);
      }
    };
    w.postMessage({ bytes, opcoes: dados });
  });
}
