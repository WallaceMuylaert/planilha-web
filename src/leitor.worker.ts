/** Roda dentro do Worker: lê o arquivo longe da tela, para a página não travar. */
import { lerArquivo, type OpcoesArquivo } from "./arquivo";

interface Pedido {
  bytes: Uint8Array;
  opcoes: OpcoesArquivo;
}
const eu = self as unknown as { postMessage(m: unknown): void; onmessage: ((e: { data: Pedido }) => void) | null };

eu.onmessage = (e) => {
  try {
    eu.postMessage({ planilha: lerArquivo(e.data.bytes, e.data.opcoes) });
  } catch (erro) {
    eu.postMessage({ erro: erro instanceof Error ? erro.message : String(erro) });
  }
};
