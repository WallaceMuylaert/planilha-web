/// <reference types="vite/client" />
import { VisualizadorPlanilha } from "../src/index";

const grade = document.getElementById("grade")!;
const v = new VisualizadorPlanilha(grade, { faixa: new URLSearchParams(location.search).get("faixa") !== "0" });

async function abrirArquivo(f: File): Promise<void> {
  try {
    v.abrir(await f.arrayBuffer());
  } catch (e) {
    alert(`Não foi possível abrir "${f.name}": ${e instanceof Error ? e.message : String(e)}`);
  }
}

grade.addEventListener("dragover", (e) => {
  e.preventDefault();
  grade.classList.add("arrastando");
});
grade.addEventListener("dragleave", () => grade.classList.remove("arrastando"));
grade.addEventListener("drop", (e) => {
  e.preventDefault();
  grade.classList.remove("arrastando");
  const f = e.dataTransfer?.files[0];
  if (f) void abrirArquivo(f);
});

// Já abre com o exemplo para a página não nascer vazia.
void fetch(`${import.meta.env.BASE_URL}vendas.xlsx`)
  .then((r) => r.arrayBuffer())
  .then((b) => v.abrir(b));
