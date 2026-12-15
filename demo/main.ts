/// <reference types="vite/client" />
import { VisualizadorPlanilha } from "../src/index";

const grade = document.getElementById("grade")!;
const v = new VisualizadorPlanilha(grade);

async function abrirArquivo(f: File): Promise<void> {
  try {
    v.abrir(await f.arrayBuffer());
  } catch (e) {
    alert(`Não foi possível abrir "${f.name}": ${e instanceof Error ? e.message : String(e)}`);
  }
}

document.getElementById("arquivo")!.addEventListener("change", (e) => {
  const f = (e.target as HTMLInputElement).files?.[0];
  if (f) void abrirArquivo(f);
});

document.getElementById("exemplo")!.addEventListener("click", async () => {
  const r = await fetch(`${import.meta.env.BASE_URL}vendas.xlsx`);
  v.abrir(await r.arrayBuffer());
});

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
document.getElementById("exemplo")!.click();
