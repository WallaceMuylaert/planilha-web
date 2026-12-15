/// <reference types="vite/client" />
import { VisualizadorPlanilha, lerXlsx, type OpcaoTema } from "../src/index";

const grade = document.getElementById("grade")!;
const params = new URLSearchParams(location.search);
const v = new VisualizadorPlanilha(grade, {
  faixa: params.get("faixa") !== "0",
  editavel: params.get("editar") !== "0",
  nomeDoArquivo: "planilha.xlsx",
  tema: (params.get("tema") as OpcaoTema | null) ?? "auto",
});

async function abrirArquivo(f: File): Promise<void> {
  try {
    await v.abrir(await f.arrayBuffer());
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
v.mostrarCarregando("Baixando o exemplo…");
fetch(`${import.meta.env.BASE_URL}vendas.xlsx`)
  .then((r) => r.arrayBuffer())
  .then((b) => v.abrir(b))
  .catch(() => v.ocultarCarregando());

// Gancho para o teste automático no navegador (tests/e2e/navegador.mjs). Só com ?teste=1.
if (params.get("teste") === "1") Object.assign(window, { __v: v, __lib: { lerXlsx } });
