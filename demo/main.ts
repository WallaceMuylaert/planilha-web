import { VisualizadorPlanilha } from "../src/index";

const v = new VisualizadorPlanilha(document.getElementById("grade")!);
document.getElementById("arquivo")!.addEventListener("change", async (e) => {
  const f = (e.target as HTMLInputElement).files?.[0];
  if (f) v.abrir(await f.arrayBuffer());
});
