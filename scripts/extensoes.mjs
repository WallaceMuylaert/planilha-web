// O tsc não completa a extensão dos imports relativos; sem ".js" o Node (e o TS em modo nodenext) não os resolve.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";

const pasta = new URL("../dist/", import.meta.url);
for (const nome of readdirSync(pasta)) {
  if (!nome.endsWith(".js") && !nome.endsWith(".d.ts")) continue;
  const arquivo = new URL(nome, pasta);
  const texto = readFileSync(arquivo, "utf8");
  const novo = texto.replaceAll('"./leitor.worker.ts"', '"./leitor.worker.js"').replace(/((?:\bfrom\s*|\bimport\s*\(\s*|\bimport\s+)["'])(\.{1,2}\/[^"']+?)(["'])/g, (tudo, antes, caminho, depois) => (caminho.endsWith(".js") ? tudo : `${antes}${caminho}.js${depois}`));
  if (novo !== texto) writeFileSync(arquivo, novo);
}
