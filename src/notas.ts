import { chave, type Comentario, type Link } from "./model";
import { attr, decodificar, els, primeiro, textoT } from "./xml";

/** Notas (comments + desenho VML que o Excel exige para mostrá-las) e hiperlinks do .xlsx. */

const escaparXml = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const col = (c: number): string => {
  let s = "";
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const ref = (k: string): string => {
  const [l, c] = k.split(",").map(Number) as [number, number];
  return `${col(c)}${l + 1}`;
};

/** Lê xl/commentsN.xml. `lerRef` converte "B3" em {l, c}. */
export function lerComentarios(xml: string, lerRef: (r: string) => { l: number; c: number }): Map<string, Comentario> {
  const autores = els(primeiro(xml, "authors")?.miolo ?? "", "author").map((a) => decodificar(a.miolo));
  const m = new Map<string, Comentario>();
  for (const e of els(primeiro(xml, "commentList")?.miolo ?? "", "comment")) {
    const r = attr(e, "ref");
    if (!r) continue;
    const autor = autores[Number(attr(e, "authorId") ?? 0)] ?? "";
    let texto = textoT(primeiro(e.miolo, "text")?.miolo ?? "");
    // comentário "moderno" (em conversa): o Excel grava uma versão antiga com um aviso antes do texto
    const conversa = /^\[Threaded comment\][\s\S]*?\n(?:Comment|Comentário):\s*\n\s*([\s\S]*)$/.exec(texto);
    if (conversa) texto = conversa[1]!.replace(/\n\s*(?:Reply|Resposta):\s*\n\s*/g, "\n— ").trim();
    // a nota clássica começa com "Autor:" em negrito
    else if (autor && texto.startsWith(`${autor}:`)) texto = texto.slice(autor.length + 1).replace(/^\s*\n/, "");
    const { l, c } = lerRef(r.split(":")[0]!);
    m.set(chave(l, c), { autor, texto });
  }
  return m;
}

export function xmlComentarios(m: Map<string, Comentario>): string {
  const autores = [...new Set([...m.values()].map((x) => x.autor))];
  const itens = [...m].map(([k, x]) => {
    const nome = x.autor ? `<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${escaparXml(x.autor)}:\n</t></r>` : "";
    return `<comment ref="${ref(k)}" authorId="${autores.indexOf(x.autor)}"><text>${nome}<r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${escaparXml(x.texto)}</t></r></text></comment>`;
  });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>${autores.map((a) => `<author>${escaparXml(a)}</author>`).join("")}</authors><commentList>${itens.join("")}</commentList></comments>`;
}

/** Desenho VML das notas (sem ele o Excel não mostra a caixinha). `idAba`: 1, 2, 3... único no arquivo. */
export function xmlVmlDasNotas(m: Map<string, Comentario>, idAba: number): string {
  const formas = [...m.keys()].map((k, i) => {
    const [l, c] = k.split(",").map(Number) as [number, number];
    return `<v:shape id="_x0000_s${idAba * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${Math.max(0, l - 1)}, 10, ${c + 3}, 15, ${l + 3}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${l}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
  });
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idAba}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${formas.join("")}</xml>`;
}

/** Lê os hiperlinks da aba. `alvoDoRel`: destino de um r:id nas relações da aba. */
export function lerLinks(xmlAba: string, alvoDoRel: (id: string) => string | null, lerIntervalo: (r: string) => { l1: number; c1: number; l2: number; c2: number }): Map<string, Link> {
  const m = new Map<string, Link>();
  for (const e of els(primeiro(xmlAba, "hyperlinks")?.miolo ?? "", "hyperlink")) {
    const r = attr(e, "ref");
    if (!r) continue;
    const id = attr(e, "id");
    let url = id ? alvoDoRel(id) : null;
    let local = attr(e, "location");
    // alguns programas gravam o destino interno como "#Aba!A1" na relação externa
    if (url?.startsWith("#")) {
      local = url.slice(1);
      url = null;
    }
    const dica = attr(e, "tooltip");
    if (!url && !local) continue;
    const link: Link = {};
    if (url) link.url = url + (local ? `#${local}` : "");
    else if (local) link.local = local;
    if (dica) link.dica = dica;
    const i = lerIntervalo(r);
    // um link pode cobrir várias células: guarda em todas (limitado, para não estourar)
    for (let l = i.l1; l <= Math.min(i.l2, i.l1 + 999); l++) for (let c = i.c1; c <= Math.min(i.c2, i.c1 + 99); c++) m.set(chave(l, c), link);
  }
  return m;
}

/** XML dos links e as relações externas que eles pedem (ids a partir de `primeiroId`). */
export function xmlLinks(m: Map<string, Link>, primeiroId: number): { xml: string; rels: string[] } {
  if (!m.size) return { xml: "", rels: [] };
  const rels: string[] = [];
  const itens = [...m].map(([k, x]) => {
    const dica = x.dica ? ` tooltip="${escaparXml(x.dica)}"` : "";
    if (x.url) {
      const id = `rId${primeiroId + rels.length}`;
      rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escaparXml(x.url)}" TargetMode="External"/>`);
      return `<hyperlink ref="${ref(k)}" r:id="${id}"${dica}/>`;
    }
    return `<hyperlink ref="${ref(k)}" location="${escaparXml(x.local ?? "")}" display="${escaparXml(x.local ?? "")}"${dica}/>`;
  });
  return { xml: `<hyperlinks>${itens.join("")}</hyperlinks>`, rels };
}

/**
 * Endereço que pode ser aberto: só http(s), mailto e tel. Um link "javascript:" ou "file:" de um arquivo
 * recebido executaria código ou abriria arquivos do computador: esses ficam bloqueados.
 * Endereço sem esquema ("www.pge.rj.gov.br") ganha https://.
 */
export function urlSegura(url: string): string | null {
  const u = url.trim();
  if (!u) return null;
  if (/^(https?:\/\/|mailto:|tel:)/i.test(u)) return u;
  if (/^[a-z][a-z0-9+.-]*:/i.test(u)) return null;
  if (/^[\w-]+(\.[\w-]+)+(\/|$|\?|#|:)/.test(u)) return `https://${u}`;
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(u)) return `mailto:${u}`;
  return null;
}

/** "Aba!B3" ou "'Minha aba'!B3" → nome da aba e referência. */
export function destinoLocal(local: string): { aba: string | null; ref: string } {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(local.replace(/\$/g, ""));
  if (!m) return { aba: null, ref: local.replace(/\$/g, "") };
  return { aba: (m[1] ?? m[2] ?? "").replace(/''/g, "'"), ref: m[3]! };
}
