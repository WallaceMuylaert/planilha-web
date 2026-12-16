import { ancoraDePosicao, PALETA, posicaoAbsoluta } from "./grafico";
import type { Aba, Flutuante, Grafico, SerieGrafico } from "./model";

/** Gravação dos gráficos: um drawing por aba (com as âncoras) e um chart por gráfico. */

const EMU = 9525;
const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const NS_C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const semHex = (c: string): string => c.replace("#", "").toUpperCase().padStart(6, "0").slice(0, 6);

function xmlSerie(g: Grafico, s: SerieGrafico, i: number): string {
  const cor = semHex(s.cor ?? PALETA[i % PALETA.length]!);
  const tx = s.nomeRef ? `<c:tx><c:strRef><c:f>${X(s.nomeRef)}</c:f></c:strRef></c:tx>` : s.nome ? `<c:tx><c:v>${X(s.nome)}</c:v></c:tx>` : "";
  const preenchimento = `<a:solidFill><a:srgbClr val="${cor}"/></a:solidFill>`;
  const sp = g.tipo === "linha" || g.tipo === "dispersao" ? `<c:spPr><a:ln w="28575" cap="rnd">${preenchimento}<a:round/></a:ln></c:spPr>` : `<c:spPr>${preenchimento}</c:spPr>`;
  const cabeca = `<c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}`;
  const val = `<c:val><c:numRef><c:f>${X(s.valores)}</c:f></c:numRef></c:val>`;
  const cat = s.categorias ? `<c:cat><c:strRef><c:f>${X(s.categorias)}</c:f></c:strRef></c:cat>` : "";
  if (g.tipo === "dispersao") {
    const xv = s.x ? `<c:xVal><c:numRef><c:f>${X(s.x)}</c:f></c:numRef></c:xVal>` : "";
    return `<c:ser>${cabeca}<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>${xv}<c:yVal><c:numRef><c:f>${X(s.valores)}</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser>`;
  }
  if (g.tipo === "linha") return `<c:ser>${cabeca}<c:marker><c:symbol val="none"/></c:marker>${cat}${val}<c:smooth val="0"/></c:ser>`;
  if (g.tipo === "pizza") return `<c:ser>${cabeca}${cat}${val}</c:ser>`;
  if (g.tipo === "area") return `<c:ser>${cabeca}${cat}${val}</c:ser>`;
  return `<c:ser>${cabeca}<c:invertIfNegative val="0"/>${cat}${val}</c:ser>`;
}

const eixoCat = (pos: string): string =>
  `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
const eixoVal = (id: number, cruza: number, pos: string, grade = true): string =>
  `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${grade ? "<c:majorGridlines/>" : ""}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cruza}"/><c:crosses val="autoZero"/><c:crossBetween val="${grade ? "between" : "midCat"}"/></c:valAx>`;

/** XML de um gráfico. Se veio de um arquivo e não depende de partes extras, grava como veio (preserva o estilo do Excel). */
export function xmlDoGrafico(g: Grafico): string {
  if (g.xmlOriginal && !/\sr:id="/.test(g.xmlOriginal)) return g.xmlOriginal;
  const series = g.series.map((s, i) => xmlSerie(g, s, i)).join("");
  let plot: string;
  switch (g.tipo) {
    case "coluna":
    case "barra":
      plot = `<c:barChart><c:barDir val="${g.tipo === "barra" ? "bar" : "col"}"/><c:grouping val="${g.empilhado ? "stacked" : "clustered"}"/><c:varyColors val="0"/>${series}<c:gapWidth val="150"/>${g.empilhado ? '<c:overlap val="100"/>' : ""}<c:axId val="111"/><c:axId val="222"/></c:barChart>${eixoCat(g.tipo === "barra" ? "l" : "b")}${eixoVal(222, 111, g.tipo === "barra" ? "b" : "l")}`;
      break;
    case "linha":
      plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart>${eixoCat("b")}${eixoVal(222, 111, "l")}`;
      break;
    case "area":
      plot = `<c:areaChart><c:grouping val="${g.empilhado ? "stacked" : "standard"}"/><c:varyColors val="0"/>${series}<c:axId val="111"/><c:axId val="222"/></c:areaChart>${eixoCat("b")}${eixoVal(222, 111, "l")}`;
      break;
    case "pizza":
      plot = `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`;
      break;
    case "dispersao":
      plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}<c:axId val="111"/><c:axId val="222"/></c:scatterChart>${eixoVal(111, 222, "b", false)}${eixoVal(222, 111, "l")}`;
      break;
  }
  const titulo = g.titulo ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${X(g.titulo)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : "";
  const legenda = g.legenda ? `<c:legend><c:legendPos val="${g.legenda}"/><c:overlay val="0"/></c:legend>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${NS_C}><c:roundedCorners val="0"/><c:chart>${titulo}<c:autoTitleDeleted val="${g.titulo ? 0 : 1}"/><c:plotArea><c:layout/>${plot}</c:plotArea>${legenda}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

/** XML do drawing de uma aba. O i-ésimo objeto (gráfico ou imagem) usa o relacionamento rId{i+1}. */
export function xmlDoDesenho(aba: Aba, objetos: Flutuante[]): string {
  const ancoras = objetos.map((g, i) => {
    const p = posicaoAbsoluta(aba, g);
    const a = ancoraDePosicao(aba, p.x, p.y);
    const e = (n: number): number => Math.max(0, Math.round(n * EMU));
    const corpo =
      g.tipo === "imagem"
        ? `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="${X(g.nome ?? `Imagem ${i + 1}`)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(g.largura)}" cy="${e(g.altura)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`
        : `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Gráfico ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
    return `<xdr:oneCellAnchor><xdr:from><xdr:col>${a.c}</xdr:col><xdr:colOff>${e(a.dx)}</xdr:colOff><xdr:row>${a.l}</xdr:row><xdr:rowOff>${e(a.dy)}</xdr:rowOff></xdr:from><xdr:ext cx="${e(g.largura)}" cy="${e(g.altura)}"/>${corpo}<xdr:clientData/></xdr:oneCellAnchor>`;
  });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${ancoras.join("")}</xdr:wsDr>`;
}
