import { strToU8, zipSync } from "fflate";

/** .xlsx mínimo, montado à mão, para testar o leitor sem arquivo binário no repositório. */
export function xlsxDeTeste(): Uint8Array {
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  return zipSync({
    "xl/workbook.xml": strToU8(`<workbook ${ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Vendas" sheetId="1" r:id="rId1"/><sheet name="Oculta" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>`),
    "xl/sharedStrings.xml": strToU8(`<sst ${ns}><si><t>Região</t></si><si><r><t>Total </t></r><r><t>geral</t></r></si></sst>`),
    "xl/styles.xml": strToU8(`<styleSheet ${ns}>
      <numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;R$&quot; #,##0.00"/></numFmts>
      <fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="14"/><color rgb="FFFF0000"/><name val="Arial"/></font><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font></fonts>
      <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill></fills>
      <borders count="2"><border><left/><right/><top/><bottom/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FF000000"/></bottom></border></borders>
      <cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0"/><xf numFmtId="164" fontId="1" fillId="2" borderId="1"><alignment horizontal="center" wrapText="1"/></xf><xf numFmtId="9" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0"/></cellXfs>
    </styleSheet>`),
    "xl/worksheets/sheet1.xml": strToU8(`<worksheet ${ns}>
      <sheetViews><sheetView showGridLines="0"><pane xSplit="1" ySplit="1" state="frozen"/></sheetView></sheetViews>
      <sheetFormatPr defaultRowHeight="15"/>
      <cols><col min="1" max="2" width="20" customWidth="1"/></cols>
      <sheetData>
        <row r="1" ht="30" customHeight="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>45292</v></c><c r="D1" s="2"><v>1234.5</v></c></row>
        <row r="3"><c r="A3" t="s"><v>1</v></c><c r="B3" s="3"><v>0.25</v></c><c r="C3" t="str"><f>A1</f><v>ok</v></c><c r="D3" t="e"><v>#DIV/0!</v></c></row>
      </sheetData>
      <mergeCells count="1"><mergeCell ref="A5:C6"/></mergeCells>
    </worksheet>`),
    "xl/worksheets/sheet2.xml": strToU8(`<worksheet ${ns}><sheetData/></worksheet>`),
  });
}
