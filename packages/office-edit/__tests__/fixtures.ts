import { findOfficeTools } from "@vatsonai/office-render";
import { newEntry, writeEntries } from "../src/zip";
import { OfficePackage } from "../src/package";

// Hand-written OOXML in the shapes desktop Office writes: shared formulas,
// merged cells, defined names, tables, comments and a calc chain in a
// workbook; split runs, placeholders cut across runs, headers and numbered
// lists in a document; typed layouts with placeholders, notes and a native
// chart in a deck.

export const tools = findOfficeTools();

export function zipOf(files: Record<string, string | Uint8Array>): Uint8Array {
  const enc = new TextEncoder();
  return writeEntries(Object.entries(files).map(([name, c]) => newEntry(name, typeof c === "string" ? enc.encode(c) : c)));
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = (list: [string, string, string][]) =>
  `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join("")}</Relationships>`;

// Workbook ------------------------------------------------------------------------

export function handWorkbook(): Uint8Array {
  const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  return zipOf({
    "[Content_Types].xml": `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`,
    "_rels/.rels": rels([
      ["rId1", "officeDocument", "xl/workbook.xml"],
      ["rId2", "extended-properties", "docProps/app.xml"],
    ]),
    "docProps/app.xml": `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>Data</vt:lpstr><vt:lpstr>Summary</vt:lpstr></vt:vector></TitlesOfParts></Properties>`,
    "xl/workbook.xml": `${XML}<workbook xmlns="${S}" xmlns:r="${REL}"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Summary" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Rate">Data!$E$1</definedName><definedName name="Sales">Data!$B$3:$B$6</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$D$7</definedName></definedNames><calcPr calcId="191029"/></workbook>`,
    "xl/_rels/workbook.xml.rels": rels([
      ["rId1", "worksheet", "worksheets/sheet1.xml"],
      ["rId2", "worksheet", "worksheets/sheet2.xml"],
      ["rId3", "styles", "styles.xml"],
      ["rId4", "sharedStrings", "sharedStrings.xml"],
      ["rId5", "calcChain", "calcChain.xml"],
    ]),
    "xl/styles.xml": `${XML}<styleSheet xmlns="${S}"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font></dxf></dxfs></styleSheet>`,
    // Region | Sales | Cost | Margin, rows 3-6, total row 7; title merged A1:C1.
    "xl/sharedStrings.xml": `${XML}<sst xmlns="${S}" count="10" uniqueCount="9"><si><t>Regional sales</t></si><si><t>Region</t></si><si><t>Sales</t></si><si><t>Cost</t></si><si><t>Margin</t></si><si><t>North</t></si><si><r><t>So</t></r><r><rPr><b/></rPr><t>uth</t></r></si><si><t>East</t></si><si><t>West</t></si></sst>`,
    "xl/worksheets/sheet1.xml": `${XML}<worksheet xmlns="${S}" xmlns:r="${REL}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac"><dimension ref="A1:E8"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"><selection activeCell="B4" sqref="B4"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="1" width="14" customWidth="1"/></cols><sheetData>
<row r="1" spans="1:5"><c r="A1" s="1" t="s"><v>0</v></c><c r="E1"><v>0.1</v></c></row>
<row r="2" spans="1:5"><c r="A2" s="1" t="s"><v>1</v></c><c r="B2" s="1" t="s"><v>2</v></c><c r="C2" s="1" t="s"><v>3</v></c><c r="D2" s="1" t="s"><v>4</v></c></row>
<row r="3" spans="1:5"><c r="A3" t="s"><v>5</v></c><c r="B3" s="2"><v>120</v></c><c r="C3" s="2"><v>80</v></c><c r="D3" s="2"><f t="shared" ref="D3:D6" si="0">B3-C3</f><v>40</v></c></row>
<row r="4" spans="1:5"><c r="A4" t="s"><v>6</v></c><c r="B4" s="2"><v>100</v></c><c r="C4" s="2"><v>70</v></c><c r="D4" s="2"><f t="shared" si="0"/><v>30</v></c></row>
<row r="5" spans="1:5"><c r="A5" t="s"><v>7</v></c><c r="B5" s="2"><v>90</v></c><c r="C5" s="2"><v>60</v></c><c r="D5" s="2"><f t="shared" si="0"/><v>30</v></c></row>
<row r="6" spans="1:5"><c r="A6" t="s"><v>8</v></c><c r="B6" s="2"><v>60</v></c><c r="C6" s="2"><v>50</v></c><c r="D6" s="2"><f t="shared" si="0"/><v>10</v></c></row>
<row r="7" spans="1:5"><c r="B7" s="2"><f>SUM(B3:B6)</f><v>370</v></c><c r="C7" s="2"><f>SUM(C3:C6)</f><v>260</v></c><c r="D7" s="2"><f>SUM(D3:D6)</f><v>110</v></c></row>
<row r="8" spans="1:5"><c r="B8"><f>B7*Rate</f><v>37</v></c></row>
</sheetData><mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells><conditionalFormatting sqref="D3:D6"><cfRule type="expression" dxfId="0" priority="1"><formula>D3&lt;$E$1*B3</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="decimal" allowBlank="1" sqref="B3:B6"><formula1>0</formula1></dataValidation></dataValidations><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><drawing r:id="rId2"/><legacyDrawing r:id="rId3"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
    "xl/worksheets/_rels/sheet1.xml.rels": rels([
      ["rId1", "table", "../tables/table1.xml"],
      ["rId2", "drawing", "../drawings/drawing1.xml"],
      ["rId3", "vmlDrawing", "../drawings/vmlDrawing1.vml"],
      ["rId4", "comments", "../comments1.xml"],
    ]),
    "xl/worksheets/sheet2.xml": `${XML}<worksheet xmlns="${S}" xmlns:r="${REL}"><dimension ref="A1:B3"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Total sales</t></is></c><c r="B1"><f>SUM(Data!B3:B6)</f><v>370</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>West sales</t></is></c><c r="B2"><f>Data!B6</f><v>60</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>Named</t></is></c><c r="B3"><f>SUM(Sales)</f><v>370</v></c></row></sheetData><hyperlinks><hyperlink ref="A2" location="Data!A6" display="West"/></hyperlinks></worksheet>`,
    "xl/calcChain.xml": `${XML}<calcChain xmlns="${S}"><c r="D3" i="1"/><c r="D4" i="1"/><c r="D5" i="1"/><c r="D6" i="1"/><c r="B7" i="1"/><c r="C7" i="1"/><c r="D7" i="1"/><c r="B8" i="1"/><c r="B1" i="2"/><c r="B2" i="2"/><c r="B3" i="2"/></calcChain>`,
    "xl/tables/table1.xml": `${XML}<table xmlns="${S}" id="1" name="Regions" displayName="Regions" ref="A2:D6" totalsRowShown="0"><autoFilter ref="A2:D6"/><tableColumns count="4"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Sales"/><tableColumn id="3" name="Cost"/><tableColumn id="4" name="Margin"><calculatedColumnFormula>B3-C3</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`,
    "xl/comments1.xml": `${XML}<comments xmlns="${S}"><authors><author>Finance</author></authors><commentList><comment ref="B5" authorId="0"><text><r><t>Estimate</t></r></text></comment></commentList></comments>`,
    "xl/drawings/vmlDrawing1.vml": `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;margin-left:107pt;margin-top:60pt;width:108pt;height:59pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, 3, 10, 4, 15, 7, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>`,
    "xl/drawings/drawing1.xml": `${XML}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    "xl/drawings/_rels/drawing1.xml.rels": rels([["rId1", "chart", "../charts/chart1.xml"]]),
    "xl/charts/chart1.xml": `${XML}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f>Data!$A$3:$A$6</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt><c:pt idx="2"><c:v>East</c:v></c:pt><c:pt idx="3"><c:v>West</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$3:$B$6</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>100</c:v></c:pt><c:pt idx="2"><c:v>90</c:v></c:pt><c:pt idx="3"><c:v>60</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`,
  });
}

// Document ------------------------------------------------------------------------

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export function handDocument(): Uint8Array {
  const p = (body: string, style?: string, extra = "") => `<w:p w:rsidR="00A1">${style || extra ? `<w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}${extra}</w:pPr>` : ""}${body}</w:p>`;
  const r = (t: string, rPr = "") => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${t}</w:t></w:r>`;
  const body = [
    p(r("Service agreement"), "Title"),
    p(r("This agreement is between ") + r("{{", "<w:b/>") + r("Client", "<w:b/>") + r(" name}}", "<w:b/>") + r(" and Acme Ltd.")),
    p(r("Scope"), "Heading1"),
    // "monthly report" split across three runs with different formatting.
    p(r("Acme sends a mon") + `<w:proofErr w:type="spellStart"/>` + r("thly re", "<w:i/>") + `<w:proofErr w:type="spellEnd"/>` + r("port by the 5th day.") + `<w:bookmarkStart w:id="0" w:name="scope"/><w:bookmarkEnd w:id="0"/>`),
    p(r("Fees"), "Heading1"),
    p(r("The fee is [[Monthly fee]] per month.")),
    p(r("Payment terms"), "Heading2"),
    p(r("Invoices are due in 30 days.")),
    p(r("Late payment"), "Heading2"),
    p(r("Late invoices carry interest.")),
    p(r("Term"), "Heading1"),
    p(r("First item"), "ListParagraph", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
    p(r("Second item"), "ListParagraph", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
    `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr><w:tc><w:p>${r("Start")}</w:p></w:tc><w:tc><w:p>${r("{{Start date}}")}</w:p></w:tc></w:tr></w:tbl>`,
    p(r("Signed for Acme.")),
  ].join("");
  const styles = `${XML}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="56"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style></w:styles>`;
  const numbering = `${XML}<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  return zipOf({
    "[Content_Types].xml": `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`,
    "_rels/.rels": rels([["rId1", "officeDocument", "word/document.xml"]]),
    "word/_rels/document.xml.rels": rels([
      ["rId1", "styles", "styles.xml"],
      ["rId2", "numbering", "numbering.xml"],
      ["rId3", "header", "header1.xml"],
    ]),
    "word/document.xml": `${XML}<w:document xmlns:w="${W}" xmlns:r="${REL}"><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    "word/styles.xml": styles,
    "word/numbering.xml": numbering,
    "word/header1.xml": `${XML}<w:hdr xmlns:w="${W}"><w:p><w:r><w:t>{{Company}} confidential</w:t></w:r></w:p></w:hdr>`,
  });
}

/**
 * A contract as it comes back from a review: numbers typed into the headings,
 * bold paragraph marks, changes tracked by Ana Ruiz, and a table whose region
 * label is merged over three rows. The last row was added by Ana.
 */
export function reviewedDocument(): Uint8Array {
  const ana = (id: number) => `w:id="${id}" w:author="Ana Ruiz" w:date="2026-11-01T09:00:00Z"`;
  const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const p = (body: string, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${body}</w:p>`;
  const bold = "<w:rPr><w:b/></w:rPr>";
  const tc = (t: string, merge = "") => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${merge}</w:tcPr>${p(t ? r(t) : "", bold)}</w:tc>`;
  const tr = (cells: string[], trPr = "") => `<w:tr><w:trPr><w:cantSplit/>${trPr}</w:trPr>${cells.join("")}</w:tr>`;
  const first = '<w:vMerge w:val="restart"/>';
  const next = "<w:vMerge/>";
  const border = ["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join("");
  const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${border}</w:tblBorders></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>${[
    tr([tc("Region"), tc("Month"), tc("Contact")], '<w:tblHeader w:val="true"/>'),
    tr([tc("North", first), tc("January"), tc("Kim")]),
    tr([tc("", next), tc("February"), tc("Lee")]),
    tr([tc("", next), tc("March"), tc("Max")]),
    tr([tc("East"), tc("January"), tc("Noa", first)]),
    tr([tc("West"), tc("January"), tc("", next)], `<w:ins ${ana(14)}/>`),
  ].join("")}</w:tbl>`;
  const body = [
    p(r("1. Fees"), `<w:pStyle w:val="Heading1"/>${bold}`),
    p(`${r("The fee is ")}<w:del ${ana(10)}><w:r><w:delText>100</w:delText></w:r></w:del><w:ins ${ana(11)}>${r("120 euros")}</w:ins>${r(" per month.")}`, bold),
    p(`<w:ins ${ana(12)}>${r("Interest is 8% a year.")}</w:ins>`, `<w:rPr><w:ins ${ana(13)}/><w:b/></w:rPr>`),
    p(r("2. Regions"), `<w:pStyle w:val="Heading1"/>${bold}`),
    table,
    p(r("Signed for Acme.")),
  ].join("");
  const pkg = new OfficePackage(handDocument());
  pkg.write("word/document.xml", pkg.need("word/document.xml").replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, () => `<w:body>${body}`));
  return pkg.save().bytes;
}

/** A document with fields as Word saves them: each code and result in runs of its own. */
export function fieldDocument(simple = false): Uint8Array {
  const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const complexField = (code: string, result: string) => `${char("begin")}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${result ? char("separate") + r(result) : ""}${char("end")}`;
  const simpleField = (code: string, result: string) => `<w:fldSimple w:instr=" ${code.replace(/"/g, "&quot;")} "${result ? `>${r(result)}</w:fldSimple>` : "/>"}`;
  const field = simple ? simpleField : complexField;
  const body = [
    `${r("Payment under section ")}${field("REF _Ref1 \\h", "2")}${r(" is due within 30 days.")}`,
    `${field('HYPERLINK "https://example.com/prices"', "Our price list")}${r(" has the rates.")}`,
    `${r("Approved")}<w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>${r(" by the board.")}`,
    `${r("Page ")}${field("PAGE", "1")}${r(" of 1 file")}`,
    `${r("Interest")}${field('XE "Interest"', "")}${r(" is 8% a year.")}`,
    `${r("Section ")}<w:bookmarkStart w:id="1" w:name="_Ref1"/>${r("2")}<w:bookmarkEnd w:id="1"/>${r(": Payment")}`,
  ].map((x) => `<w:p>${x}</w:p>`);
  const pkg = new OfficePackage(handDocument());
  pkg.write("word/document.xml", pkg.need("word/document.xml").replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, () => `<w:body>${body.join("")}`));
  return pkg.save().bytes;
}

// Deck ----------------------------------------------------------------------------

const P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

const ph = (id: number, name: string, phXml: string, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
const phBox = (id: number, name: string, phXml: string, x: number, y: number, w: number, h: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>`;
const tree = (shapes: string) => `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>`;
const run = (t: string, extra = "") => `<a:r><a:rPr lang="en-GB" dirty="0"${extra}/><a:t>${t}</a:t></a:r>`;

/** A deck shaped like one saved by desktop PowerPoint, reusing a compiled deck's theme, chart and notes master. */
export function handDeck(compiled: Uint8Array): Uint8Array {
  const src = new OfficePackage(compiled);
  const theme = src.need("ppt/theme/theme1.xml");
  const chartName = src.names.find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!;
  const chart = src.need(chartName);
  const embed = src.rels(chartName)[0]!;
  const embedPart = OfficePackage.resolve(chartName, embed.target);
  const layout = (name: string, type: string, shapes: string) => `${XML}<p:sldLayout ${P} type="${type}" preserve="1">${tree(shapes).replace("<p:cSld>", `<p:cSld name="${name}">`)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  const layoutRels = rels([["rId1", "slideMaster", "../slideMasters/slideMaster1.xml"]]);
  const files: Record<string, string | Uint8Array> = {
    "[Content_Types].xml": `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>${[1, 2, 3].map((i) => `<Override PartName="/ppt/slideLayouts/slideLayout${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`).join("")}${[1, 2, 3].map((i) => `<Override PartName="/ppt/slides/slide${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join("")}<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`,
    "_rels/.rels": rels([
      ["rId1", "officeDocument", "ppt/presentation.xml"],
      ["rId2", "extended-properties", "docProps/app.xml"],
    ]),
    "docProps/app.xml": `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office PowerPoint</Application><Slides>3</Slides></Properties>`,
    "ppt/presentation.xml": `${XML}<p:presentation ${P} xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/><p:sldId id="258" r:id="rId4"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/><p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst><p14:section name="Intro" id="{11111111-1111-1111-1111-111111111111}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section><p14:section name="Body" id="{22222222-2222-2222-2222-222222222222}"><p14:sldIdLst><p14:sldId id="257"/><p14:sldId id="258"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst></p:presentation>`,
    "ppt/_rels/presentation.xml.rels": rels([
      ["rId1", "slideMaster", "slideMasters/slideMaster1.xml"],
      ["rId2", "slide", "slides/slide1.xml"],
      ["rId3", "slide", "slides/slide2.xml"],
      ["rId4", "slide", "slides/slide3.xml"],
      ["rId5", "theme", "theme/theme1.xml"],
    ]),
    "ppt/slideMasters/slideMaster1.xml": `${XML}<p:sldMaster ${P}>${tree(phBox(2, "Title Placeholder 1", '<p:ph type="title"/>', 838200, 365125, 10515600, 1325563) + phBox(3, "Text Placeholder 2", '<p:ph type="body" idx="1"/>', 838200, 1825625, 10515600, 4351338))}<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/><p:sldLayoutId id="2147483651" r:id="rId3"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:buChar char="&#8226;"/><a:defRPr sz="2800"/></a:lvl1pPr><a:lvl2pPr marL="685800" indent="-228600"><a:buChar char="&#8226;"/><a:defRPr sz="2400"/></a:lvl2pPr></p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>`,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels([
      ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
      ["rId2", "slideLayout", "../slideLayouts/slideLayout2.xml"],
      ["rId3", "slideLayout", "../slideLayouts/slideLayout3.xml"],
      ["rId4", "theme", "../theme/theme1.xml"],
    ]),
    "ppt/slideLayouts/slideLayout1.xml": layout("Title Slide", "title", phBox(2, "Title 1", '<p:ph type="ctrTitle"/>', 1524000, 1122363, 9144000, 2387600) + phBox(3, "Subtitle 2", '<p:ph type="subTitle" idx="1"/>', 1524000, 3602038, 9144000, 1655762)),
    "ppt/slideLayouts/slideLayout2.xml": layout("Title and Content", "obj", phBox(2, "Title 1", '<p:ph type="title"/>', 838200, 365125, 10515600, 1325563) + phBox(3, "Content Placeholder 2", '<p:ph idx="1"/>', 838200, 1825625, 10515600, 4351338)),
    "ppt/slideLayouts/slideLayout3.xml": layout("Title Only", "titleOnly", phBox(2, "Title 1", '<p:ph type="title"/>', 838200, 365125, 10515600, 1325563)),
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": layoutRels,
    "ppt/slideLayouts/_rels/slideLayout2.xml.rels": layoutRels,
    "ppt/slideLayouts/_rels/slideLayout3.xml.rels": layoutRels,
    "ppt/theme/theme1.xml": theme,
    "ppt/slides/slide1.xml": `${XML}<p:sld ${P}>${tree(ph(2, "Title 1", '<p:ph type="ctrTitle"/>', `<a:p>${run("Supplier review")}</a:p>`) + ph(3, "Subtitle 2", '<p:ph type="subTitle" idx="1"/>', `<a:p>${run("Prepared for ")}${run("{{Cli", ' b="1"')}${run("ent}}", ' b="1"')}</a:p>`))}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    "ppt/slides/_rels/slide1.xml.rels": rels([["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"]]),
    "ppt/slides/slide2.xml": `${XML}<p:sld ${P}>${tree(ph(2, "Title 1", '<p:ph type="title"/>', `<a:p>${run("Three suppliers to keep")}</a:p>`) + ph(3, "Content Placeholder 2", '<p:ph idx="1"/>', `<a:p>${run("Acme delivers on ")}${run("time", ' i="1"')}</a:p><a:p><a:pPr lvl="1"/>${run("Late twice in Q3")}</a:p><a:p>${run("Beta has the best price")}</a:p>`))}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    "ppt/slides/_rels/slide2.xml.rels": rels([["rId1", "slideLayout", "../slideLayouts/slideLayout2.xml"]]),
    "ppt/slides/slide3.xml": `${XML}<p:sld ${P}>${tree(ph(2, "Title 1", '<p:ph type="title"/>', `<a:p>${run("Sales by month")}</a:p>`) + `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Chart 3"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4351338"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame>`)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    "ppt/slides/_rels/slide3.xml.rels": rels([
      ["rId1", "slideLayout", "../slideLayouts/slideLayout3.xml"],
      ["rId2", "chart", "../charts/chart1.xml"],
    ]),
    "ppt/charts/chart1.xml": chart,
    "ppt/charts/_rels/chart1.xml.rels": rels([["rId1", "package", "../embeddings/Microsoft_Excel_Worksheet1.xlsx"]]),
    "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx": src.bytes(embedPart)!,
  };
  return zipOf(files);
}
