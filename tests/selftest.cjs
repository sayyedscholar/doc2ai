/*
 * doc2ai self-test: builds sample documents in memory and converts them.
 * Run with:  node tests/selftest.cjs
 */
'use strict';

const path = require('path');
const zlib = require('zlib');

const LIBS = ['util', 'zip', 'xml', 'docx', 'xlsx', 'pptx', 'odf', 'rtf', 'html', 'text', 'pdf', 'ocr', 'convert'];
for (const lib of LIBS) require(path.join(__dirname, '..', 'assets', 'lib', lib + '.js'));

const D2A = globalThis.D2A;
const { zip, convert } = D2A;

const enc = new TextEncoder();
const fileOf = (name, bytes) => ({
  name,
  path: name,
  size: bytes.length,
  arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
});

/* ------------------------------------------------------------------ docx */

function makeDocx() {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}"><w:body>
  <w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Quarterly Operations Report</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Overview</w:t></w:r></w:p>
  <w:p><w:r><w:t xml:space="preserve">Revenue grew </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>18%</w:t></w:r><w:r><w:t xml:space="preserve"> year over year, driven by </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>new markets</w:t></w:r><w:r><w:t>.</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Highlights</w:t></w:r></w:p>
  <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Opened 4 regional hubs</w:t></w:r></w:p>
  <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Reduced churn to 3.1%</w:t></w:r></w:p>
  <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Hire two analysts</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Numbers</w:t></w:r></w:p>
  <w:tbl>
    <w:tr><w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Revenue</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Growth</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:tc><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>1.2M</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>22%</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:tc><w:p><w:r><w:t>South</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>0.9M</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>11%</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
  <w:p><w:r><w:t>Closing note.</w:t></w:r></w:p>
</w:body></w:document>`;

  const styles = `<?xml version="1.0"?><w:styles xmlns:w="${W}">
    <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>
    <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
    <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>
  </w:styles>`;

  const numbering = `<?xml version="1.0"?><w:numbering xmlns:w="${W}">
    <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="â€¢"/></w:lvl></w:abstractNum>
    <w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:start w:val="1"/></w:lvl></w:abstractNum>
    <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
    <w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>
  </w:numbering>`;

  const core = `<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Quarterly Operations Report</dc:title><dc:creator>QA Team</dc:creator></cp:coreProperties>`;

  const ct = `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  </Types>`;

  return zip.writeZip([
    { name: '[Content_Types].xml', data: ct },
    { name: 'word/document.xml', data: doc },
    { name: 'word/styles.xml', data: styles },
    { name: 'word/numbering.xml', data: numbering },
    { name: 'docProps/core.xml', data: core }
  ]);
}

/* ------------------------------------------------------------------ xlsx */

function makeXlsx() {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const wb = `<?xml version="1.0"?><workbook xmlns="${NS}" xmlns:r="${R}"><sheets>
    <sheet name="Sales" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="2" r:id="rId2"/>
  </sheets></workbook>`;
  const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>
    <Relationship Id="rId2" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/>
  </Relationships>`;
  const shared = `<?xml version="1.0"?><sst xmlns="${NS}" count="6" uniqueCount="6">
    <si><t>Product</t></si><si><t>Units</t></si><si><t>Revenue</t></si>
    <si><t>Widget</t></si><si><t>Gadget</t></si><si><t>Notes for the team</t></si>
  </sst>`;
  const sheet1 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" s="1"><v>45658</v></c></row>
    <row r="2"><c r="A2" t="s"><v>3</v></c><c r="B2"><v>120</v></c><c r="C2"><v>2400.5</v></c><c r="D2" s="1"><v>45660</v></c></row>
    <row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3"><v>80</v></c><c r="C3"><v>1600</v></c><c r="D3" s="1"><v>45662</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Total</t></is></c><c r="B4"><f>SUM(B2:B3)</f><v>200</v></c></row>
  </sheetData></worksheet>`;
  const sheet2 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1"><c r="A1" t="s"><v>5</v></c></row>
    <row r="2"><c r="A2" t="str"><v>Ship by Friday.</v></c></row>
  </sheetData></worksheet>`;
  const styles = `<?xml version="1.0"?><styleSheet xmlns="${NS}"><cellXfs count="2">
    <xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/>
  </cellXfs></styleSheet>`;
  const ct = `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  </Types>`;

  return zip.writeZip([
    { name: '[Content_Types].xml', data: ct },
    { name: 'xl/workbook.xml', data: wb },
    { name: 'xl/_rels/workbook.xml.rels', data: rels },
    { name: 'xl/sharedStrings.xml', data: shared },
    { name: 'xl/styles.xml', data: styles },
    { name: 'xl/worksheets/sheet1.xml', data: sheet1 },
    { name: 'xl/worksheets/sheet2.xml', data: sheet2 }
  ]);
}

/* ------------------------------------------- xlsx with real-world formatting */

function makeFormattedXlsx() {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const wb = `<?xml version="1.0"?><workbook xmlns="${NS}" xmlns:r="${R}"><sheets>
    <sheet name="Report" sheetId="1" r:id="rId1"/><sheet name="Trips" sheetId="2" r:id="rId2"/><sheet name="Banner" sheetId="3" r:id="rId3"/><sheet name="Formulas" sheetId="4" r:id="rId4"/><sheet name="Stacked" sheetId="5" r:id="rId5"/>
  </sheets></workbook>`;
  const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>
    <Relationship Id="rId2" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/>
    <Relationship Id="rId3" Type="${R}/worksheet" Target="worksheets/sheet3.xml"/>
    <Relationship Id="rId4" Type="${R}/worksheet" Target="worksheets/sheet4.xml"/>
    <Relationship Id="rId5" Type="${R}/worksheet" Target="worksheets/sheet5.xml"/>
  </Relationships>`;
  const styles = `<?xml version="1.0"?><styleSheet xmlns="${NS}">
    <numFmts count="1"><numFmt numFmtId="164" formatCode="0000000"/></numFmts>
    <cellXfs count="5">
      <xf numFmtId="0"/><xf numFmtId="4" applyNumberFormat="1"/><xf numFmtId="10" applyNumberFormat="1"/>
      <xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="2" applyNumberFormat="1"/>
    </cellXfs>
  </styleSheet>`;
  const str = (ref, value) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;

  /* A merged title above a normal header, plus percentage, thousands and
     zero-padded number formats. */
  const sheet1 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1">${str('A1', 'Quarterly Results')}</row>
    <row r="2">${str('A2', 'Region')}${str('B2', 'Revenue')}${str('C2', 'Share')}${str('D2', 'Code')}</row>
    <row r="3">${str('A3', 'North')}<c r="B3" s="1"><v>1234.5</v></c><c r="C3" s="2"><v>0.25</v></c><c r="D3" s="3"><v>76</v></c></row>
    <row r="4">${str('A4', 'South')}<c r="B4" s="1"><v>987.65</v></c><c r="C4" s="2"><v>0.18</v></c><c r="D4" s="3"><v>77</v></c></row>
    <row r="5">${str('A5', 'East')}<c r="B5" s="4"><v>32.619999999999997</v></c><c r="C5" s="2"><v>0.05</v></c><c r="D5" s="3"><v>78</v></c></row>
  </sheetData><mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells></worksheet>`;

  /* Group header ("Cost") over two sub-columns, plus a vertically merged ID. */
  const sheet2 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1">${str('A1', 'ID')}${str('B1', 'Cost')}</row>
    <row r="2">${str('B2', 'Fuel')}${str('C2', 'Toll')}${str('D2', 'Notes')}</row>
    <row r="3"><c r="A3"><v>1</v></c><c r="B3" s="1"><v>120.5</v></c><c r="C3" s="1"><v>30</v></c>${str('D3', 'ok')}</row>
  </sheetData><mergeCells count="2"><mergeCell ref="A1:A2"/><mergeCell ref="B1:C1"/></mergeCells></worksheet>`;

  /* A sparse banner row above the real header (common in exported reports). */
  const sheet3 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1">${str('A1', 'TRUCKS')}${str('D1', 'TOTAL')}</row>
    <row r="2">${str('A2', 'S/NO')}${str('B2', 'DRIVER')}${str('C2', 'VEHICLE')}${str('D2', 'TOTAL')}${str('E2', 'REMARK')}</row>
    <row r="3"><c r="A3"><v>1</v></c>${str('B3', 'Sam')}${str('C3', 'CAF 1175')}<c r="D3"><v>100</v></c>${str('E3', 'ok')}</row>
  </sheetData></worksheet>`;

  /* A merged header (GLASS spans two columns) over a data row that contains
     uncached formulas. The formula row must stay data, not become a second
     header line. */
  const sheet4 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1">${str('A1', 'Group')}${str('C1', 'Notes')}${str('D1', 'More')}</row>
    <row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>SUM(A1:A2)</f></c>${str('C2', 'x')}${str('D2', 'y')}</row>
    <row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>3</v></c>${str('C3', 'z')}${str('D3', 'w')}</row>
  </sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>`;

  /* Three stacked header lines (a pivot-style sheet). Every header line has a
     merge in A:B, so all three should be folded into one readable header. */
  const sheet5 = `<?xml version="1.0"?><worksheet xmlns="${NS}"><sheetData>
    <row r="1">${str('A1', 'Capacity')}${str('C1', 'Q1')}${str('D1', 'Q2')}</row>
    <row r="2">${str('A2', 'Owned')}${str('C2', 'Company')}${str('D2', 'Hired')}</row>
    <row r="3">${str('A3', 'Model')}${str('C3', 'Canter')}${str('D3', 'Benz')}</row>
    <row r="4"><c r="C4"><v>100</v></c><c r="D4"><v>200</v></c></row>
  </sheetData><mergeCells count="3"><mergeCell ref="A1:B1"/><mergeCell ref="A2:B2"/><mergeCell ref="A3:B3"/></mergeCells></worksheet>`;

  const ct = `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  </Types>`;

  return zip.writeZip([
    { name: '[Content_Types].xml', data: ct },
    { name: 'xl/workbook.xml', data: wb },
    { name: 'xl/_rels/workbook.xml.rels', data: rels },
    { name: 'xl/styles.xml', data: styles },
    { name: 'xl/worksheets/sheet1.xml', data: sheet1 },
    { name: 'xl/worksheets/sheet2.xml', data: sheet2 },
    { name: 'xl/worksheets/sheet3.xml', data: sheet3 },
    { name: 'xl/worksheets/sheet4.xml', data: sheet4 },
    { name: 'xl/worksheets/sheet5.xml', data: sheet5 }
  ]);
}

/* ------------------------------------------------------------------ pptx */

function makePptx() {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  const pres = `<?xml version="1.0"?><p:presentation xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}">
    <p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>
  </p:presentation>`;
  const presRels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="${R}/slide" Target="slides/slide1.xml"/>
    <Relationship Id="rId2" Type="${R}/slide" Target="slides/slide2.xml"/>
  </Relationships>`;
  const slide1 = `<?xml version="1.0"?><p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>
    <p:sp><p:nvSpPr><p:cNvPr id="1" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:p><a:r><a:t>Launch Plan</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Body"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
      <p:txBody>
        <a:p><a:pPr lvl="0"/><a:r><a:t>Ship the beta in March</a:t></a:r></a:p>
        <a:p><a:pPr lvl="1"/><a:r><a:t>Invite 50 users</a:t></a:r></a:p>
      </p:txBody></p:sp>
  </p:spTree></p:cSld></p:sld>`;
  const slide2 = `<?xml version="1.0"?><p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>
    <p:sp><p:nvSpPr><p:cNvPr id="1" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:p><a:r><a:t>Metrics</a:t></a:r></a:p></p:txBody></p:sp>
    <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Table"/></p:nvGraphicFramePr>
      <a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>Metric</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>Value</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
      <a:tr><a:tc><a:txBody><a:p><a:r><a:t>MAU</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>12,400</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
  </p:spTree></p:cSld></p:sld>`;
  const notes1 = `<?xml version="1.0"?><p:notes xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>
    <p:txBody><a:p><a:r><a:t>Mention the March deadline twice.</a:t></a:r></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld></p:notes>`;
  const slideRels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId9" Type="${R}/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
  </Relationships>`;

  return zip.writeZip([
    { name: 'ppt/presentation.xml', data: pres },
    { name: 'ppt/_rels/presentation.xml.rels', data: presRels },
    { name: 'ppt/slides/slide1.xml', data: slide1 },
    { name: 'ppt/slides/slide2.xml', data: slide2 },
    { name: 'ppt/slides/_rels/slide1.xml.rels', data: slideRels },
    { name: 'ppt/notesSlides/notesSlide1.xml', data: notes1 }
  ]);
}

/* ------------------------------------------------------------------ pdf */

function makePdf(compress) {
  const content = `BT /F1 22 Tf 72 720 Td (Annual Summary) Tj ET
BT /F1 11 Tf 72 690 Td (This PDF was generated for the doc2ai self test.) Tj ET
BT /F1 11 Tf 72 675 Td (It contains two paragraphs of body text.) Tj ET
BT /F1 14 Tf 72 640 Td (Key Findings) Tj ET
BT /F1 11 Tf 72 620 Td (Revenue increased by eighteen percent this year.) Tj ET
BT /F1 11 Tf 72 605 Td [(Bullet one) -300 (with a gap) -600 (and another)] TJ ET
BT /F1 11 Tf 72 580 Td (Table of Contents) Tj ET
BT /F1 11 Tf 72 560 Td (1. Overview ................................ 2) Tj ET
BT /F1 11 Tf 72 540 Td (1.1. Scope ................................ 3) Tj ET`;

  let streamBytes;
  let dict;
  if (compress) {
    streamBytes = zlib.deflateSync(Buffer.from(content, 'latin1'));
    dict = `<< /Length ${streamBytes.length} /Filter /FlateDecode >>`;
  } else {
    streamBytes = Buffer.from(content, 'latin1');
    dict = `<< /Length ${streamBytes.length} >>`;
  }

  const head = Buffer.from(`%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >> endobj
4 0 obj ${dict}
stream
`, 'latin1');
  const tail = Buffer.from(`
endstream
endobj
5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> endobj
trailer << /Size 6 /Root 1 0 R >>
%%EOF
`, 'latin1');
  return new Uint8Array(Buffer.concat([head, streamBytes, tail]));
}

/* ------------------------------------------------------------------ ruled-table pdf */

function makeTablePdf() {
  /* A table drawn the way Word does it: thin filled rectangles for every
     border, and one text run per cell. Columns are 72/220/360/500 and rows
     are 699.5/679.5/659.5/639.5. */
  const lines = [
    '0 g',
    '72 699.5 428 0.48 re f',
    '72 679.5 428 0.48 re f',
    '72 659.5 428 0.48 re f',
    '72 639.5 428 0.48 re f',
    '72 639.5 0.48 60.48 re f',
    '219.5 639.5 0.48 60.48 re f',
    '359.5 639.5 0.48 60.48 re f',
    '499.5 639.5 0.48 60.48 re f'
  ];
  const cells = [
    [78, 686, 'Service'], [226, 686, 'Change'], [366, 686, 'Endpoint'],
    [78, 666, 'Device Setup'], [226, 666, 'No changes'], [366, 666, '/init/device'],
    [78, 646, 'Sales'], [226, 646, 'Reward management added'], [366, 646, '/sales/save']
  ];
  cells.forEach(function (c) {
    lines.push('BT /F1 10 Tf 1 0 0 1 ' + c[0] + ' ' + c[1] + ' Tm (' + c[2] + ') Tj ET');
  });

  const content = lines.join('\n');
  const streamBytes = Buffer.from(content, 'latin1');
  const head = Buffer.from(`%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >> endobj
4 0 obj << /Length ${streamBytes.length} >>
stream
`, 'latin1');
  const tail = Buffer.from(`
endstream
endobj
5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> endobj
trailer << /Size 6 /Root 1 0 R >>
%%EOF
`, 'latin1');
  return new Uint8Array(Buffer.concat([head, streamBytes, tail]));
}

/* ------------------------------------------------------------------ stroked table pdf */

function makeStrokedTablePdf() {
  /* Like report generators (and "Debtors Summary"): absolute Td text runs,
     borders as stroked "m ... l S" segments, the header only draws interior
     verticals, and one customer cell wraps onto a second line. */
  const lines = ['0.5 w'];
  // header row: interior verticals only (outer border provided by the body)
  [150, 260, 370].forEach(function (x) { lines.push(x + ' 700 m ' + x + ' 680 l S'); });
  // row 1
  lines.push('40 680 m 480 680 l S');
  [40, 150, 260, 370, 480].forEach(function (x) { lines.push(x + ' 680 m ' + x + ' 660 l S'); });
  // row 2
  lines.push('40 660 m 480 660 l S', '40 640 m 480 640 l S');
  [40, 150, 260, 370, 480].forEach(function (x) { lines.push(x + ' 660 m ' + x + ' 640 l S'); });
  // row 3
  lines.push('40 640 m 480 640 l S');
  [40, 150, 260, 370, 480].forEach(function (x) { lines.push(x + ' 640 m ' + x + ' 620 l S'); });
  lines.push('40 620 m 480 620 l S');

  const txt = function (x, y, t) {
    lines.push('q 0 g 0 Tr BT ' + x + ' ' + y + ' Td (' + t + ') Tj ET Q');
  };
  txt(44, 688, 'Customer'); txt(153, 688, 'Currency'); txt(268, 688, 'Amount'); txt(380, 688, 'Balance');
  txt(44, 668, 'ACME LTD - 097'); txt(153, 668, 'ZMW'); txt(320, 668, '1,000.00'); txt(430, 668, '1,000.00');
  txt(44, 651, 'Long Customer Name -'); txt(44, 643, 'ZMW');
  txt(153, 648, 'ZMW'); txt(320, 648, '1,234.00'); txt(430, 648, '1,234.00');
  txt(44, 628, 'Beta Traders'); txt(153, 628, 'USD'); txt(320, 628, '50.00'); txt(430, 628, '50.00');

  const content = lines.join('\n');
  const streamBytes = Buffer.from(content, 'latin1');
  const head = Buffer.from(`%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >> endobj
4 0 obj << /Length ${streamBytes.length} >>
stream
`, 'latin1');
  const tail = Buffer.from(`
endstream
endobj
5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> endobj
trailer << /Size 6 /Root 1 0 R >>
%%EOF
`, 'latin1');
  return new Uint8Array(Buffer.concat([head, streamBytes, tail]));
}

/* ------------------------------------------------------- scanned image pdf */

function makeScannedPdf() {
  /* A page with no text layer: one Flate-compressed RGB image XObject. */
  const w = 4;
  const h = 3;
  const pixels = Buffer.alloc(w * h * 3);
  for (let i = 0; i < pixels.length; i++) pixels[i] = (i * 37) & 255;
  const imageZ = zlib.deflateSync(pixels);
  const content = 'q 100 0 0 75 50 600 cm /Im0 Do Q';
  const contentBytes = Buffer.from(content, 'latin1');
  const chunks = [
    Buffer.from(`%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Im0 5 0 R >> >> /Contents 4 0 R >> endobj
4 0 obj << /Length ${contentBytes.length} >>
stream
`, 'latin1'),
    contentBytes,
    Buffer.from(`
endstream
endobj
5 0 obj << /Type /XObject /Subtype /Image /Width ${w} /Height ${h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${imageZ.length} >>
stream
`, 'latin1'),
    imageZ,
    Buffer.from(`
endstream
endobj
trailer << /Size 6 /Root 1 0 R >>
%%EOF
`, 'latin1')
  ];
  return new Uint8Array(Buffer.concat(chunks));
}

/* ------------------------------------------------------------------ odt */

function makeOdt() {
  const T = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0';
  const TB = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0';
  const content = `<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="${T}" xmlns:table="${TB}">
  <office:body><office:text>
    <text:h text:outline-level="1">Project Charter</text:h>
    <text:p>This document defines the scope.</text:p>
    <text:list><text:list-item><text:p>Goal one</text:p></text:list-item><text:list-item><text:p>Goal two</text:p></text:list-item></text:list>
    <table:table><table:table-row><table:table-cell><text:p>Owner</text:p></table:table-cell><table:table-cell><text:p>Role</text:p></table:table-cell></table:table-row>
    <table:table-row><table:table-cell><text:p>Sam</text:p></table:table-cell><table:table-cell><text:p>Lead</text:p></table:table-cell></table:table-row></table:table>
  </office:text></office:body></office:document-content>`;
  return zip.writeZip([
    { name: 'mimetype', data: 'application/vnd.oasis.opendocument.text' },
    { name: 'content.xml', data: content }
  ]);
}

/* ------------------------------------------------------------------ modern pdf (object streams + ToUnicode) */

function makeModernPdf() {
  const objs = [
    [1, '<< /Type /Catalog /Pages 2 0 R >>'],
    [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
    [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 7 0 R >> >> /Contents 4 0 R >>']
  ];
  let header = '';
  let body = '';
  for (const [num, src] of objs) {
    header += num + ' ' + body.length + ' ';
    body += src + '\n';
  }
  const objStm = Buffer.from(header + body, 'latin1');
  const objStmZ = zlib.deflateSync(objStm);

  const content = Buffer.from('BT /F1 12 Tf 72 720 Td <0001000200030004> Tj ET\nBT /F1 12 Tf 72 700 Td <0005> Tj ET', 'latin1');
  const contentZ = zlib.deflateSync(content);

  const cmap = Buffer.from(`/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
1 begincodespacerange
<0000> <FFFF>
endcodespacerange
1 beginbfrange
<0001> <0004> <0041>
endbfrange
1 beginbfchar
<0005> <00660069>
endbfchar
endcmap
end
end`, 'latin1');

  const head = Buffer.from(`%PDF-1.5
6 0 obj << /Type /ObjStm /N 3 /First ${header.length} /Length ${objStmZ.length} /Filter /FlateDecode >>
stream
`, 'latin1');
  const mid1 = Buffer.from(`
endstream
endobj
4 0 obj << /Length ${contentZ.length} /Filter /FlateDecode >>
stream
`, 'latin1');
  const mid2 = Buffer.from(`
endstream
endobj
5 0 obj << /Length ${cmap.length} >>
stream
`, 'latin1');
  const tail = Buffer.from(`
endstream
endobj
7 0 obj << /Type /Font /Subtype /Type0 /BaseFont /Test /Encoding /Identity-H /ToUnicode 5 0 R >> endobj
trailer << /Root 1 0 R >>
%%EOF
`, 'latin1');

  return new Uint8Array(Buffer.concat([head, objStmZ, mid1, contentZ, mid2, cmap, tail]));
}

/* ------------------------------------------------------------------ zip archive of documents */

function makeZipOfDocs() {
  return zip.writeZip([
    { name: 'inner/one.csv', data: 'a,b\n1,2\n' },
    { name: 'inner/two.md', data: '# Inner Doc\n\nbody\n' }
  ]);
}

/* ------------------------------------------------------------------ run */

const CASES = [
  ['report.docx', makeDocx(), ['# Quarterly Operations Report', '# Overview', '**18%**', '1. Opened 4 regional hubs', '| Region | Revenue | Growth |', 'North']],
  ['book.xlsx', makeXlsx(), ['## Sheet: Sales', '| Product | Units | Revenue |', '2025-01-01', 'Widget', '## Sheet: Notes', 'Ship by Friday.']],
  ['formatted.xlsx', makeFormattedXlsx(), [
    '## Sheet: Report',
    '| Region | Revenue | Share | Code |',
    '| North | 1,234.50 | 25.00% | 0000076 |',
    '| South | 987.65 | 18.00% | 0000077 |',
    '| East | 32.62 | 5.00% | 0000078 |',
    '## Sheet: Trips',
    '| ID | Cost / Fuel | Cost / Toll | Notes |',
    '| 1 | 120.50 | 30.00 | ok |',
    '## Sheet: Banner',
    '| S/NO | DRIVER | VEHICLE | TOTAL | REMARK |',
    '| 1 | Sam | CAF 1175 | 100 | ok |',
    '## Sheet: Formulas',
    '| Group | Group | Notes | More |',
    '| 1 | =SUM(A1:A2) | x | y |',
    '## Sheet: Stacked',
    '| Capacity / Owned / Model | Capacity / Owned / Model | Q1 / Company / Canter | Q2 / Hired / Benz |',
    '|  |  | 100 | 200 |'
  ]],
  ['deck.pptx', makePptx(), ['## Slide 1 — Launch Plan', '- Ship the beta in March', '  - Invite 50 users', '| Metric | Value |', 'Speaker notes']],
  ['plain.pdf', makePdf(false), ['# Annual Summary', 'eighteen percent', 'Bullet one with a gap', '## Table of Contents', '- 1. Overview ... 2', '  - 1.1. Scope ... 3']],
  ['zipped.pdf', makePdf(true), ['# Annual Summary', 'eighteen percent', '## Table of Contents', '- 1. Overview ... 2']],
  ['modern.pdf', makeModernPdf(), ['ABCD', 'fi']],
  ['table.pdf', makeTablePdf(), ['| Service | Change | Endpoint |', '| Device Setup | No changes | /init/device |', '| Sales | Reward management added | /sales/save |']],
  ['stroked.pdf', makeStrokedTablePdf(), [
    '| Customer | Currency | Amount | Balance |',
    '| --- | --- | --- | --- |',
    '| ACME LTD - 097 | ZMW | 1,000.00 | 1,000.00 |',
    '| Long Customer Name - ZMW | ZMW | 1,234.00 | 1,234.00 |',
    '| Beta Traders | USD | 50.00 | 50.00 |'
  ]],
  ['bundle.zip', makeZipOfDocs(), ['inner/one.csv', '| a | b |', '# Inner Doc']],
  ['charter.odt', makeOdt(), ['# Project Charter', '- Goal one', '| Owner | Role |']],
  ['table.csv', enc.encode('Name,Role,Score\nAna,"Eng, Sr",9\nBo,Ops,7\n'), ['| Name | Role | Score |', 'Eng, Sr']],
  ['data.json', enc.encode(JSON.stringify({ team: 'ops', members: [{ name: 'Ana', active: true }] })), ['### Structure', '```json']],
  ['notes.md', enc.encode('# Notes\n\n- alpha\n- beta\n'), ['# Notes', '- alpha']],
  ['page.html', enc.encode('<html><head><title>Doc Title</title></head><body><h1>Hello</h1><p>Some <strong>bold</strong> text.</p><ul><li>One</li><li>Two</li></ul><table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table></body></html>'), ['# Hello', '**bold**', '- One']],
  ['memo.rtf', enc.encode('{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\f0\\fs24 Hello \\b bold\\b0  world.\\par Second line.\\par}'), ['Hello', '**bold**', 'Second line.']],
  ['readme.txt', enc.encode('Plain text file.\nSecond line.\n'), ['Plain text file.']],
  ['notebook.ipynb', enc.encode(JSON.stringify({ cells: [{ cell_type: 'markdown', source: ['# Analysis'] }, { cell_type: 'code', source: ['print(1+1)'], outputs: [{ text: ['2\n'] }] }] })), ['# Analysis', '```python', 'print(1+1)']],
  ['mail.eml', enc.encode('From: a@b.c\nTo: d@e.f\nSubject: Hi there\nContent-Type: text/plain; charset=utf-8\n\nHello from email.\n'), ['**Subject:** Hi there', 'Hello from email.']]
];

(async () => {
  let pass = 0;
  let fail = 0;
  const entries = [];

  for (const [name, bytes, expect] of CASES) {
    try {
      const entry = await convert.convertFile(fileOf(name, bytes), {});
      entries.push(entry);
      const md = entry.aiMarkdown;
      const missing = expect.filter((needle) => md.indexOf(needle) < 0);
      if (missing.length) {
        fail++;
        console.log('FAIL ' + name + ' â€” missing: ' + JSON.stringify(missing));
        console.log('----- output -----\n' + md.slice(0, 1200) + '\n------------------');
      } else {
        pass++;
        console.log('ok   ' + name + '  (' + entry.format + ', ' + entry.words + ' words, ' + entry.ms + 'ms)');
      }
    } catch (err) {
      fail++;
      console.log('ERROR ' + name + ': ' + err.message);
      console.log(err.stack.split('\n').slice(0, 4).join('\n'));
    }
  }

  /* bundle + manifest + zip round trip */
  try {
    const manifest = convert.buildManifest(entries);
    const bundle = convert.buildBundle(entries, { name: 'self test' });
    const zipBytes = convert.buildOutputZip(entries, [], { name: 'self test' });
    const reread = await zip.readZip(zipBytes);
    const names = reread.entries.map((e) => e.name);
    const bundleEntry = reread.entries.find((e) => e.name === 'bundle.ai.md');
    const bundleBack = await bundleEntry.text();
    if (names.indexOf('manifest.ai.json') < 0 || names.indexOf('bundle.ai.md') < 0) throw new Error('zip members missing: ' + names.join(','));
    if (new Set(names.map((n) => n.toLowerCase())).size !== names.length) throw new Error('duplicate zip members: ' + names.join(','));
    if (bundleBack !== bundle) {
      const strip = (s) => s.replace(/on \d{4}-\d{2}-\d{2}T[\d:+\-]+\./, 'on <time>.');
      if (strip(bundleBack) !== strip(bundle)) {
        let i = 0;
        while (i < Math.min(bundle.length, bundleBack.length) && bundle[i] === bundleBack[i]) i++;
        throw new Error('bundle round trip mismatch at ' + i + ' of ' + bundle.length + '/' + bundleBack.length + ': ' + JSON.stringify(bundle.slice(Math.max(0, i - 50), i + 50)) + ' VS ' + JSON.stringify(bundleBack.slice(Math.max(0, i - 50), i + 50)));
      }
    }
    if (manifest.summary.documents !== entries.length) throw new Error('manifest count mismatch');
    console.log('ok   manifest + bundle + zip (' + zipBytes.length + ' bytes, ' + names.length + ' files)');
    pass++;
  } catch (err) {
    fail++;
    console.log('ERROR manifest/bundle/zip: ' + err.message);
  }

  /* download naming: same basenames must not overwrite each other */
  try {
    const U = D2A.util;
    const names = U.uniqueFileNames([
      { id: 'a', source: 'invoices/report.xlsx', output: 'invoices/report.ai.md' },
      { id: 'b', source: 'archive/report.xlsx', output: 'archive/report.ai.md' },
      { id: 'c', source: 'report.xlsx', output: 'report.ai.md' },
      { id: 'd', source: 'report.xlsx', output: 'report.ai.md' }
    ]);
    const want = {
      a: 'invoices-report.ai.md',
      b: 'archive-report.ai.md',
      c: 'report.ai.md',
      d: 'report (2).ai.md'
    };
    for (const id of Object.keys(want)) {
      if (names[id] !== want[id]) throw new Error('name for ' + id + ' was ' + names[id] + ', expected ' + want[id]);
    }
    if (U.safeFileName('a/b\\c:d*e?.ai.md') !== 'a-b-c-d-e-.ai.md') throw new Error('safeFileName did not sanitise separators');
    if (U.safeFileName('   ') !== 'document.ai.md') throw new Error('safeFileName fallback failed');
    const reserved = U.uniqueFileNames([{ id: 'x', source: 'bundle.xlsx', output: 'bundle.ai.md' }], ['bundle.ai.md']);
    if (reserved.x !== 'bundle (2).ai.md') throw new Error('reserved name was reused: ' + reserved.x);
    const zipped = U.uniqueFileNames([
      { id: 'p', source: 'folder/report.xlsx', output: 'folder/report.ai.md' },
      { id: 'q', source: 'folder/report.xlsx', output: 'folder/report.ai.md' }
    ], [], true);
    if (zipped.p !== 'folder/report.ai.md' || zipped.q !== 'folder/report (2).ai.md') {
      throw new Error('zip paths were not preserved: ' + JSON.stringify(zipped));
    }
    console.log('ok   download names (' + Object.keys(names).map((id) => names[id]).join(', ') + ')');
    pass++;
  } catch (err) {
    fail++;
    console.log('ERROR download names: ' + err.message);
  }

  /* image OCR layout: TSV word boxes become a Markdown table when they line up */
  try {
    const ocr = D2A.ocr;
    const tsvOf = (words) => {
      const lines = ['level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\ttop\twidth\theight\tconf\ttext'];
      let n = 0;
      for (const w of words) {
        lines.push(['5', 1, w.block || 1, w.par || 1, w.line || 1, ++n, w.left, w.top, w.width, w.height, w.conf == null ? 95 : w.conf, w.text].join('\t'));
      }
      return lines.join('\n');
    };

    const tableWords = [
      { line: 1, top: 10, left: 100, width: 45, text: 'Purchase' },
      { line: 1, top: 10, left: 150, width: 30, text: 'Qty' },
      { line: 1, top: 10, left: 300, width: 40, text: 'Sales' },
      { line: 1, top: 10, left: 345, width: 30, text: 'Qty' },
      { line: 2, top: 50, left: 110, width: 20, text: '12' },
      { line: 2, top: 50, left: 310, width: 20, text: '34' },
      { line: 3, top: 90, left: 110, width: 20, text: '56' },
      { line: 3, top: 90, left: 310, width: 20, text: '78' }
    ].map((w) => ({ ...w, height: 20 }));
    const table = ocr.buildMarkdown(tsvOf(tableWords), 'Purchase Qty Sales Qty\n12 34\n56 78');
    if (!table.table) throw new Error('aligned word boxes were not turned into a table');
    const wantTable = [
      '| Purchase Qty | Sales Qty |',
      '| --- | --- |',
      '| 12 | 34 |',
      '| 56 | 78 |'
    ].join('\n');
    if (table.markdown !== wantTable) throw new Error('table markdown mismatch:\n' + table.markdown);

    const proseWords = [
      { line: 1, top: 10, left: 10, width: 30, text: 'This' },
      { line: 1, top: 10, left: 45, width: 15, text: 'is' },
      { line: 1, top: 10, left: 65, width: 10, text: 'a' },
      { line: 1, top: 10, left: 80, width: 60, text: 'sentence' },
      { line: 1, top: 10, left: 145, width: 35, text: 'with' },
      { line: 1, top: 10, left: 185, width: 55, text: 'several' },
      { line: 1, top: 10, left: 245, width: 45, text: 'words' },
      { line: 2, top: 50, left: 10, width: 40, text: 'More' },
      { line: 2, top: 50, left: 55, width: 35, text: 'text' },
      { line: 2, top: 50, left: 95, width: 35, text: 'here' }
    ].map((w) => ({ ...w, height: 20 }));
    const prose = ocr.buildMarkdown(tsvOf(proseWords), 'This is a sentence with several words\nMore text here');
    if (prose.table) throw new Error('ordinary prose was forced into a table');
    if (prose.markdown !== 'This is a sentence with several words\nMore text here') throw new Error('prose text was altered: ' + prose.markdown);

    /* Two columns of paragraphs also line up; they must stay prose. */
    const columnWords = [
      { line: 1, top: 10, left: 10, width: 25, height: 20, text: 'The' },
      { line: 1, top: 10, left: 45, width: 40, height: 20, text: 'quick' },
      { line: 1, top: 10, left: 95, width: 40, height: 20, text: 'brown' },
      { line: 1, top: 10, left: 145, width: 25, height: 20, text: 'fox' },
      { line: 1, top: 10, left: 300, width: 45, height: 20, text: 'jumps' },
      { line: 1, top: 10, left: 360, width: 35, height: 20, text: 'over' },
      { line: 1, top: 10, left: 400, width: 25, height: 20, text: 'the' },
      { line: 1, top: 10, left: 430, width: 25, height: 20, text: 'dog' },
      { line: 2, top: 50, left: 10, width: 40, height: 20, text: 'Then' },
      { line: 2, top: 50, left: 55, width: 25, height: 20, text: 'the' },
      { line: 2, top: 50, left: 85, width: 45, height: 20, text: 'story' },
      { line: 2, top: 50, left: 135, width: 70, height: 20, text: 'continues' },
      { line: 2, top: 50, left: 300, width: 35, height: 20, text: 'with' },
      { line: 2, top: 50, left: 340, width: 40, height: 20, text: 'more' },
      { line: 2, top: 50, left: 385, width: 40, height: 20, text: 'words' },
      { line: 2, top: 50, left: 430, width: 35, height: 20, text: 'here' },
      { line: 3, top: 90, left: 10, width: 25, height: 20, text: 'And' },
      { line: 3, top: 90, left: 45, width: 55, height: 20, text: 'another' },
      { line: 3, top: 90, left: 110, width: 25, height: 20, text: 'line' },
      { line: 3, top: 90, left: 145, width: 45, height: 20, text: 'keeps' },
      { line: 3, top: 90, left: 300, width: 40, height: 20, text: 'going' },
      { line: 3, top: 90, left: 350, width: 55, height: 20, text: 'forward' }
    ];
    const columns = ocr.buildMarkdown(tsvOf(columnWords), 'The quick brown fox jumps over the dog\nThen the story continues with more words here\nAnd another line keeps going forward');
    if (columns.table) throw new Error('two-column prose was forced into a table');

    const sparseHeader = [
      ['ID', 10], ['Name', 100], ['Q1', 200], ['Q2', 300],
      ['Q3', 400], ['Q4', 500], ['Total', 600], ['Notes', 700]
    ];
    const sparseWords = sparseHeader.map(([text, left]) => ({ line: 1, top: 10, left, width: text.length * 8, height: 20, text }))
      .concat([10, 20, 30].map((value, i) => ({ line: i + 2, top: 50 + i * 40, left: 610, width: 18, height: 20, text: String(value) })));
    const sparse = ocr.buildMarkdown(tsvOf(sparseWords), 'ID Name Q1 Q2 Q3 Q4 Total Notes\n10\n20\n30');
    if (!sparse.table) throw new Error('sparse spreadsheet rows were not turned into a table');
    if (sparse.columns !== 8) throw new Error('sparse table lost columns: ' + sparse.columns);
    if (!/\| 10 \|  \|$/.test(sparse.markdown.split('\n')[2])) throw new Error('sparse row did not land in the Total column:\n' + sparse.markdown);

    const pipeWords = [
      { line: 1, top: 10, left: 10, width: 30, height: 20, text: 'A|B' },
      { line: 1, top: 10, left: 100, width: 20, height: 20, text: 'C' },
      { line: 2, top: 50, left: 10, width: 20, height: 20, text: 'x|y' },
      { line: 2, top: 50, left: 100, width: 20, height: 20, text: 'z' },
      { line: 3, top: 90, left: 10, width: 20, height: 20, text: 'p' },
      { line: 3, top: 90, left: 100, width: 20, height: 20, text: 'q' }
    ];
    const pipes = ocr.buildMarkdown(tsvOf(pipeWords), 'A|B C\nx|y z\np q');
    if (!pipes.table) throw new Error('pipe test table was not detected');
    if (pipes.markdown.indexOf('A\\|B') < 0 || pipes.markdown.indexOf('x\\|y') < 0) throw new Error('pipes were not escaped: ' + pipes.markdown);

    console.log('ok   image OCR layout (table, prose, sparse columns, escaping)');
    pass++;
  } catch (err) {
    fail++;
    console.log('ERROR image OCR layout: ' + err.message);
  }

  /* compact output mode */
  try {
    const compact = convert.compactMarkdown(
      '# Title\n\n### Page 1\n\n| Item | Qty |\n| :--- | ---: |\n| Bolt | 12 |\n\n  - nested item\n\n```\n  keep   code\n```\n',
      'pdf'
    );
    if (/### Page 1/.test(compact)) throw new Error('compact mode kept the PDF page divider');
    if (compact.indexOf('|Item|Qty|') < 0) throw new Error('compact table header not tightened:\n' + compact);
    if (compact.indexOf('|:---|---:|') < 0) throw new Error('compact table alignment lost:\n' + compact);
    if (compact.indexOf('|Bolt|12|') < 0) throw new Error('compact table row not tightened:\n' + compact);
    if (compact.indexOf('  - nested item') < 0) throw new Error('compact mode broke list indentation:\n' + compact);
    if (compact.indexOf('  keep   code') < 0) throw new Error('compact mode altered a code fence:\n' + compact);

    const plain = await convert.convertFile(fileOf('report.docx', makeDocx()), {});
    const tight = await convert.convertFile(fileOf('report.docx', makeDocx()), { compact: true });
    if (!tight.compact) throw new Error('compact flag missing from entry');
    if (!(tight.compactSaved > 0)) throw new Error('compact mode did not report token savings: ' + tight.compactSaved);
    if (tight.tokens_est >= plain.tokens_est) throw new Error('compact output should use fewer estimated tokens (' + tight.tokens_est + ' vs ' + plain.tokens_est + ')');
    if (!/^---\ncompact: true\n/.test(tight.aiMarkdown)) throw new Error('compact front-matter not minimal:\n' + tight.aiMarkdown.slice(0, 160));
    if (/generator: doc2ai/.test(tight.aiMarkdown.split('---')[1] || '')) throw new Error('compact front-matter still has full metadata');
    if (tight.aiMarkdown.indexOf('| Region |') >= 0) throw new Error('compact document kept padded table rows');
    if (plain.aiMarkdown.indexOf('| Region |') < 0) throw new Error('normal mode table was unexpectedly compacted');
    console.log('ok   compact output (saves ~' + tight.compactSaved + ' tokens on report.docx)');
    pass++;
  } catch (err) {
    fail++;
    console.log('ERROR compact output: ' + err.message);
  }

  /* scanned PDF image extraction + OCR fallback */
  try {
    const scanned = makeScannedPdf();
    const doc = new D2A.pdf.PdfDoc(scanned);
    doc.scan();
    await doc.expandObjectStreams();
    const pages = doc.pages();
    if (pages.length !== 1) throw new Error('scanned pdf pages: ' + pages.length);
    const images = await D2A.pdf.extractPageImages(doc, pages[0]);
    if (images.length !== 1) throw new Error('expected 1 embedded image, got ' + images.length);
    const img = images[0];
    if (img.width !== 4 || img.height !== 3 || img.mime !== 'image/png') throw new Error('bad image metadata: ' + JSON.stringify({ w: img.width, h: img.height, mime: img.mime }));
    const png = Buffer.from(img.bytes);
    if (!png.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))) throw new Error('extracted image is not a PNG');
    if (png.subarray(12, 16).toString('latin1') !== 'IHDR' || png.readUInt32BE(16) !== 4 || png.readUInt32BE(20) !== 3) throw new Error('PNG header is wrong');
    if (png.subarray(png.length - 8, png.length - 4).toString('latin1') !== 'IEND') throw new Error('PNG has no IEND chunk');

    /* in Node there is no DOM, so the scanned PDF should still convert with a clear OCR warning */
    const nodeEntry = await convert.convertFile(fileOf('scan.pdf', scanned), {});
    if (!nodeEntry.notes.some((w) => /needs OCR|scanned/i.test(w))) throw new Error('scanned PDF warning missing: ' + JSON.stringify(nodeEntry.notes));

    /* simulate a browser with OCR available: the image is passed to ocr.recognize */
    let ocrCalled = 0;
    let sawPng = false;
    const realRecognize = D2A.ocr.recognize;
    globalThis.document = {};
    D2A.ocr.recognize = async function (bytes, name) {
      ocrCalled++;
      sawPng = Buffer.from(bytes).subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
      return { markdown: '# Scanned Invoice\n\n| Item | Total |\n| --- | --- |\n| Widget | 10.00 |', text: 'Scanned Invoice', warnings: [] };
    };
    try {
      const ocrEntry = await convert.convertFile(fileOf('scan.pdf', scanned), {});
      if (ocrCalled !== 1 || !sawPng) throw new Error('OCR was not called with the extracted PNG');
      if (ocrEntry.markdown.indexOf('# Scanned Invoice') < 0) throw new Error('OCR markdown missing:\n' + ocrEntry.markdown);
      if (!ocrEntry.structure.ocr || ocrEntry.structure.pagesOcr !== 1) throw new Error('OCR metadata missing: ' + JSON.stringify(ocrEntry.structure));
      if (!ocrEntry.notes.some((w) => /OCR/.test(w))) throw new Error('OCR warning missing: ' + JSON.stringify(ocrEntry.notes));
      if (ocrEntry.ai_ready !== true) throw new Error('OCR output should be marked AI-ready');
    } finally {
      D2A.ocr.recognize = realRecognize;
      delete globalThis.document;
    }
    console.log('ok   scanned PDF fallback (embedded image extracted, OCR wired)');
    pass++;
  } catch (err) {
    fail++;
    console.log('ERROR scanned PDF fallback: ' + err.message);
  }

  console.log('\n' + pass + ' passed, ' + fail + ' failed');
  if (process.argv.includes('--write-samples')) {
    const fs = require('fs');
    const dir = path.join(__dirname, '..', 'samples');
    fs.mkdirSync(dir, { recursive: true });
    const written = [
      ['Quarterly Operations Report.docx', makeDocx()],
      ['Sales Workbook.xlsx', makeXlsx()],
      ['Launch Plan.pptx', makePptx()],
      ['Annual Summary.pdf', makePdf(true)],
      ['Project Charter.odt', makeOdt()],
      ['contacts.csv', enc.encode('Name,Role,Score\nAna,"Eng, Sr",9\nBo,Ops,7\n')],
      ['memo.rtf', enc.encode('{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\f0\\fs24 Team memo.\\par Ship on Friday.\\par}')],
      ['page.html', enc.encode('<html><head><title>Doc Title</title></head><body><h1>Hello</h1><p>Some <strong>bold</strong> text.</p></body></html>')]
    ];
    for (const [name, bytes] of written) {
      fs.writeFileSync(path.join(dir, name), Buffer.from(bytes));
      console.log('wrote samples/' + name);
    }
  }
  if (process.argv.includes('--dump')) {
    for (const e of entries) console.log('\n\n===== ' + e.source + ' =====\n' + e.aiMarkdown);
  }
  process.exit(fail ? 1 : 0);
})();
