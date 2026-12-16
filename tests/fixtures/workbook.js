// Libro sintético con la misma forma que la hoja Registro (sin datos reales).
// Lo usan las pruebas que corren en GitHub Actions, donde no está el Excel de verdad.
import { zipSync, strToU8 } from '../../vendor/fflate.js';
import { dateToSerial } from '../../excel.js';

const STRINGS = ['Fecha', 'Concepto', 'Netto', 'Alquiler', 'Payslip', 'Amazon pedido', 'Fakta'];

// [fecha, concepto, DKK (G) | null, EUR (H) si no hay DKK, banderas manuales]
const ROWS = [
  ['2025-01-06', 'Netto', 74.33, null, {}],
  ['2025-01-10', 'Alquiler', 7433, null, { I: 1 }],
  ['2025-02-03', 'Payslip', null, 3000, { AE: 1 }],
  ['2025-02-14', 'Amazon pedido', null, 40, { O: 1 }],
  ['2025-03-01', 'Fakta', 148.66, null, {}],
];
export const FREE_ROWS = 3;
export const LAST_ROW = 1 + ROWS.length + FREE_ROWS;

function kFormula(r) {
  return `IF(OR(E${r}=&quot;Netto&quot;,E${r}=&quot;Fakta&quot;),1,0)`;
}

function acFormula(r) {
  return `IF(AND(I${r}=0,K${r}=0,O${r}=0,AE${r}=0),1,0)`;
}

function dataRow(r, [date, concept, dkk, eurValue, flags]) {
  const cells = [];
  cells.push(`<c r="B${r}" s="2"><v>${dateToSerial(date)}</v></c>`);
  cells.push(`<c r="E${r}" t="s"><v>${STRINGS.indexOf(concept)}</v></c>`);
  if (dkk != null) {
    cells.push(`<c r="G${r}" s="14"><v>${dkk}</v></c>`);
    if (r === 2) cells.push(`<c r="H${r}" s="7"><f t="shared" ref="H2:H3" si="0">G2/7.433</f><v>${dkk / 7.433}</v></c>`);
    else if (r === 3) cells.push(`<c r="H${r}" s="7"><f t="shared" si="0"/><v>${dkk / 7.433}</v></c>`);
    else cells.push(`<c r="H${r}" s="7"><f>G${r}/7.433</f><v>${dkk / 7.433}</v></c>`);
  } else {
    cells.push(`<c r="H${r}" s="7"><v>${eurValue}</v></c>`);
  }
  cells.push(`<c r="I${r}" s="8"><v>${flags.I || 0}</v></c>`);
  cells.push(r === 2
    ? `<c r="K2" s="8"><f t="shared" ref="K2:K${LAST_ROW}" si="1">${kFormula(2)}</f><v>0</v></c>`
    : `<c r="K${r}" s="8"><f t="shared" si="1"/><v>0</v></c>`);
  cells.push(`<c r="O${r}" s="8"><v>${flags.O || 0}</v></c>`);
  cells.push(`<c r="AC${r}" s="8"><f>${acFormula(r)}</f><v>0</v></c>`);
  cells.push(`<c r="AE${r}" s="8"><v>${flags.AE || 0}</v></c>`);
  return `<row r="${r}">${cells.join('')}</row>`;
}

function freeRow(r) {
  const first = 2 + ROWS.length;
  const cells = [
    `<c r="B${r}" s="2"/>`,
    r === first
      ? `<c r="H${r}" s="7"><f t="shared" ref="H${first}:H${LAST_ROW}" si="2">G${r}/7.433</f><v>0</v></c>`
      : `<c r="H${r}" s="7"><f t="shared" si="2"/><v>0</v></c>`,
    `<c r="I${r}" s="8"><v>0</v></c>`,
    `<c r="K${r}" s="8"><f t="shared" si="1"/><v>0</v></c>`,
    `<c r="O${r}" s="8"><v>0</v></c>`,
    `<c r="AC${r}" s="8"><f>${acFormula(r)}</f><v>0</v></c>`,
    `<c r="AE${r}" s="8"><v>0</v></c>`,
  ];
  return `<row r="${r}">${cells.join('')}</row>`;
}

export function makeWorkbook() {
  const rows = [`<row r="1"><c r="B1" t="s"><v>0</v></c><c r="E1" t="s"><v>1</v></c></row>`];
  ROWS.forEach((row, i) => rows.push(dataRow(i + 2, row)));
  for (let r = 2 + ROWS.length; r <= LAST_ROW; r++) rows.push(freeRow(r));
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const files = {
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="Registro" sheetId="1" r:id="rId1"/><sheet name="Resumen Monthly" sheetId="3" r:id="rId3"/></sheets><calcPr calcId="191029"/></workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId3" Type="${rel}/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId4" Type="${rel}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    'xl/sharedStrings.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst ${ns} count="${STRINGS.length}" uniqueCount="${STRINGS.length}">${STRINGS.map((s) => `<si><t>${s}</t></si>`).join('')}</sst>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${ns}><dimension ref="A1:AE${LAST_ROW}"/><sheetData>${rows.join('')}</sheetData></worksheet>`,
    'xl/worksheets/sheet3.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${ns}><sheetData><row r="72"><c r="Y72"><v>${LAST_ROW}</v></c></row></sheetData></worksheet>`,
  };
  const out = {};
  for (const [name, text] of Object.entries(files)) out[name] = strToU8(text);
  return zipSync(out);
}
