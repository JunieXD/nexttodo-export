// An Excel workbook, the least of one that Excel, WPS and Numbers open as it is meant (ECMA-376): days as days, the first row in
// place as the rest scrolls, with a filter on each column.

import { strToU8, zipSync } from "fflate";
import { type Cell, written } from "./table.ts";

export interface Page {
  name: string;
  head: string[];
  body: Cell[][];
}

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** How much a cell holds: what is past it isn't in the file. */
export const CELL = 32_767;

/** Characters XML has none of are left out. */
const escaped = (s: string) =>
  s
    .slice(0, CELL)
    .replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");

/** `A`, `B`… `AA`. */
const letters = (n: number): string => (n < 26 ? "" : letters(Math.floor(n / 26) - 1)) + String.fromCharCode(65 + (n % 26));

/** The first day Excel and the calendar count alike: it has a 29th of February in 1900, and nothing before that year. */
const COUNTED = "1900-03-01";

/** Days since the last of 1899, as Excel counts them, the time of day a part of one. */
const serial = ({ date, time }: { date: string; time?: string }) => {
  const [h, m] = (time ?? "00:00").split(":").map(Number);
  return (Date.parse(`${date}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86_400_000 + (h * 60 + m) / 1440;
};

/** The styles in `STYLES`, by their places there. */
const [TEXT, HEAD, DAY, TIME] = [0, 1, 2, 3];
const STYLES = `${XML}<styleSheet ${NS}><numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/><numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd\\ hh:mm"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7EEE9"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

function cell(c: Cell, at: string, style = TEXT): string {
  if (c === null || c === "") return "";
  if (typeof c === "number") return `<c r="${at}" s="${style}"><v>${c}</v></c>`;
  if (typeof c === "object" && c.date >= COUNTED) return `<c r="${at}" s="${c.time ? TIME : DAY}"><v>${serial(c)}</v></c>`;
  return `<c r="${at}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${escaped(written(c))}</t></is></c>`;
}

/** How wide a column is for what is in it, in digits: Chinese characters are two; no wider than reads well. */
function width(cells: Cell[]): number {
  const wide = (c: Cell) => (c === null ? 0 : typeof c === "object" ? (c.time ? 16 : 10) : Math.max(...String(c).split("\n").map((l) => [...l].reduce((n, x) => n + (x > "\u2e80" ? 2 : 1), 0))));
  return Math.min(60, Math.max(6, ...cells.map(wide)) + 2);
}

function sheet({ head, body }: Page): string {
  const last = `${letters(head.length - 1)}${body.length + 1}`;
  const row = (cells: Cell[], n: number, style?: number) => `<row r="${n}">${cells.map((c, i) => cell(c, `${letters(i)}${n}`, style)).join("")}</row>`;
  const cols = head.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${width([h, ...body.map((r) => r[i])])}" customWidth="1"/>`).join("");
  return `${XML}<worksheet ${NS}><dimension ref="A1:${last}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${cols}</cols><sheetData>${row(head, 1, HEAD)}${body.map((r, i) => row(r, i + 2)).join("")}</sheetData><autoFilter ref="A1:${last}"/></worksheet>`;
}

/** Names of sheets as Excel takes them: 31 characters at most, without some, no `\'` at either end, not the one it keeps for itself, none
 * twice whatever the case. */
export function sheetNames(names: string[]): string[] {
  const taken = new Set(["history"]);
  return names.map((name) => {
    const plain = name.replace(/[\\/?*[\]:\u0000-\u001f]/g, " ").replace(/\s+/g, " ").replace(/^[' ]+|[' ]+$/g, "") || "–";
    for (let n = 1; ; n++) {
      const end = n === 1 ? "" : ` ${n}`;
      // Nor half a character.
      const tried = plain.slice(0, 31 - end.length).replace(/[' \uD800-\uDBFF]+$/, "") + end;
      if (taken.has(tried.toLowerCase())) continue;
      taken.add(tried.toLowerCase());
      return tried;
    }
  });
}

export function workbook(pages: Page[]): Uint8Array {
  const names = sheetNames(pages.map((p) => p.name));
  const files: Record<string, string> = {
    "[Content_Types].xml": `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${pages.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`,
    "_rels/.rels": `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${XML}<workbook ${NS} xmlns:r="${REL}"><sheets>${names.map((n, i) => `<sheet name="${escaped(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${pages.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${pages.length + 1}" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
    "xl/styles.xml": STYLES,
    ...Object.fromEntries(pages.map((p, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheet(p)])),
  };
  return zipSync(Object.fromEntries(Object.entries(files).map(([name, s]) => [name, strToU8(s)])));
}
