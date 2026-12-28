// The rows as text: for spreadsheets, for reading, for an AI, and for programs.

import type { About, ColumnId, Group, GroupBy } from "./table.ts";
import { type Cell, written } from "./table.ts";
import type { Entry } from "./pick.ts";

export interface Sheet {
  about: About;
  columns: ColumnId[];
  groups: Group[];
  by: GroupBy;
}

/** Each entry's cells, its group's name first where they are grouped by what none of the columns says. */
export function rows({ about, columns, groups, by }: Sheet): { head: string[]; body: Cell[][] } {
  const first = by !== "none" && !(columns as string[]).includes(by);
  return {
    head: [...(first ? [about.say.groups[by]] : []), ...columns.map((c) => about.say.columns[c])],
    body: groups.flatMap((g) => g.entries.map((e) => [...(first ? [g.name] : []), ...columns.map((c) => about.cell(e, c))])),
  };
}

/** What a spreadsheet would take for a formula, `=`, `+`, `-` or `@` first, is told to be text; a number stays one. */
const plain = (s: string) => (/^[=+\-@\t\r]/.test(s) && !/^[+-]?\d+([.,]\d+)?$/.test(s) ? `'${s}` : s);

/** By commas, or tabs for pasting into a spreadsheet, as they and `"` and line ends are read back. */
export function separated(sheet: Sheet, by: "," | "\t"): string {
  const { head, body } = rows(sheet);
  const cell = (c: Cell) => {
    const s = plain(written(c));
    return new RegExp(`["\n\r${by}]`).test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  return [head, ...body].map((r) => r.map(cell).join(by)).join("\r\n") + "\r\n";
}

/** What `text` has that Markdown would read otherwise, at the start of a line or in it, kept as it is. */
const literal = (text: string) => text.replace(/([\\`*_[\]<>|])/g, "\\$1").replace(/^(\s*)([#+-]|\d+[.)])(\s)/, "$1\\$2$3");

export function markdownTable(sheet: Sheet): string {
  const line = (cells: string[]) => `| ${cells.join(" | ")} |`;
  // A description is Markdown itself.
  const one = (c: Cell, i: number) => (sheet.columns[i] === "notes" ? written(c).trim().replace(/\|/g, "\\|") : literal(written(c))).replace(/\s*\n\s*/g, "<br>");
  return sections(sheet, (group) => {
    const { head, body } = rows({ ...sheet, groups: [group], by: "none" });
    return [line(head), line(head.map(() => "---")), ...body.map((r) => line(r.map(one)))].join("\n");
  });
}

/** The groups under their names, each as `write` has it. */
const sections = ({ groups }: Sheet, write: (g: Group) => string) => `${groups.map((g) => (g.name === null ? write(g) : `## ${literal(g.name)}\n\n${write(g)}`)).join("\n\n")}\n`;

/** What is said of an entry after its title: each column with its name, but for those that speak for themselves; not what its group
 * is called. */
function details(e: Entry, { about, columns, by }: Sheet, text: (s: string) => string): string {
  const { say } = about;
  const elsewhere: (ColumnId | GroupBy)[] = ["title", "notes", "before", "after", by];
  const said = columns.flatMap((c) => {
    if (elsewhere.includes(c)) return [];
    const value = text(written(about.cell(e, c)));
    if (!value) return [];
    return c === "tags" || c === "folder" || c === "repeat" || c === "state" ? [value] : c === "number" ? [`#${value}`] : c === "star" ? ["★"] : [`${say.columns[c]} ${value}`];
  });
  return said.length ? `${say.open}${said.join(say.comma)}${say.close}` : "";
}

/** What goes under it: what comes first, what then, and its description. */
function below(e: Entry, { about, columns }: Sheet, text: (s: string) => string): string[] {
  const { say } = about;
  const links = (["before", "after"] as const).flatMap((c) => {
    const titles = columns.includes(c) && about.cell(e, c);
    return titles ? [(c === "before" ? say.first : say.then)(text(titles as string))] : [];
  });
  return [...links, ...(columns.includes("notes") && e.task.description ? e.task.description.trim().split("\n") : [])];
}

/** A checklist: those done ticked, a description as it is, Markdown, under its task. */
export const markdownList = (sheet: Sheet) =>
  sections(sheet, (group) =>
    group.entries
      .map((e) => {
        const ended = e.state === "done" || e.state === "dropped";
        const title = literal(e.task.title);
        const line = `- [${ended ? "x" : " "}] ${e.state === "dropped" ? `~~${title}~~` : title}${details(e, sheet, literal)}`;
        return [line, ...below(e, sheet, literal).map((l) => (l.trim() ? `  ${l}` : ""))].join("\n");
      })
      .join("\n"),
  );

export const text = (sheet: Sheet) =>
  `${sheet.groups
    .map((g) =>
      [
        ...(g.name === null ? [] : [`【${g.name}】`]),
        ...g.entries.flatMap((e) => [`${e.state === "done" ? "✓" : e.state === "dropped" ? "✗" : "·"} ${e.task.title}${details(e, sheet, (s) => s)}`, ...below(e, sheet, (s) => s).map((l) => (l.trim() ? `    ${l}` : ""))]),
      ].join("\n"),
    )
    .join("\n\n")}\n`;

/** Each a record by the columns' own names, the same in every language, with what is empty left out. */
export function json(sheet: Sheet): string {
  const { about, columns, by } = sheet;
  const value = (e: Entry, c: ColumnId) => {
    if (c === "state") return e.state;
    if (c === "star") return e.task.starred || undefined;
    if (c === "tags") return e.task.tags?.length ? e.task.tags : undefined;
    const cell = about.cell(e, c);
    return cell === null ? undefined : typeof cell === "object" ? (cell.time ? `${cell.date}T${cell.time}` : cell.date) : cell;
  };
  const records = sheet.groups.flatMap((g) => g.entries.map((e) => ({ ...(by !== "none" && { group: g.name }), ...Object.fromEntries(columns.map((c) => [c, value(e, c)])) })));
  return `${JSON.stringify(records, null, 2)}\n`;
}
