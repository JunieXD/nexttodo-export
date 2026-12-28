// The page: what to export and how, what comes of it, and out with it (README.md#怎么用).

import type { Data, FolderId } from "@nexttodo/plugin";
import { button, chip, el, link, row, run, segmented, select, slot, toggle } from "./dom.ts";
import { type Sheet, json, markdownList, markdownTable, rows, separated, text } from "./formats.ts";
import { type Pick, STATES, entries, listed, tick, ticked } from "./pick.ts";
import { PRESETS, type PresetId, type Setup, forget, isPreset, keep, last, named, preset, remember } from "./setup.ts";
import { About, COLUMNS, type ColumnId, type Format, type GroupBy, today, written } from "./table.ts";
import { say } from "./text.ts";
import { CELL, workbook } from "./xlsx.ts";
import "./style.css";

const page = document.querySelector<HTMLElement>("#page")!;

let setup: Setup;
let data: Data;
let kept: Awaited<ReturnType<typeof named>> = [];
/** Has the first page show what comes of it anew, and leaves the rest as it is. */
let refresh = () => {};
/** Below the first page: the folders, the tags, the columns, or a name to keep it under. */
let level: { at: "folders" | "tags" | "columns" | "name"; drop: () => void } | null = null;

function go(at: "folders" | "tags" | "columns" | "name", title: string) {
  const drop = nt.ui.onBack(() => {
    level = null;
    draw();
  }, { title });
  level = { at, drop };
  draw();
}
function home() {
  level?.drop();
  level = null;
  draw();
}

/** Sets part of it, and shows it. */
function set(to: Partial<Setup>) {
  setup = { ...setup, ...to };
  void remember(setup);
  draw();
}
const pick = (to: Partial<Pick>) => set({ pick: { ...setup.pick, ...to } });

/** What comes of it as it is set. */
function made(): Sheet & { count: number } {
  const about = new About(data, say(), today());
  const taken = entries(data, setup.pick, today());
  return { about, columns: setup.columns, groups: about.groups(taken, setup, setup.pick.by), by: setup.group, count: taken.length };
}

const FORMATS: Format[] = ["xlsx", "csv", "md", "txt", "json"];
const TYPES: Record<Format, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  csv: "text/csv;charset=utf-8",
  md: "text/markdown;charset=utf-8",
  txt: "text/plain;charset=utf-8",
  json: "application/json",
};

/** What the file holds as text; of an Excel one, what pastes into it. */
function asText(sheet: Sheet): string {
  switch (setup.format) {
    case "xlsx":
      return separated(sheet, "\t");
    case "csv":
      return separated(sheet, ",");
    case "md":
      return setup.table ? markdownTable(sheet) : markdownList(sheet);
    case "txt":
      return text(sheet);
    case "json":
      return json(sheet);
  }
}

function file(sheet: Sheet): { name: string; blob: File } {
  const t = say();
  const usual = (Object.keys(PRESETS) as PresetId[]).find((id) => isPreset(setup, id));
  const what = kept.find((k) => JSON.stringify(k.setup) === JSON.stringify(setup))?.name ?? (usual && usual !== "all" ? t.usual[usual] : t.tasks);
  const name = `${t.fileName(what.replace(/[\\/:*?"<>|]/g, " ").trim() || t.tasks, today())}.${setup.format}`;
  const parts = (): BlobPart[] => {
    if (setup.format !== "xlsx") return [setup.format === "csv" ? "\uFEFF" : "", asText(sheet)];
    const apart = setup.sheets && sheet.by !== "none";
    const pages = apart ? sheet.groups.map((g) => ({ name: g.name!, ...rows({ ...sheet, groups: [g], by: "none" }) })) : [{ name: what, ...rows(sheet) }];
    return [workbook(pages) as Uint8Array<ArrayBuffer>];
  };
  return { name, blob: new File(parts(), name, { type: TYPES[setup.format] }) };
}

function draw() {
  page.replaceChildren(...(level ? LEVELS[level.at]() : front()));
}

function front(): Node[] {
  const t = say();
  const { pick: p } = setup;
  const chosen = kept.find((k) => JSON.stringify(k.setup) === JSON.stringify(setup));
  const presets = el(
    "div",
    { class: "chips presets" },
    ...kept.map((k) => chip(k.name, k === chosen, () => set(k.setup))),
    ...(Object.keys(PRESETS) as PresetId[]).map((id) => chip(t.usual[id], !chosen && isPreset(setup, id), () => set(preset(setup, id)))),
  );
  const folders = new Map(listed(data.folders).map((f) => [f.id, f]));
  const on = [...folders.keys()].filter((f) => ticked(p.folders, f, folders)).length;
  const tags = allTags();
  const words = el("input", { type: "search", value: p.words, placeholder: t.wordsHint, "aria-label": t.words });
  words.addEventListener("input", () => {
    setup = { ...setup, pick: { ...setup.pick, words: words.value } };
    void remember(setup);
    refresh();
  });
  const date = el(
    "span",
    { slot: "end", class: "pair" },
    select(t.by, p.by, (by) => pick({ by })),
    select(t.periods, p.period, (period) => pick({ period, ...(period === "days" && !p.from && !p.to && { from: today(), to: today() }) })),
  );
  const day = (side: "from" | "to") =>
    button(p[side] ?? t.periods.any, async () => {
      const picked = await nt.ui.pickDate();
      if (!picked) return;
      const [from, to] = side === "from" ? [picked, p.to && p.to < picked ? picked : p.to] : [p.from && p.from > picked ? picked : p.from, picked];
      pick({ from, to });
    }, "tonal");
  const people = Object.fromEntries([["", t.anyone], ...data.people.map((x) => [x.id, x.display_name])]);
  const shown = el("div", {}, ...preview());
  refresh = () => shown.replaceChildren(...preview());
  return [
    presets,
    el(
      "nt-card",
      { label: t.which },
      el("div", { class: "chips pad", role: "group", "aria-label": t.state }, ...STATES.map((s) => chip(t.states[s], p.states.includes(s), () => pick({ states: STATES.filter((x) => (x === s) !== p.states.includes(x)) })))),
      row(t.date, date),
      ...(p.period === "days" ? [el("div", { class: "days pad" }, day("from"), "–", day("to"))] : []),
      ...(p.by === "due" && p.period !== "any" ? [toggle(t.undated, undefined, p.undated, (undated) => pick({ undated }))] : []),
      link(t.folders, on === folders.size && ticked(p.folders, null, folders) ? t.allFolders : t.someFolders(on, folders.size), () => go("folders", t.folders)),
      ...(tags.length ? [link(t.tags, p.tags.length ? p.tags.map((x) => `#${x}`).join(" ") : t.anyone, () => go("tags", t.tags))] : []),
      ...(data.people.length > 1 ? [row(t.whoOnly, select(people, p.who, (who) => pick({ who }), { slot: "end" }))] : []),
      toggle(t.starredOnly, undefined, p.starred, (starred) => pick({ starred })),
      el("div", { class: "pad" }, words),
    ),
    el(
      "nt-card",
      { label: t.how },
      el("div", { class: "chips pad", role: "group", "aria-label": t.format }, ...FORMATS.map((f) => chip(t.formats[f], f === setup.format, () => set({ format: f })))),
      row(t.groupBy, select(t.groups, setup.group, (group: GroupBy) => set({ group }), { slot: "end" })),
      row(t.sortBy, select(t.sorts, setup.sort, (sort) => set({ sort }), { slot: "end" })),
      link(t.columnsLabel, t.columnsCount(setup.columns.length), () => go("columns", t.columnsLabel)),
      ...(setup.format === "xlsx" && setup.group !== "none" ? [toggle(t.sheets, undefined, setup.sheets, (sheets) => set({ sheets }))] : []),
      ...(setup.format === "md" ? [toggle(t.asTable, t.asTableSub, setup.table, (table) => set({ table }))] : []),
      ...(chosen ? [] : [link(t.savePreset, "", () => go("name", t.savePreset))]),
    ),
    shown,
  ];
}

/** How much of it is shown: a page or so. */
const [ROWS, LETTERS] = [30, 3000];
/** How many characters `nt.device.copy` takes. */
const COPIED = 100_000;

/** The first `n` entries of `sheet`: of thousands, the whole of it takes long to write. */
function first(sheet: Sheet, n: number): Sheet {
  let left = n;
  const groups = sheet.groups.map((g) => {
    const entries = g.entries.slice(0, left);
    left -= entries.length;
    return { ...g, entries };
  });
  return { ...sheet, groups: groups.filter((g) => g.entries.length) };
}

function preview(): Node[] {
  const t = say();
  const sheet = made();
  if (!sheet.count) return [el("nt-card", { label: t.preview(0) }, el("nt-empty", {}, t.nothing))];
  const table = setup.format === "xlsx" || setup.format === "csv";
  const { head, body } = rows(table ? sheet : { ...sheet, groups: [] });
  const shown = table
    ? el(
        "div",
        { class: "sheet" },
        el("table", {}, el("thead", {}, el("tr", {}, ...head.map((h) => el("th", {}, h)))), el("tbody", {}, ...body.slice(0, ROWS).map((r) => el("tr", {}, ...r.map((c) => el("td", {}, written(c).split("\n")[0])))))),
      )
    : el("pre", {}, asText(first(sheet, ROWS)).slice(0, LETTERS));
  const cut = setup.format === "xlsx" ? body.flat().filter((c) => typeof c === "string" && c.length > CELL).length : 0;
  const more = [...(body.length > ROWS ? [t.previewMore(body.length - ROWS)] : []), ...(cut ? [t.cut(cut)] : [])].map((s) => slot("note", s));
  const out = el(
    "div",
    { class: "actions" },
    button(t.copy, async () => {
      const all = asText(sheet);
      if (all.length > 2 * COPIED || [...all].length > COPIED) throw new Error(t.tooLong);
      await nt.device.copy(all);
      await nt.ui.toast(setup.format === "xlsx" ? t.copiedCells : t.copied);
    }, "text"),
    ...(nt.context.can.share ? [button(t.share, () => nt.device.share({ files: [file(sheet).blob] }), "text")] : []),
    button(t.saveFile, () => {
      const { name, blob } = file(sheet);
      return nt.files.save(blob, name);
    }),
  );
  return [out, el("nt-card", { label: t.preview(sheet.count) }, shown, ...more)];
}

const allTags = () => [...new Set([...setup.pick.tags, ...data.tasks.flatMap((x) => x.tags ?? [])])].sort((a, b) => a.localeCompare(b, "zh"));

const LEVELS = {
  folders(): Node[] {
    const t = say();
    const marks = setup.pick.folders;
    const all = listed(data.folders).sort((a, b) => (a.sort_key < b.sort_key ? -1 : 1));
    const by = new Map(all.map((f) => [f.id, f]));
    const one = (id: FolderId | null, name: string, depth: number, icon?: Node) => {
      const r = toggle(name, undefined, ticked(marks, id, by), (on) => pick({ folders: tick(marks, id, on, by) }));
      r.style.setProperty("--depth", String(depth));
      if (icon) r.prepend(icon);
      return r;
    };
    const under = (parent: FolderId | null, depth: number): Node[] =>
      all.filter((f) => f.parent_id === parent).flatMap((f) => [one(f.id, f.name, depth, el("nt-glyph", { ...(f.icon && { icon: f.icon }), ...(f.color && { color: f.color }), size: "18" })), ...under(f.id, depth + 1)]);
    return [el("nt-card", { class: "tree" }, one(null, t.root, 0), ...under(null, 1), slot("note", t.foldersNote))];
  },
  tags(): Node[] {
    const t = say();
    const { tags, every } = setup.pick;
    return [
      el(
        "nt-card",
        {},
        el("div", { class: "chips pad" }, ...allTags().map((x) => chip(`#${x}`, tags.includes(x), () => pick({ tags: tags.includes(x) ? tags.filter((o) => o !== x) : [...tags, x] })))),
        ...(tags.length > 1 ? [el("div", { class: "pad" }, segmented({ any: t.anyTag, every: t.everyTag }, every ? "every" : "any", (v) => pick({ every: v === "every" })))] : []),
      ),
    ];
  },
  columns(): Node[] {
    const t = say();
    const { columns } = setup;
    const move = (c: ColumnId, by: 1 | -1) => {
      const to = [...columns];
      const i = to.indexOf(c);
      [to[i], to[i + by]] = [to[i + by], to[i]];
      set({ columns: to });
    };
    const arrow = (c: ColumnId, by: 1 | -1) => {
      const b = el("button", { type: "button", class: "move", "aria-label": `${t.columns[c]} ${by < 0 ? "↑" : "↓"}` }, by < 0 ? "↑" : "↓");
      b.disabled = columns[columns.indexOf(c) + by] === undefined;
      b.addEventListener("click", () => move(c, by));
      return b;
    };
    const on = columns.map((c) => {
      const r = toggle(t.columns[c], undefined, true, () => set({ columns: columns.filter((x) => x !== c) }));
      r.insertBefore(slot("end", arrow(c, -1), arrow(c, 1)), r.lastChild);
      // The last one stays: a file has to have one.
      if (columns.length === 1) r.querySelector("nt-switch")!.setAttribute("disabled", "");
      return r;
    });
    const off = COLUMNS.filter((c) => !columns.includes(c)).map((c) => toggle(t.columns[c], undefined, false, () => set({ columns: [...columns, c] })));
    return [el("nt-card", {}, ...on, slot("note", t.columnsNote)), ...(off.length ? [el("nt-card", {}, ...off)] : [])];
  },
  name(): Node[] {
    const t = say();
    const input = el("input", { type: "text", maxlength: "30", placeholder: t.presetName, "aria-label": t.presetName });
    const save = async () => {
      const name = input.value.trim();
      if (!name) return input.focus();
      await keep(kept.find((k) => k.name === name)?.id ?? nt.id(), name, setup);
      kept = await named();
      home();
    };
    input.addEventListener("keydown", (e) => e.key === "Enter" && !e.isComposing && run(save)());
    const mine = kept.map((k) =>
      row(
        k.name,
        (() => {
          const b = button(t.remove, async () => {
            if (!(await nt.ui.confirm(t.removeAsk(k.name)))) return;
            await forget(k.id);
            kept = await named();
            draw();
          }, "text");
          b.slot = "end";
          return b;
        })(),
      ),
    );
    requestAnimationFrame(() => input.focus());
    return [
      el("nt-card", {}, el("div", { class: "pad" }, input), slot("note", t.presetNote)),
      el("div", { class: "actions" }, button(t.save, save)),
      ...(mine.length ? [el("nt-card", { label: t.presets }, ...mine)] : []),
    ];
  },
};

/** With the tasks as they are now; what is being typed is let be. */
async function read() {
  [data, kept] = await Promise.all([nt.data(), named()]);
  if (document.activeElement?.localName !== "input") draw();
  else if (!level) refresh();
}

run(async () => {
  setup = await last();
  await read();
  nt.on("data", run(read));
  nt.on("context", draw);
})();
