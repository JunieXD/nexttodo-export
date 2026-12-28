// The tasks as rows: what each column says of one, how they are grouped and in what order.

import type { Data, FolderId, Repeat, TaskId } from "@nexttodo/plugin";
import { type By, type Entry, STATES, at, dayOf, fromSunday, listed, plus, weekOf } from "./pick.ts";
import type { Text } from "./text.ts";

/** What a cell holds: words, a number, a day with maybe a time of day, or nothing. */
export type Cell = string | number | { date: string; time?: string } | null;

export const COLUMNS = ["number", "title", "state", "star", "folder", "tags", "from", "due", "late", "start", "ended", "who", "repeat", "notes", "before", "after", "created", "updated"] as const;
export type ColumnId = (typeof COLUMNS)[number];
export type GroupBy = "none" | "folder" | "state" | "day" | "week" | "month" | "tag" | "who";
export type SortBy = "list" | "due" | "ended" | "created" | "title";
export type Format = "xlsx" | "csv" | "md" | "txt" | "json";

export interface Layout {
  columns: ColumnId[];
  group: GroupBy;
  sort: SortBy;
}

export interface Group {
  /** None where they aren't grouped. */
  name: string | null;
  entries: Entry[];
}

/** What is needed to say what a task is: the names of folders and people, and the other tasks. */
export class About {
  readonly say: Text;
  readonly today: string;
  readonly path = new Map<FolderId, string>();
  /** Where a folder is among the others, as the folder tree has them. */
  private readonly rank = new Map<FolderId | null, number>([[null, 0]]);
  /** By which name each is told, with the username too where two share a name. */
  private readonly who: Map<string, string>;
  private readonly sunday: boolean;
  private readonly before = new Map<TaskId, string[]>();
  private readonly after = new Map<TaskId, string[]>();

  constructor(data: Data, say: Text, today: string) {
    this.say = say;
    this.today = today;
    const folders = listed(data.folders).sort((a, b) => (a.sort_key < b.sort_key ? -1 : 1));
    const under = (parent: FolderId | null, path: string) => {
      for (const f of folders) {
        if (f.parent_id !== parent) continue;
        this.path.set(f.id, path + f.name);
        this.rank.set(f.id, this.rank.size);
        under(f.id, `${path}${f.name} / `);
      }
    };
    under(null, "");
    const shared = (name: string) => data.people.filter((p) => p.display_name === name).length > 1;
    this.who = new Map(data.people.map((p) => [p.id, shared(p.display_name) ? `${p.display_name}${say.open}${p.username}${say.close}` : p.display_name]));
    this.sunday = fromSunday(data);
    const titles = new Map(data.tasks.map((t) => [t.id, t.title]));
    const add = (to: Map<TaskId, string[]>, id: TaskId, of: TaskId) => titles.has(of) && to.set(id, [...(to.get(id) ?? []), titles.get(of)!]);
    for (const d of data.dependencies) {
      add(this.before, d.after, d.before);
      add(this.after, d.before, d.after);
    }
  }

  cell(e: Entry, column: ColumnId): Cell {
    const { task, due } = e;
    const { say } = this;
    const list = (all: string[] | undefined) => (all?.length ? all.join(say.list) : null);
    switch (column) {
      case "number":
        return task.number;
      case "title":
        return task.title;
      case "state":
        return say.states[e.state];
      case "star":
        return task.starred ? say.starred : null;
      case "folder":
        return task.folder_id ? (this.path.get(task.folder_id) ?? null) : say.root;
      case "tags":
        return task.tags?.length ? task.tags.map((t) => `#${t}`).join(" ") : null;
      case "from":
        return due?.from ? { date: due.from.date, time: due.from.time } : null;
      case "due":
        return due && { date: due.date, time: due.time };
      case "late": {
        const day = e.ended?.date ?? this.today;
        const late = due && e.state !== "dropped" ? Math.round((Date.parse(day) - Date.parse(due.date)) / 86_400_000) : 0;
        return late > 0 ? late : null;
      }
      case "start":
        return e.start ? { date: e.start, time: task.start_time } : null;
      case "ended":
        return e.ended ?? null;
      case "who":
        return list(task.assignees.map((id) => this.who.get(id) ?? "").filter(Boolean));
      case "repeat":
        return task.due?.repeat ? repeated(task.due.repeat, task.due.date, say) : null;
      case "notes":
        return task.description || null;
      case "before":
        return list(this.before.get(task.id));
      case "after":
        return list(this.after.get(task.id));
      case "created":
        return at(task.created_at);
      case "updated":
        return at(task.updated_at);
    }
  }

  /** `entries` in order and in their groups, those by day going by `by`; one of several tags in the group of each. */
  groups(entries: Entry[], { group, sort }: Layout, by: By): Group[] {
    const day = (e: Entry) => (by === "due" ? e.due?.date : by === "done" ? e.ended?.date : at(e.task.created_at).date);
    const place = (e: Entry) => this.rank.get(e.task.folder_id) ?? 0;
    const inList = (a: Entry, b: Entry) => place(a) - place(b) || (a.task.sort_key < b.task.sort_key ? -1 : a.task.sort_key > b.task.sort_key ? 1 : (a.time ?? "").localeCompare(b.time ?? ""));
    const time = (x: { date: string; time?: string } | null | undefined) => (x ? `${x.date} ${x.time ?? "24:00"}` : "9999");
    const order: Record<SortBy, (a: Entry, b: Entry) => number> = {
      list: () => 0,
      due: (a, b) => time(a.due).localeCompare(time(b.due)),
      ended: (a, b) => time(a.ended).localeCompare(time(b.ended)),
      created: (a, b) => a.task.created_at - b.task.created_at,
      title: (a, b) => a.task.title.localeCompare(b.task.title, "zh"),
    };
    const sorted = [...entries].sort((a, b) => order[sort](a, b) || inList(a, b));
    if (group === "none") return [{ name: null, entries: sorted }];
    const { say } = this;
    /** The groups it is in: what they go by, and what they are called; none last. */
    const of = (e: Entry): [string, string][] => {
      const d = day(e);
      switch (group) {
        case "folder":
          return [[String(place(e)).padStart(6, "0"), this.cell(e, "folder") as string]];
        case "state":
          return [[String(STATES.indexOf(e.state)), say.states[e.state]]];
        case "day":
          return [d ? [d, d] : ["~", say.noDay]];
        case "week": {
          if (!d) return [["~", say.noDay]];
          const first = weekOf(d, this.sunday);
          return [[first, say.weekOf(first, plus(first, 6))]];
        }
        case "month":
          return [d ? [d.slice(0, 7), d.slice(0, 7)] : ["~", say.noDay]];
        case "tag":
          return e.task.tags?.length ? e.task.tags.map((t) => [t, `#${t}`]) : [["~", say.noTag]];
        case "who":
          return e.task.assignees.length ? e.task.assignees.map((id) => [`${this.who.get(id) ?? ""} ${id}`, this.who.get(id) ?? id]) : [["~", say.noWho]];
      }
    };
    const groups = new Map<string, Group>();
    for (const e of sorted) {
      for (const [key, name] of of(e)) {
        const g = groups.get(key) ?? { name, entries: [] };
        groups.set(key, g);
        g.entries.push(e);
      }
    }
    return [...groups].sort(([a], [b]) => (a === "~" ? 1 : b === "~" ? -1 : a.localeCompare(b, "zh"))).map(([, g]) => g);
  }
}

/** How a task repeats, as its details say it where that is plain: every few days, on days of the week or the month. */
function repeated(r: Repeat, due: string, say: Text): string {
  const { every: words } = say;
  const plain = !r.weeks && !r.nth && !r.lunar && !r.legal && !r.cycle_from;
  const days = [...(r.days ?? [])].sort((a, b) => a - b);
  const label = !plain
    ? words.other
    : r.unit === "day"
      ? words.day(r.every)
      : r.unit === "week"
        ? words.week(r.every, days.map((d) => words.weekdays[d - 1]).join(say.list))
        : r.every % 12 === 0 && days.length < 2 && (!days.length || days[0] === Number(due.slice(8)))
          ? words.year(r.every / 12)
          : words.month(r.every, days.join(say.list));
  return r.until ? words.until(label, r.until) : label;
}

export const today = () => dayOf(new Date());

/** A day as `2026-12-28 18:00`. */
export const written = (c: Cell): string => (c === null ? "" : typeof c === "object" ? [c.date, c.time].filter(Boolean).join(" ") : String(c));
