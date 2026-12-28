// Which tasks go out (README.md#怎么用): by state, folder, tag, day, words, star and who does them.

import type { Data, Due, Folder, FolderId, TaskId } from "@nexttodo/plugin";

export type State = "ready" | "waiting" | "paused" | "archived" | "done" | "dropped";
export const STATES: State[] = ["ready", "waiting", "paused", "archived", "done", "dropped"];

/** Which of a task's days `period` is of. */
export type By = "due" | "done" | "created";
/** `past`, before today; `days`, from one to another as picked. */
export type Period = "any" | "past" | "today" | "week" | "lastWeek" | "nextWeek" | "month" | "lastMonth" | "year" | "days";

export interface Pick {
  states: State[];
  /** Folders ticked or not, by their ids, `""` the root's: one not said is as the nearest above it that is, all are where none is. */
  folders: Record<string, boolean>;
  /** Tags one of which, or with `every` each of which, it has; any for none. */
  tags: string[];
  every: boolean;
  by: By;
  period: Period;
  from?: string;
  to?: string;
  /** With a period of the due: those with no due too. */
  undated: boolean;
  /** Words all of which are in its title or description. */
  words: string;
  starred: boolean;
  /** Who it is assigned to, by user id; anyone for none. */
  who: string;
}

export const ALL: Pick = { states: ["ready", "waiting", "paused"], folders: {}, tags: [], every: false, by: "due", period: "any", undated: false, words: "", starred: false, who: "" };

type Task = Data["tasks"][number];

/** A task that goes out; or one time of a repeating one that was done, on that day, with its days as they were that time. */
export interface Entry {
  task: Task;
  state: State;
  due: Due | null;
  /** The day it can be done from. */
  start: string | null;
  /** When it was done, or given up: the time of day where it is known. */
  ended?: { date: string; time?: string };
  /** Of a repeating one's times: which one it is told by, and one of several of it. */
  time?: string;
}

const pad = (n: number) => String(n).padStart(2, "0");
export const dayOf = (d: Date) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
export const at = (ms: number) => {
  const d = new Date(ms);
  return { date: dayOf(d), time: `${pad(d.getHours())}:${pad(d.getMinutes())}` };
};
export const plus = (date: string, days: number) => {
  const [y, m, d] = date.split("-").map(Number);
  const x = new Date(Date.UTC(y, m - 1, d + days));
  return `${x.getUTCFullYear()}-${pad(x.getUTCMonth() + 1)}-${pad(x.getUTCDate())}`;
};
/** The first day of the week `date` is in, weeks starting on `sunday` or on Monday. */
export const weekOf = (date: string, sunday: boolean) => plus(date, -((new Date(`${date}T00:00:00Z`).getUTCDay() + (sunday ? 0 : 6)) % 7));
export const fromSunday = (data: Data) => data.prefs?.week_start === "sunday";

/** The first and last day of `period`, as of day `today`, its weeks from `sunday` or Monday on; open where there is none. */
export function days(p: { period: Period; from?: string; to?: string }, today: string, sunday = false): [string | undefined, string | undefined] {
  const week = weekOf(today, sunday);
  const month = (n: number) => {
    const d = new Date(Date.UTC(Number(today.slice(0, 4)), Number(today.slice(5, 7)) - 1 + n, 1));
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-01`;
  };
  switch (p.period) {
    case "any":
      return [undefined, undefined];
    case "past":
      return [undefined, plus(today, -1)];
    case "today":
      return [today, today];
    case "week":
      return [week, plus(week, 6)];
    case "lastWeek":
      return [plus(week, -7), plus(week, -1)];
    case "nextWeek":
      return [plus(week, 7), plus(week, 13)];
    case "month":
      return [month(0), plus(month(1), -1)];
    case "lastMonth":
      return [month(-1), plus(month(0), -1)];
    case "year":
      return [`${today.slice(0, 4)}-01-01`, `${today.slice(0, 4)}-12-31`];
    case "days":
      return [p.from, p.to];
  }
}

/** The folders of the user's to pick from: not those a plugin keeps out of the folder tree, nor what is in them. */
export function listed(folders: Folder[]): Folder[] {
  const by = new Map(folders.map((f) => [f.id, f]));
  const kept = (f: Folder): boolean => {
    const { plugin } = f;
    if (plugin && (plugin.access === "hidden" || (plugin.show && !plugin.show.includes("tree")))) return false;
    const up = f.parent_id && by.get(f.parent_id);
    return !up || kept(up);
  };
  return folders.filter(kept);
}

/** Whether folder `id` is ticked in `marks`. */
export function ticked(marks: Pick["folders"], id: FolderId | null, by: Map<FolderId, Folder>): boolean {
  for (let f = id; f; f = by.get(f)?.parent_id ?? null) if (f in marks) return marks[f];
  return marks[""] ?? true;
}

/** `marks` with folder `id` and all in it ticked, or not; the root's is all of them. */
export function tick(marks: Pick["folders"], id: FolderId | null, on: boolean, by: Map<FolderId, Folder>): Pick["folders"] {
  if (!id) return on ? {} : { "": false };
  const under = (f: string): boolean => {
    for (let x = by.get(f)?.parent_id ?? null; x; x = by.get(x)?.parent_id ?? null) if (x === id) return true;
    return false;
  };
  const rest = Object.fromEntries(Object.entries(marks).filter(([f]) => f !== id && !under(f)));
  return ticked(rest, id, by) === on ? rest : { ...rest, [id]: on };
}

/** What `pick` lets through of `data`, as of day `today`. */
export function entries(data: Data, pick: Pick, today: string): Entry[] {
  const folders = new Map(listed(data.folders).map((f) => [f.id, f]));
  const archived = (id: FolderId | null) => {
    for (let f = id; f; f = folders.get(f)?.parent_id ?? null) if (folders.get(f)?.archived_at !== undefined) return true;
    return false;
  };
  const done = new Map<TaskId, Data["completions"]>();
  for (const c of data.completions) done.set(c.task_id, [...(done.get(c.task_id) ?? []), c]);
  const words = pick.words.toLowerCase().split(/\s+/).filter(Boolean);
  const [from, to] = days(pick, today, fromSunday(data));
  const within = (e: Entry) => {
    if (pick.period === "any") return true;
    const day = pick.by === "due" ? e.due?.date : pick.by === "done" ? e.ended?.date : at(e.task.created_at).date;
    return day === undefined ? pick.by === "due" && pick.undated : (!from || day >= from) && (!to || day <= to);
  };
  const wanted = new Set(pick.states);
  return data.tasks.flatMap((task) => {
    if (task.folder_id && !folders.has(task.folder_id)) return [];
    if (!ticked(pick.folders, task.folder_id, folders)) return [];
    const has = (tag: string) => !!task.tags?.includes(tag);
    if (pick.tags.length && !(pick.every ? pick.tags.every(has) : pick.tags.some(has))) return [];
    if (pick.starred && !task.starred) return [];
    if (pick.who && !task.assignees.includes(pick.who)) return [];
    const text = `${task.title}\n${task.description}`.toLowerCase();
    if (!words.every((w) => text.includes(w))) return [];
    const state: State = task.status === "paused" && archived(task.folder_id) ? "archived" : task.status;
    const records = done.get(task.id) ?? [];
    const self: Entry = { task, state, due: task.due, start: task.start, ...(task.done_at !== null && { ended: at(task.done_at) }) };
    // That of the time it was done for good, as NextTodo tells it: the last done of the day it is due, unless that one was deleted.
    const last = task.done_at === null || task.dropped ? undefined : records.filter((c) => c.due === task.due?.date).reduce<Done | undefined>((l, c) => (!l || c.again > l.again ? c : l), undefined);
    const ending = last?.deleted ? undefined : last;
    const times = records.flatMap((c): Entry[] => (c.deleted ? [] : [{ ...timeOf(task, c), ...(c === ending && self.ended?.date === c.done && { ended: self.ended }) }]));
    return (ending ? times : [self, ...times]).filter((e) => wanted.has(e.state) && within(e));
  });
}

type Done = Data["completions"][number];

/** `task` that time it was done, its other days as far from the due as they are now. */
function timeOf(task: Task, c: Done): Entry {
  const { due } = task;
  const then = (date: string) => (due ? plus(date, (Date.parse(c.due) - Date.parse(due.date)) / 86_400_000) : date);
  return {
    task,
    state: "done",
    due: { ...due, date: c.due, repeat: undefined, ...(due?.from && { from: { ...due.from, date: then(due.from.date) } }) } as Due,
    start: task.start && then(task.start),
    ended: { date: c.done },
    time: `${c.due} ${c.again}`,
  };
}
