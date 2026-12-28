// What an export is made by, as the page has it set: remembered on this device as it was last, and kept under names with the
// account.

import { ALL, type Pick, type State } from "./pick.ts";
import type { ColumnId, Format, GroupBy, SortBy } from "./table.ts";

export interface Setup {
  pick: Pick;
  format: Format;
  group: GroupBy;
  sort: SortBy;
  /** From left to right. */
  columns: ColumnId[];
  /** Excel's: each group on a sheet of its own. */
  sheets: boolean;
  /** Markdown's: a table rather than a checklist. */
  table: boolean;
}

export const USUAL: Setup = { pick: ALL, format: "xlsx", group: "none", sort: "list", columns: ["title", "state", "folder", "from", "due", "tags", "notes"], sheets: false, table: false };

const DONE: State[] = ["done"];
/** Those there from the start, each what it sets and leaves the rest as it is, but for the days and states. */
export const PRESETS = {
  open: { states: ALL.states, by: "due", period: "any" },
  ahead: { states: ALL.states, by: "due", period: "week" },
  late: { states: ALL.states, by: "due", period: "past" },
  done: { states: DONE, by: "done", period: "week" },
  doneBefore: { states: DONE, by: "done", period: "lastWeek" },
  doneMonth: { states: DONE, by: "done", period: "month" },
  all: { states: ["ready", "waiting", "paused", "archived", "done", "dropped"], by: "due", period: "any" },
} satisfies Record<string, Partial<Pick>>;
export type PresetId = keyof typeof PRESETS;

/** `s` with the days and states of preset `id`, and when each was done among the columns where it is of what was done. */
export function preset(s: Setup, id: PresetId): Setup {
  const { from: _, to: __, ...pick } = s.pick;
  const done = PRESETS[id].by === "done";
  const without = s.columns.filter((c) => c !== "ended");
  const i = without.indexOf("due") + 1;
  return { ...s, pick: { ...pick, undated: false, ...PRESETS[id] }, columns: done ? (s.columns.includes("ended") ? s.columns : [...without.slice(0, i), "ended", ...without.slice(i)]) : s.columns };
}

/** Whether `s` picks days and states as preset `id` does. */
export const isPreset = (s: Setup, id: PresetId) => {
  const p = PRESETS[id];
  return s.pick.by === p.by && s.pick.period === p.period && !s.pick.undated && [...s.pick.states].sort().join() === [...p.states].sort().join();
};

const LAST = "last";
const NAMED = "preset:";

/** As it was last here; one kept by an earlier version is completed. */
export const last = async (): Promise<Setup> => completed(await nt.device.storage.get(LAST));
export const remember = (s: Setup) => nt.device.storage.set(LAST, s as never);
const completed = (v: unknown): Setup => {
  const s = (v ?? {}) as Partial<Setup>;
  return { ...USUAL, ...s, pick: { ...ALL, ...s.pick } };
};

export async function named(): Promise<{ id: string; name: string; setup: Setup }[]> {
  const ids = (await nt.storage.keys()).filter((k) => k.startsWith(NAMED)).sort();
  const all = await Promise.all(ids.map((k) => nt.storage.get(k) as Promise<{ name: string; setup: unknown } | undefined>));
  return all.flatMap((v, i) => (v ? [{ id: ids[i].slice(NAMED.length), name: v.name, setup: completed(v.setup) }] : []));
}
export const keep = (id: string, name: string, setup: Setup) => nt.storage.set(NAMED + id, { name, setup } as never);
export const forget = (id: string) => nt.storage.remove(NAMED + id);
