// What an export takes and what its files hold, as of Monday 2026-12-28 in Asia/Shanghai (package.json's `test`).

import assert from "node:assert/strict";
import { test } from "node:test";
import type { Data } from "@nexttodo/plugin";
import { strFromU8, unzipSync } from "fflate";
import { json, markdownList, markdownTable, rows, separated, text } from "../src/formats.ts";
import { ALL, type Pick, days, entries, tick, ticked } from "../src/pick.ts";
import { About, type ColumnId, type Layout } from "../src/table.ts";
import { TEXT } from "../src/text.ts";
import { sheetNames, workbook } from "../src/xlsx.ts";

const TODAY = "2026-12-28";
const ms = (s: string) => new Date(s).getTime();
type Task = Data["tasks"][number];

let k = 0;
const folder = (id: string, name: string, parent_id: string | null = null, more = {}) => ({ id, name, parent_id, sort_key: `k${++k}`, color: null, icon: null, description: "", created_at: 0, updated_at: 0, ...more });
let n = 0;
const task = (title: string, more: Partial<Task> = {}): Task =>
  ({ id: title, number: ++n, folder_id: null, title, description: "", done_at: null, dropped: false, start: null, due: null, sort_key: `a${String(n).padStart(3, "0")}`, created_at: ms("2026-12-01T09:00"), updated_at: ms("2026-12-02T10:30"), assignees: [], created_by: "me", updated_by: "me", created_via: null, updated_via: null, status: more.done_at ? (more.dropped ? "dropped" : "done") : "ready", ...more }) as Task;

const report = task("写周报", { folder_id: "week", due: { date: "2026-12-30", time: "18:00" }, tags: ["重要", "周五"], description: "- 上周\n- 下周", starred: true, status: "waiting" });
const data = {
  user: { id: "me" },
  folders: [folder("work", "工作"), folder("week", "周报", "work"), folder("life", "生活"), folder("old", "旧项目", null, { archived_at: 1 }), folder("cal", "日历：课表", null, { plugin: { id: "x", access: "view", show: ["calendar"] } })],
  tasks: [
    task("看牙"),
    task("收集数据", { folder_id: "work", due: { date: "2026-12-20" } }),
    report,
    task("交电费", { folder_id: "life", done_at: ms("2026-12-23T20:15"), due: { date: "2026-12-22" } }),
    task("学吉他", { folder_id: "life", done_at: ms("2026-12-24T08:00"), dropped: true }),
    task("跑步", { folder_id: "life", due: { date: "2026-12-29", repeat: { every: 1, unit: "week", from: "due", days: [2, 4] } } }),
    task("整理旧账", { folder_id: "old", status: "paused" }),
    task("高数课", { folder_id: "cal" }),
    task("=1+1 | <b>"),
  ],
  dependencies: [{ before: "收集数据", after: "写周报", created_at: 0 }],
  completions: [
    { task_id: "跑步", due: "2026-12-22", done: "2026-12-22", again: 0 },
    { task_id: "跑步", due: "2026-12-24", done: "2026-12-25", again: 0 },
    { task_id: "跑步", due: "2026-12-17", done: "2026-12-17", again: 0, deleted: true },
  ],
  shares: [],
  people: [{ id: "me", username: "me", display_name: "我" }],
  attachments: [],
} as unknown as Data;

const taken = (pick: Partial<Pick>) => entries(data, { ...ALL, ...pick }, TODAY).map((e) => (e.time ? `${e.task.title}@${e.ended!.date}` : e.task.title));

test("to do, but for what is archived and what a plugin keeps out of the folder tree", () => {
  assert.deepEqual(taken({}), ["看牙", "收集数据", "写周报", "跑步", "=1+1 | <b>"]);
  assert.deepEqual(taken({ states: ["archived"] }), ["整理旧账"]);
});

test("done last week: each time of what repeats on the day it was done, and what was given up only when asked for", () => {
  const week = { by: "done", period: "lastWeek" } as const;
  assert.deepEqual(taken({ states: ["done"], ...week }), ["交电费", "跑步@2026-12-22", "跑步@2026-12-25"]);
  assert.deepEqual(taken({ states: ["done", "dropped"], ...week }), ["交电费", "学吉他", "跑步@2026-12-22", "跑步@2026-12-25"]);
});

test("a time done has its days as they were then; done for good, it is once, the day it was", () => {
  const trip = (more: Partial<Task>) => task("值班", { start: "2026-12-27", due: { date: "2026-12-29", from: { date: "2026-12-28" }, repeat: { every: 1, unit: "week", from: "due" } }, ...more });
  const record = (due: string, done: string, more = {}) => ({ task_id: "值班", due, done, again: 0, ...more });
  const of = (t: Task, completions: unknown[]) =>
    entries({ ...data, tasks: [t], completions } as unknown as Data, { ...ALL, states: ["ready", "done"] }, TODAY).map((e) => `${e.state} ${e.start} ${e.due!.from!.date} ${e.due!.date} ${e.ended ? `${e.ended.date} ${e.ended.time ?? ""}` : ""}`.trim());
  assert.deepEqual(of(trip({}), [record("2026-12-22", "2026-12-23")]), ["ready 2026-12-27 2026-12-28 2026-12-29", "done 2026-12-20 2026-12-21 2026-12-22 2026-12-23"]);
  const over = trip({ done_at: ms("2026-12-28T09:00") });
  // Another time of it done the same day; the last one taken in a day later than it was done; that record deleted.
  assert.equal(of(over, [record("2026-12-22", "2026-12-28")]).length, 2);
  assert.deepEqual(of(over, [record("2026-12-29", "2026-12-27")]), ["done 2026-12-27 2026-12-28 2026-12-29 2026-12-27"]);
  assert.deepEqual(of(over, [record("2026-12-29", "2026-12-28")]), ["done 2026-12-27 2026-12-28 2026-12-29 2026-12-28 09:00"]);
  assert.deepEqual(of(over, [record("2026-12-29", "2026-12-28", { deleted: true })]), ["done 2026-12-27 2026-12-28 2026-12-29 2026-12-28 09:00"]);
});

test("by tag, day, words, star and folder", () => {
  assert.deepEqual(taken({ tags: ["重要", "没有"] }), ["写周报"]);
  assert.deepEqual(taken({ tags: ["重要", "没有"], every: true }), []);
  assert.deepEqual(taken({ period: "past" }), ["收集数据"]);
  assert.deepEqual(taken({ period: "week" }), ["写周报", "跑步"]);
  assert.deepEqual(taken({ period: "week", undated: true }), ["看牙", "写周报", "跑步", "=1+1 | <b>"]);
  assert.deepEqual([taken({ words: "周 下周" }), taken({ starred: true })], [["写周报"], ["写周报"]]);
});

test("a folder turned off takes those in it along, one in it on again; new ones go with the one they are in", () => {
  const by = new Map(data.folders.map((f) => [f.id, f]));
  const off = tick({}, "work", false, by);
  assert.deepEqual(taken({ folders: off }), ["看牙", "跑步", "=1+1 | <b>"]);
  const one = tick(off, "week", true, by);
  assert.deepEqual([one, taken({ folders: one })], [{ work: false, week: true }, ["看牙", "写周报", "跑步", "=1+1 | <b>"]]);
  assert.deepEqual(tick(one, "work", true, by), {});
  const none = tick({}, null, false, by);
  assert.deepEqual([taken({ folders: none }), taken({ folders: tick(none, "work", true, by) })], [[], ["收集数据", "写周报"]]);
  assert.equal(ticked(tick(none, "work", true, by), "week", by), true);
});

test("weeks and months as the calendar has them", () => {
  assert.deepEqual(days({ period: "week" }, TODAY), ["2026-12-28", "2027-01-03"]);
  assert.deepEqual(days({ period: "week" }, TODAY, true), ["2026-12-27", "2027-01-02"]);
  assert.deepEqual([days({ period: "nextWeek" }, TODAY), days({ period: "lastMonth" }, "2027-01-15"), days({ period: "month" }, "2027-02-10")], [
    ["2027-01-04", "2027-01-10"],
    ["2026-12-01", "2026-12-31"],
    ["2027-02-01", "2027-02-28"],
  ]);
});

const sheet = (pick: Partial<Pick>, columns: ColumnId[], layout: Partial<Layout> = {}) => {
  const about = new About(data, TEXT.zh, TODAY);
  const full: Layout = { columns, group: "none", sort: "list", ...layout };
  const groups = about.groups(entries(data, { ...ALL, ...pick }, TODAY), full, pick.by ?? "due");
  return { about, columns, groups, by: full.group };
};

test("each column says what the task's details do", () => {
  const { head, body } = rows(sheet({ words: "周报" }, ["title", "state", "star", "folder", "tags", "due", "repeat", "before", "created"]));
  assert.deepEqual(head, ["标题", "状态", "标星", "文件夹", "标签", "截止", "重复", "前置", "新建时间"]);
  assert.deepEqual(body, [["写周报", "等待中", "是", "工作 / 周报", "#重要 #周五", { date: "2026-12-30", time: "18:00" }, null, "收集数据", { date: "2026-12-01", time: "09:00" }]]);
  assert.deepEqual(rows(sheet({ words: "跑步" }, ["repeat", "late", "due"])).body, [["每周二、四", null, { date: "2026-12-29", time: undefined }]]);
  assert.deepEqual(rows(sheet({ states: ["done"] }, ["title", "late"])).body, [["交电费", 1], ["跑步", null], ["跑步", 1]]);
});

test("for a spreadsheet, commas, quotes and lines are read back, and no title is a formula", () => {
  assert.equal(separated(sheet({ words: "周报" }, ["title", "tags", "notes"]), ","), '标题,标签,描述\r\n写周报,#重要 #周五,"\'- 上周\n- 下周"\r\n');
  assert.equal(separated(sheet({ words: "1+1" }, ["title"]), "\t"), "标题\r\n'=1+1 | <b>\r\n");
});

test("in groups, as a checklist with what is said of each, its description under it", () => {
  assert.equal(
    markdownList(sheet({ states: ["waiting", "done", "dropped"], words: "" }, ["title", "folder", "due", "tags", "notes", "before"], { group: "folder" })),
    `## 工作 / 周报

- [ ] 写周报（截止 2026-12-30 18:00，#重要 #周五）
  先完成：收集数据
  - 上周
  - 下周

## 生活

- [x] 交电费（截止 2026-12-22）
- [x] ~~学吉他~~
- [x] 跑步（截止 2026-12-22）
- [x] 跑步（截止 2026-12-24）
`,
  );
  assert.equal(markdownTable(sheet({ words: "周报" }, ["title", "notes"])), "| 标题 | 描述 |\n| --- | --- |\n| 写周报 | - 上周<br>- 下周 |\n");
  assert.equal(markdownTable(sheet({ words: "1+1" }, ["title", "folder"])), "| 标题 | 文件夹 |\n| --- | --- |\n| =1+1 \\| \\<b\\> | 根目录 |\n");
  assert.equal(text(sheet({ tags: ["重要"] }, ["title", "due"], { group: "tag" })), "【#重要】\n· 写周报（截止 2026-12-30 18:00）\n\n【#周五】\n· 写周报（截止 2026-12-30 18:00）\n");
});

test("as JSON, by names that don't change with the language, without what is empty", () => {
  assert.deepEqual(JSON.parse(json(sheet({ words: "周报" }, ["title", "state", "tags", "due", "start"]))), [{ title: "写周报", state: "waiting", tags: ["重要", "周五"], due: "2026-12-30T18:00" }]);
});

test("grouped, the group comes first in a table, but where a column says it", () => {
  assert.deepEqual(rows(sheet({ words: "周报" }, ["title"], { group: "month" })), { head: ["月", "标题"], body: [["2026-12", "写周报"]] });
  assert.deepEqual(rows(sheet({ words: "周报" }, ["title", "state"], { group: "state" })).head, ["标题", "状态"]);
});

test("grouped by week as weeks start here, and by whom, two of one name apart", () => {
  const people = [{ id: "a", username: "li", display_name: "小李" }, { id: "b", username: "li2", display_name: "小李" }];
  const mine = { ...data, prefs: { week_start: "sunday" }, people, tasks: ["2026-12-27", "2026-12-28"].map((date, i) => task(date, { due: { date }, assignees: ["ab"[i]] })) } as unknown as Data;
  const names = (group: "week" | "who") => new About(mine, TEXT.zh, TODAY).groups(entries(mine, ALL, TODAY), { columns: ["title"], group, sort: "list" }, "due").map((g) => g.name);
  assert.deepEqual([names("week"), names("who")], [["2026-12-27 – 2027-01-02"], ["小李（li）", "小李（li2）"]]);
});

test("a workbook has its days as days and its words as they are, in sheets named as Excel takes them", () => {
  const { head, body } = rows(sheet({ words: "周报" }, ["title", "due", "number"]));
  const files = unzipSync(workbook([{ name: "工作 / 周报", head, body }]));
  const page = strFromU8(files["xl/worksheets/sheet1.xml"]);
  assert.match(page, /<c r="A2" s="0" t="inlineStr"><is><t xml:space="preserve">写周报<\/t><\/is><\/c><c r="B2" s="3"><v>46386\.75<\/v><\/c><c r="C2" s="0"><v>1<\/v><\/c>/);
  assert.match(strFromU8(files["xl/workbook.xml"]), /name="工作 周报"/);
  assert.deepEqual(sheetNames(["a:b", "A b", "很".repeat(40), "很".repeat(40), "''", `${"a".repeat(30)}'b`, "History", "b".repeat(30), `${"b".repeat(30)}😀`]), [
    "a b",
    "A b 2",
    "很".repeat(31),
    `${"很".repeat(29)} 2`,
    "–",
    "a".repeat(30),
    "History 2",
    "b".repeat(30),
    `${"b".repeat(29)} 2`,
  ]);
  const old = strFromU8(unzipSync(workbook([{ name: "a", head: ["a"], body: [[{ date: "1900-02-28" }], [{ date: "1900-03-01" }]] }]))["xl/worksheets/sheet1.xml"]);
  assert.match(old, /<t xml:space="preserve">1900-02-28<\/t>.*<v>61<\/v>/);
});
