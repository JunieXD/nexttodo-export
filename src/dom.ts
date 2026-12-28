// What the page is drawn with: NextTodo's elements, and what taps start.

export function el<K extends string>(tag: K, attrs: Record<string, string | boolean> = {}, ...children: (Node | string)[]) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) if (v !== false) e.setAttribute(k, v === true ? "" : v);
  e.append(...children);
  return e as K extends keyof HTMLElementTagNameMap ? HTMLElementTagNameMap[K] : HTMLElement;
}

export const slot = (name: string, ...children: (Node | string)[]) => el("span", { slot: name }, ...children);

/** Runs what a tap starts, telling the user what went wrong. */
export const run = (work: () => Promise<unknown> | void) => () =>
  void Promise.resolve()
    .then(work)
    .catch((e: unknown) => nt.ui.toast(e instanceof Error ? e.message : String(e)));

export const button = (text: string, onClick: () => Promise<unknown> | void, variant?: string) => {
  const b = el("nt-button", variant ? { variant } : {}, text);
  b.addEventListener("click", run(onClick));
  return b;
};

export const row = (text: string, ...rest: (Node | string)[]) => el("nt-row", {}, text, ...rest);

/** A row to tap, saying what is set. */
export const link = (text: string, value: string, onClick: () => void) => {
  const e = el("nt-row", { clickable: true, chevron: true }, text, slot("end", value));
  e.addEventListener("click", onClick);
  return e;
};

export const toggle = (text: string, sub: string | undefined, on: boolean, onChange: (on: boolean) => void) => {
  const s = el("nt-switch", { slot: "end", checked: on }) as HTMLElement & { checked: boolean };
  s.addEventListener("change", () => onChange(s.checked));
  return el("nt-row", {}, text, ...(sub ? [slot("sub", sub)] : []), s);
};

/** A dropdown of `options`, value and name. */
export function select<T extends string>(options: Record<T, string>, value: T, onChange: (v: T) => void, more: Record<string, string> = {}) {
  const s = el("nt-select", { value, ...more }, ...Object.entries<string>(options).map(([v, name]) => el("option", { value: v }, name))) as HTMLElement & { value: T };
  s.addEventListener("change", () => onChange(s.value));
  return s;
}

export function segmented<T extends string>(options: Record<T, string>, value: T, onChange: (v: T) => void) {
  const s = el("nt-segmented", { value }, ...Object.entries<string>(options).map(([v, name]) => el("option", { value: v }, name))) as HTMLElement & { value: T };
  s.addEventListener("change", () => onChange(s.value));
  return s;
}

export const chip = (text: string, selected: boolean, onClick: () => void) => {
  const c = el("nt-chip", { selected }, text);
  c.addEventListener("click", onClick);
  return c;
};
