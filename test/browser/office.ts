/** A page that stands for Office: one board in memory, and a
 * frame for each person, sandboxed as Office's own. It asks for `was` as Office
 * does, lets only the approver write the decision, and empties it with what it
 * rests on, as the manifest says. What a person answers in Office's own windows is in `says`. */
import type { Page } from "@playwright/test";
import type { AppBoard, AppCard } from "office-ext-sdk";
import { readFileSync } from "node:fs";
import { APP_SANDBOX, appSrcdoc } from "office-ext-sdk/frame";

export interface Person {
  id: string;
  locale?: string;
  path?: string;
  /** The card whose button opened the page. */
  card?: { id: string; title: string };
}
type Answer = { code: string; message: string } | "yes";
declare global {
  interface Window {
    office: {
      cards: Map<string, AppCard>;
      calls: { who: string; method: string; params: any }[];
      paths: Record<string, string>;
      /** What the next call of each kind meets; yes when nothing is said. */
      says: Partial<Record<"cards.create" | "changeCards", Answer>>;
      goTo: (who: string, path: string, card?: Person["card"]) => void;
      change: (id: string, set: Partial<AppCard>) => void;
    };
  }
}

const LIGHT = {
  background: "40 17% 94%",
  foreground: "215 18% 13%",
  card: "60 20% 98%",
  "card-foreground": "215 18% 13%",
  popover: "60 20% 98%",
  "popover-foreground": "215 18% 13%",
  primary: "218 39% 19%",
  "primary-foreground": "60 20% 98%",
  muted: "40 13% 91%",
  "muted-foreground": "212 8% 36%",
  accent: "40 13% 91%",
  "accent-foreground": "215 18% 13%",
  border: "42 13% 85%",
  input: "216 6% 52%",
  ring: "214 42% 42%",
};
const DARK = {
  ...LIGHT,
  background: "218 22% 9%",
  foreground: "40 17% 94%",
  card: "218 20% 12%",
  "card-foreground": "40 17% 94%",
  popover: "218 20% 14%",
  "popover-foreground": "40 17% 94%",
  primary: "40 17% 94%",
  "primary-foreground": "218 39% 12%",
  muted: "218 16% 18%",
  "muted-foreground": "216 10% 68%",
  accent: "218 16% 20%",
  "accent-foreground": "40 17% 94%",
  border: "218 14% 24%",
  input: "218 10% 46%",
  ring: "213 55% 66%",
};

export async function openOffice(
  page: Page,
  board: AppBoard,
  people: Person[],
  { dark = false } = {},
) {
  const bundle = appSrcdoc(
    readFileSync(
      new URL("../../apps/ctoup_requests_page/index.html", import.meta.url),
      "utf8",
    ),
  );
  const size = page.viewportSize()!;
  await page.setContent(
    `<!doctype html><title>Office</title><body style="margin:0">${people
      .map(
        (p) =>
          `<iframe id="${p.id}" title="${p.id}" sandbox="${APP_SANDBOX}" style="display:block;border:0;width:${size.width}px;height:${size.height / people.length}px"></iframe>`,
      )
      .join("")}`,
  );
  await page.evaluate(
    ({ board, people, bundle, theme }) => {
      const cards = new Map(board.cards.map((c) => [c.id, c]));
      const frame = (id: string) =>
        document.getElementById(id) as HTMLIFrameElement;
      const tell = (id: string, m: object) =>
        frame(id).contentWindow!.postMessage({ v: 1, ...m }, "*");
      const heard = (c: AppCard) =>
        people.forEach((p) => tell(p.id, { event: "cards", data: [c] }));
      const same = (a: unknown, b: unknown) =>
        JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
      const o = (window.office = {
        cards,
        calls: [],
        paths: {},
        says: {},
        goTo: (who, path, card) =>
          tell(who, { event: "navigate", data: { path, card } }),
        change(id, set) {
          const was = cards.get(id)!;
          const c = { ...was, ...set, version: was.version + 1 };
          cards.set(id, c);
          heard(c);
        },
      } as Window["office"]);
      const next = (kind: keyof Window["office"]["says"]) => {
        const said = o.says[kind] ?? "yes";
        delete o.says[kind];
        if (said !== "yes") throw said;
      };
      const uuid = (n: number) =>
        `10000000-0000-4000-8000-${String(n).padStart(12, "0")}`;

      const change = (who: string, { id, was = {}, set = {} }: any) => {
        const c = cards.get(id)!;
        const { fields = {}, ...rest } = set;
        const missing = Object.keys(rest).find((key) => !(key in was));
        if (missing)
          return { id, code: "field_invalid", message: `was.${missing}` };
        const stale =
          Object.keys(rest).some((k) => !same((c as any)[k], was[k])) ||
          Object.keys(fields).some((k) => !same(c.fields[k], was.fields?.[k]));
        if (stale)
          return { id, card: c, code: "changed_since", message: "It changed." };
        const all: Record<string, any> = { ...c.fields, ...fields };
        const f = (key: string) => `ctoup_requests_${key}`;
        const moves = (key: string) => !same(all[f(key)], c.fields[f(key)]);
        const asked = c.fields[f("approver")] as string[] | undefined;
        const maker = (c.fields[f("asked_by")] as string[])[0];
        if (moves("decision") || moves("reason"))
          if (!asked?.includes(who) || who === maker || moves("approver"))
            return {
              id,
              code: "field_read_only",
              message: "Decision is written by the person in Approver.",
            };
        const about = ["approver", "kind", "amount", "from", "to"];
        if (about.some(moves) && !moves("decision")) all[f("decision")] = null;
        if (moves("approver")) all[f("reason")] = null;
        if (rest.status === "DONE" && !all[f("decision")])
          return { id, code: "rule", message: "Nobody has decided yet." };
        for (const k of Object.keys(all)) if (all[k] === null) delete all[k];
        const column = board.columns.find((x) =>
          rest.columnId ? x.id === rest.columnId : x.kind === rest.status,
        );
        o.change(id, {
          ...rest,
          fields: all,
          ...(column && {
            columnId: column.id,
            status: column.kind,
            doneAt: column.kind === "DONE" ? new Date().toISOString() : null,
          }),
        });
        return { id, card: cards.get(id)! };
      };
      const answer = (who: string, method: string, params: any): unknown => {
        o.calls.push({ who, method, params });
        switch (method) {
          case "connect": {
            const p = people.find((x) => x.id === who)!;
            return {
              elements: {},
              version: 0,
              canEdit: true,
              me: { userId: who, name: who, color: "#123456" },
              locale: p.locale ?? "en-GB",
              surface: "full_page",
              full: false,
              page: { path: p.path ?? "" },
              card: p.card,
              theme,
            };
          }
          case "board":
            return { ...board, cards: [...cards.values()] };
          case "action":
            next(params.name);
            return params.args.cards.map((asked: any) => {
              const id = uuid(cards.size);
              const { text: _, ...values } = asked;
              const made = { status: "TODO", columnId: "todo", tags: [] };
              const none = { ownerName: null, dueOn: null, doneAt: null };
              const links = { waitsOn: [], neededBy: [], version: 1 };
              cards.set(id, { ...made, ...none, ...links, ...values, id });
              heard(cards.get(id)!);
              return { elementId: "", itemId: id };
            });
          case "changeCards":
            next("changeCards");
            return params.changes.map((c: any) => change(who, c));
          case "navigate":
            o.paths[who] = params.path;
        }
        return true;
      };
      window.addEventListener("message", (e) => {
        const who = people.find(
          (p) => frame(p.id).contentWindow === e.source,
        )?.id;
        if (!who) return;
        const { id, method, params } = e.data;
        try {
          tell(who, { id, result: answer(who, method, params) });
        } catch (error) {
          tell(who, { id, error });
        }
      });
      for (const p of people) frame(p.id).srcdoc = bundle;
    },
    {
      board,
      people,
      bundle,
      theme: {
        dark,
        vars: {
          ...(dark ? DARK : LIGHT),
          secondary: LIGHT.muted,
          "secondary-foreground": LIGHT.foreground,
          destructive: "0 70% 45%",
        },
        tokens: {
          error: dark ? "14 85% 66%" : "14 75% 38%",
          radius: "0.5rem",
          spacing: "0.25rem",
        },
      },
    },
  );
  return Object.fromEntries(
    people.map((p) => [
      p.id,
      page.frameLocator(`#${p.id}`).frameLocator("iframe"),
    ]),
  );
}
