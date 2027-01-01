import type { AppBoard, AppCard, AppCardChange } from "office-ext-sdk";

type AppFieldValue = AppCard["fields"][string];

export const TYPE = "ctoup_requests_request";
const f = (key: string) => `ctoup_requests_${key}`;
export const KIND = f("kind");
export const AMOUNT = f("amount");
export const FROM = f("from");
export const TO = f("to");
export const ASKED_BY = f("asked_by");
export const APPROVER = f("approver");
export const DECISION = f("decision");
export const REASON = f("reason");

export const MAX_TITLE = 200;
export const MAX_REASON = 500;
export const MAX_AMOUNT = 1_000_000_000;
/** How many rows a list shows, and adds. */
export const ROWS = 50;

export const KINDS = ["purchase", "leave", "access", "other"] as const;
export type Kind = (typeof KINDS)[number];
export type Decision = "approved" | "refused";
/** Changed: it was decided, then what the decision is about changed. Office
 * empties the decision and leaves what the approver wrote with it. */
export type State = Decision | "changed" | "waits";

export const TABS = ["you", "yours", "all"] as const;
export type Tab = (typeof TABS)[number];

export interface Request {
  card: AppCard;
  kind: Kind;
  amount: number | null;
  from: string | null;
  to: string | null;
  askers: string[];
  approvers: string[];
  decision: Decision | null;
  reason: string;
  state: State;
}

const value = <T extends AppFieldValue>(card: AppCard, key: string) =>
  (card.fields[key] ?? null) as T | null;

export function requestOf(card: AppCard): Request {
  const decision = value<Decision>(card, DECISION);
  const reason = value<string>(card, REASON) ?? "";
  return {
    card,
    kind: value<Kind>(card, KIND) ?? "other",
    amount: value<number>(card, AMOUNT),
    from: value<string>(card, FROM),
    to: value<string>(card, TO),
    askers: value<string[]>(card, ASKED_BY) ?? [],
    approvers: value<string[]>(card, APPROVER) ?? [],
    decision,
    reason,
    state: decision ?? (reason ? "changed" : "waits"),
  };
}

/** Whether this person may decide: Office checks it again. */
export const mayDecide = (r: Request, me: string) =>
  r.approvers.includes(me) && !r.askers.includes(me);

const isOpen = (r: Request) => r.card.status !== "DONE";

/** The three lists, the last changed first; what still waits, before the rest. */
export function listsOf(
  cards: Iterable<AppCard>,
  me: string,
): Record<Tab, Request[]> {
  const all = [...cards].filter((c) => c.type === TYPE).map(requestOf);
  const waits = (r: Request) => !r.decision && isOpen(r);
  const sorted = [...all.filter(waits), ...all.filter((r) => !waits(r))];
  return {
    you: all.filter((r) => waits(r) && mayDecide(r, me)),
    yours: sorted.filter((r) => r.askers.includes(me)),
    all: sorted,
  };
}

/** The approvers who are not in the team any more. Nobody, when Office does
 * not say who is. */
export const gone = (r: Request, people: AppBoard["people"]) =>
  people.length
    ? r.approvers.filter((id) => !people.some((p) => p.id === id))
    : [];

// ---- The form -------------------------------------------------------------

/** As the fields of the form hold it. */
export interface Draft {
  kind: Kind;
  title: string;
  amount: string;
  from: string;
  to: string;
  approver: string;
}
export type Wrong = Partial<
  Record<keyof Draft, "empty" | "long" | "number" | "day" | "order" | "nobody">
>;

export const draftOf = (r?: Request, title = ""): Draft => ({
  kind: r?.kind ?? "purchase",
  title: r?.card.title ?? title,
  amount: r?.amount?.toString() ?? "",
  from: r?.from ?? "",
  to: r?.to ?? "",
  approver: r?.approvers[0] ?? "",
});

/** A comma is a decimal mark, a space is not one. */
export const amountIn = (text: string): number | null => {
  const plain = text.replace(/\s/g, "").replace(",", ".");
  return /^\d+(\.\d{1,2})?$/.test(plain) ? Number(plain) : null;
};

const isDay = (text: string) =>
  /^\d{4}-\d{2}-\d{2}$/.test(text) && !Number.isNaN(Date.parse(text));

export function wrongIn(d: Draft): Wrong {
  const wrong: Wrong = {};
  // A leave says who and when: words of it could be about somebody's health.
  if (d.kind !== "leave") {
    if (!d.title.trim()) wrong.title = "empty";
    else if ([...d.title.trim()].length > MAX_TITLE) wrong.title = "long";
  } else {
    if (!isDay(d.from)) wrong.from = "day";
    if (!isDay(d.to)) wrong.to = "day";
    else if (!wrong.from && d.to < d.from) wrong.to = "order";
  }
  if (d.kind === "purchase") {
    const amount = amountIn(d.amount);
    if (!amount || amount > MAX_AMOUNT) wrong.amount = "number";
  }
  if (!d.approver) wrong.approver = "nobody";
  return wrong;
}

/** Only what its kind asks for; the rest is empty. */
const fieldsOf = (d: Draft): Record<string, AppFieldValue> => ({
  [KIND]: d.kind,
  [AMOUNT]: d.kind === "purchase" ? amountIn(d.amount) : null,
  [FROM]: d.kind === "leave" ? d.from : null,
  [TO]: d.kind === "leave" ? d.to : null,
  [APPROVER]: [d.approver],
});

/** The card of a new request. The approver owns it: Office tells them so. */
export function cardOf(d: Draft, me: string, leave: string) {
  const fields = Object.entries(fieldsOf(d)).filter(([, v]) => v !== null);
  return {
    title: d.kind === "leave" ? leave : d.title.trim(),
    ownerId: d.approver,
    type: TYPE,
    fields: { ...Object.fromEntries(fields), [ASKED_BY]: [me] },
  };
}

const same = (a: AppFieldValue, b: AppFieldValue) =>
  JSON.stringify(a) === JSON.stringify(b);

/** What the form changes of a request, each with what it was; null for
 * nothing. An approver who owned the card hands it over with the decision. */
export function changeOf(
  r: Request,
  d: Draft,
  leave: string,
): AppCardChange | null {
  const was: AppCardChange["was"] = {};
  const set: AppCardChange["set"] = {};
  const title = d.kind === "leave" ? leave : d.title.trim();
  if (title !== r.card.title) {
    was.title = r.card.title;
    set.title = title;
  }
  for (const [key, to] of Object.entries(fieldsOf(d))) {
    const now = r.card.fields[key] ?? null;
    if (same(now, to)) continue;
    (was.fields ??= {})[key] = now;
    (set.fields ??= {})[key] = to;
  }
  const { ownerId } = r.card;
  if (set.fields?.[APPROVER] && (!ownerId || r.approvers.includes(ownerId))) {
    was.ownerId = ownerId;
    set.ownerId = d.approver;
  }
  return Object.keys(set).length ? { id: r.card.id, was, set } : null;
}

/** Whether the change empties the decision. */
export const undecides = (r: Request, change: AppCardChange | null) =>
  !!r.decision && !!change?.set?.fields;

// ---- The decision ---------------------------------------------------------

/** What the decision is about goes with it, unchanged: a decision on 400 is
 * then refused when the amount became 4,000 meanwhile. */
export function decide(
  r: Request,
  decision: Decision,
  reason: string,
): AppCardChange {
  const about = Object.fromEntries(
    [KIND, AMOUNT, FROM, TO, APPROVER].map((key) => [
      key,
      r.card.fields[key] ?? null,
    ]),
  );
  const held = {
    [DECISION]: r.card.fields[DECISION] ?? null,
    [REASON]: r.card.fields[REASON] ?? null,
  };
  return {
    id: r.card.id,
    was: { fields: { ...about, ...held } },
    set: { fields: { ...about, [DECISION]: decision, [REASON]: reason } },
  };
}

/** The way back of a decision: only the two it wrote. */
export const undoOf = ({ id, was, set }: AppCardChange): AppCardChange => {
  const two = (values: Record<string, AppFieldValue>) => ({
    fields: { [DECISION]: values[DECISION]!, [REASON]: values[REASON]! },
  });
  return { id, was: two(set!.fields!), set: two(was!.fields!) };
};
