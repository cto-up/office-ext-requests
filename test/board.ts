import type { AppBoard, AppCard } from "office-ext-sdk";
import { APPROVER, ASKED_BY, KIND, TYPE } from "../page/src/requests";

const uuid = (n: number) =>
  `00000000-0000-4000-8000-${String(n).padStart(12, "0")}`;

let count = 0;
export function card(over: Partial<AppCard> = {}): AppCard {
  return {
    id: uuid(++count),
    title: `Card ${count}`,
    ownerId: null,
    ownerName: null,
    status: "TODO",
    columnId: "todo",
    dueOn: null,
    tags: [],
    type: null,
    fields: {},
    version: 1,
    doneAt: null,
    waitsOn: [],
    neededBy: [],
    ...over,
  };
}

/** Ana asks Ben, unless said otherwise. */
export const request = (
  title: string,
  fields: AppCard["fields"] = {},
  over: Partial<AppCard> = {},
) =>
  card({
    title,
    type: TYPE,
    ...over,
    fields: {
      [KIND]: "other",
      [ASKED_BY]: ["ana"],
      [APPROVER]: ["ben"],
      ...fields,
    },
  });

export const board = (
  cards: AppCard[],
  over: Partial<AppBoard> = {},
): AppBoard => ({
  columns: [
    { id: "todo", name: "To do", kind: "TODO", position: 1 },
    { id: "doing", name: "In progress", kind: "IN_PROGRESS", position: 2 },
    { id: "done", name: "Done", kind: "DONE", position: 3 },
  ],
  types: [],
  fields: [],
  people: [
    { id: "ana", name: "Ana Lopez" },
    { id: "ben", name: "Ben Okafor" },
    { id: "cy", name: "Cy Tan" },
  ],
  cards,
  canChange: true,
  truncated: false,
  ...over,
});
