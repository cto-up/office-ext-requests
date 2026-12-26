import { describe, expect, it } from "vitest";
import { wordsFor } from "../page/src/i18n";
import {
  AMOUNT,
  amountIn,
  APPROVER,
  ASKED_BY,
  cardOf,
  changeOf,
  decide,
  DECISION,
  draftOf,
  FROM,
  gone,
  KIND,
  listsOf,
  REASON,
  requestOf,
  TO,
  undecides,
  undoOf,
  wrongIn,
} from "../page/src/requests";
import { saysOf } from "../page/src/says";
import { board, card, request } from "./board";

const laptop = () =>
  requestOf(
    request(
      "Laptop",
      { [KIND]: "purchase", [AMOUNT]: 400 },
      { ownerId: "ben" },
    ),
  );
const purchase = {
  ...draftOf(),
  title: " Laptop ",
  amount: "400",
  approver: "ben",
};
const leave = {
  ...draftOf(),
  kind: "leave" as const,
  from: "2027-03-01",
  to: "2027-03-05",
  approver: "ben",
};

describe("the lists", () => {
  it("hold what waits for me, what I asked for, and all of it, what waits first", () => {
    const decided = request("Decided", { [DECISION]: "approved" });
    const waits = request("Waits");
    const own = request("Asks themselves", { [ASKED_BY]: ["ben"] });
    const over = request("Done", {}, { status: "DONE" });
    const cards = [card(), decided, waits, own, over];
    const names = (me: string, tab: "you" | "yours" | "all") =>
      listsOf(cards, me)[tab].map((r) => r.card.title);
    expect(names("ben", "you")).toEqual(["Waits"]);
    expect(names("ana", "you")).toEqual([]);
    expect(names("ana", "yours")).toEqual(["Waits", "Decided", "Done"]);
    expect(names("cy", "all")).toHaveLength(4);
  });

  it("say that it changed after the decision, and who left", () => {
    expect(requestOf(request("a")).state).toBe("waits");
    expect(
      requestOf(request("a", { [REASON]: "Approved for 400" })).state,
    ).toBe("changed");
    const { people } = board([]);
    expect(
      gone(requestOf(request("a", { [APPROVER]: ["dee"] })), people),
    ).toEqual(["dee"]);
    expect(gone(requestOf(request("a", { [APPROVER]: ["dee"] })), [])).toEqual(
      [],
    );
  });
});

describe("the form", () => {
  it("asks for what the kind needs, and no more", () => {
    expect(wrongIn(draftOf())).toEqual({
      title: "empty",
      amount: "number",
      approver: "nobody",
    });
    expect(wrongIn({ ...draftOf(), kind: "leave" })).toEqual({
      from: "day",
      to: "day",
      approver: "nobody",
    });
    expect(wrongIn({ ...draftOf(), kind: "access" })).toEqual({
      title: "empty",
      approver: "nobody",
    });
    expect(wrongIn(purchase)).toEqual({});
    expect(wrongIn(leave)).toEqual({});
    expect(wrongIn({ ...leave, to: leave.from })).toEqual({});
    expect(wrongIn({ ...leave, to: "2027-02-28" })).toEqual({ to: "order" });
  });

  it("holds to its limits", () => {
    expect(wrongIn({ ...purchase, title: "é".repeat(200) })).toEqual({});
    expect(wrongIn({ ...purchase, title: "é".repeat(201) })).toEqual({
      title: "long",
    });
    expect(wrongIn({ ...purchase, amount: "1000000000" })).toEqual({});
    expect(wrongIn({ ...purchase, amount: "1000000000,01" })).toEqual({
      amount: "number",
    });
    expect(wrongIn({ ...purchase, amount: "0" })).toEqual({ amount: "number" });
  });

  it("reads an amount as people write it", () => {
    expect(["400", "12,50", "4 000.5", "4\u202f000"].map(amountIn)).toEqual([
      400, 12.5, 4000.5, 4000,
    ]);
    expect(["", "-4", "1,234", "400 €", "4e3"].map(amountIn)).toEqual(
      Array(5).fill(null),
    );
  });

  it("makes a card that the approver owns; a leave says who, not why", () => {
    expect(cardOf(purchase, "ana", "")).toEqual({
      title: "Laptop",
      ownerId: "ben",
      type: "ctoup_requests_request",
      fields: {
        [KIND]: "purchase",
        [AMOUNT]: 400,
        [APPROVER]: ["ben"],
        [ASKED_BY]: ["ana"],
      },
    });
    const away = cardOf({ ...leave, title: "The flu" }, "ana", "Leave: Ana");
    expect(away.title).toBe("Leave: Ana");
    expect(JSON.stringify(away)).not.toContain("flu");
    expect(away.fields).not.toHaveProperty(AMOUNT);
  });
});

describe("a change", () => {
  it("holds what differs alone, with what it was", () => {
    const r = laptop();
    expect(changeOf(r, draftOf(r), "")).toBeNull();
    const change = changeOf(r, { ...draftOf(r), amount: "4000" }, "");
    expect(change).toEqual({
      id: r.card.id,
      was: { fields: { [AMOUNT]: 400 } },
      set: { fields: { [AMOUNT]: 4000 } },
    });
    expect(undecides(r, change)).toBe(false);
    expect(undecides({ ...r, decision: "approved" }, change)).toBe(true);
    expect(
      undecides(
        { ...r, decision: "approved" },
        changeOf(r, { ...draftOf(r), title: "PC" }, ""),
      ),
    ).toBe(false);
  });

  it("empties what another kind does not ask, and hands the card over", () => {
    const r = laptop();
    expect(changeOf(r, { ...leave, approver: "cy" }, "Leave: Ana")).toEqual({
      id: r.card.id,
      was: {
        title: "Laptop",
        ownerId: "ben",
        fields: {
          [KIND]: "purchase",
          [AMOUNT]: 400,
          [FROM]: null,
          [TO]: null,
          [APPROVER]: ["ben"],
        },
      },
      set: {
        title: "Leave: Ana",
        ownerId: "cy",
        fields: {
          [KIND]: "leave",
          [AMOUNT]: null,
          [FROM]: leave.from,
          [TO]: leave.to,
          [APPROVER]: ["cy"],
        },
      },
    });
    const taken = requestOf({ ...r.card, ownerId: "dee" });
    expect(
      changeOf(taken, { ...draftOf(r), approver: "cy" }, "")!.set,
    ).not.toHaveProperty("ownerId");
  });
});

it("a decision goes with what it is about, and its way back does not", () => {
  const change = decide(laptop(), "approved", "Approved for 400");
  expect(change.was!.fields).toMatchObject({ [AMOUNT]: 400, [DECISION]: null });
  expect(change.set!.fields).toMatchObject({
    [AMOUNT]: 400,
    [DECISION]: "approved",
  });
  expect(undoOf(change)).toEqual({
    id: change.id,
    was: { fields: { [DECISION]: "approved", [REASON]: "Approved for 400" } },
    set: { fields: { [DECISION]: null, [REASON]: null } },
  });
});

it("writes days as they are, whatever the time zone", () => {
  const says = saysOf(wordsFor("en-GB"), "en-GB", "ana");
  const r = requestOf(
    request("a", { [FROM]: "2027-03-01", [TO]: "2027-03-05" }),
  );
  expect(says.about(r).replace(/\s/g, " ")).toMatch(/^1 ?– ?5 Mar 2027$/);
  expect(says.names(["ana", "ben", "dee"], board([]).people)).toBe(
    "you, Ben Okafor, somebody who left the team",
  );
});
