import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import { board, request } from "../board";
import { openOffice } from "./office";

const f = (key: string) => `ctoup_requests_${key}`;
const PURCHASE = { [f("kind")]: "purchase", [f("amount")]: 400 };
const LEAVE = {
  [f("kind")]: "leave",
  [f("from")]: "2027-03-01",
  [f("to")]: "2027-03-05",
};
const both = [{ id: "ana" }, { id: "ben" }];
const list = (at: FrameLocator, name: string) =>
  at.getByRole("listbox", { name });
const button = (at: FrameLocator, name: string) =>
  at.getByRole("button", { name, exact: true });
const tab = (at: FrameLocator, name: string) =>
  at.getByRole("group", { name: "Requests" }).getByRole("button", { name });
const said = (at: FrameLocator, text: string | RegExp) =>
  at.getByRole("status").filter({ hasText: text });
const state = (at: FrameLocator) => at.locator("article .state");
const held = (page: Page, id: string) =>
  page.evaluate((id) => window.office.cards.get(id)!, id);

test.describe("two people", () => {
  test.use({ viewport: { width: 1280, height: 1600 } });

  test("from a request to a decision, a change, and a decision again", async ({
    page,
  }) => {
    const { ana, ben } = await openOffice(page, board([]), both);
    await button(ana!, "New request").click();
    const form = ana!.getByRole("region", { name: "New request" });
    await expect(
      form.getByText("The whole team reads this request"),
    ).toBeVisible();
    await expect(form.getByRole("radio", { name: "Purchase" })).toBeFocused();
    // The first thing missing gets the focus.
    await button(ana!, "Continue").click();
    await expect(
      form.getByRole("textbox", { name: "What to buy" }),
    ).toBeFocused();
    await expect(form.getByText("Choose who approves.")).toBeVisible();
    const approver = form.getByRole("combobox", { name: "Who approves" });
    await expect(approver.getByRole("option")).toHaveText([
      "Choose somebody of the team",
      "Ben Okafor",
      "Cy Tan",
    ]);
    await page.keyboard.type("Laptop");
    await form.getByRole("textbox", { name: "Amount" }).fill("400");
    await approver.selectOption("Ben Okafor");
    await button(ana!, "Continue").click();
    await expect(
      said(ana!, "Ben Okafor finds it under Waiting for you."),
    ).toBeVisible();
    const id = await page.evaluate(() => [...window.office.cards.keys()][0]!);

    await list(ben!, "Waiting for you")
      .getByRole("option", {
        name: /Laptop.*Purchase · 400 · Asked by Ana Lopez/,
      })
      .click();
    await button(ben!, "Approve").click();
    await expect(said(ben!, "Approved.")).toBeVisible();
    await expect(state(ben!)).toHaveText("Approved");
    await expect(ben!.getByRole("heading", { name: "Laptop" })).toBeFocused();
    await expect(list(ana!, "Yours")).toContainText("Approved");
    expect((await held(page, id)).fields).toMatchObject({
      [f("decision")]: "approved",
      [f("reason")]: "Approved for 400",
    });

    // Ana changes the amount: the decision was on 400.
    await list(ana!, "Yours").getByRole("option").click();
    await expect(button(ana!, "Approve")).toHaveCount(0);
    await button(ana!, "Change the request").click();
    await expect(
      ana!.getByText("changing it empties the decision"),
    ).toBeVisible();
    await ana!.getByRole("textbox", { name: "Amount" }).fill("4 000");
    await button(ana!, "Save").click();
    await expect(said(ana!, "waits for Ben Okafor again")).toBeVisible();
    await expect(state(ana!)).toHaveText("Changed after the decision");
    await expect(
      ana!.getByText("The decision was “Approved for 400”"),
    ).toBeVisible();
    await expect(
      ana!.getByText("Ben Okafor has not decided yet. Ask them"),
    ).toBeVisible();
    await expect(tab(ben!, "Waiting for you")).toContainText("1");

    // Refused, with a reason that is required.
    await button(ben!, "Refuse").click();
    await button(ben!, "Refuse the request").click();
    await expect(ben!.getByText("Write why.")).toBeVisible();
    await ben!.getByRole("textbox", { name: "Why?" }).fill("Over the budget.");
    await button(ben!, "Refuse the request").click();
    await expect(state(ana!)).toHaveText("Refused");
    await expect(ana!.getByText("Over the budget.")).toBeVisible();

    await button(ben!, "Undo").click();
    await expect(state(ana!)).toHaveText("Changed after the decision");
  });

  test("the amount changes while Ben reads: he decides on what he saw, or not at all", async ({
    page,
  }) => {
    const r = request("Laptop", PURCHASE);
    const { ben } = await openOffice(page, board([r]), [
      { id: "ben", path: `you/${r.id}` },
    ]);
    await expect(button(ben!, "Approve")).toBeVisible();
    // The news of it did not come yet.
    await page.evaluate((id) => {
      const c = window.office.cards.get(id)!;
      window.office.cards.set(id, {
        ...c,
        fields: { ...c.fields, ctoup_requests_amount: 4000 },
        version: c.version + 1,
      });
    }, r.id);
    await button(ben!, "Approve").click();
    await expect(ben!.getByText("nothing was saved")).toBeVisible();
    await expect(
      ben!.getByRole("definition").filter({ hasText: "4,000" }),
    ).toBeVisible();
    expect((await held(page, r.id)).fields).not.toHaveProperty(f("decision"));
  });

  test("the approver left: anyone chooses another, who gets the card", async ({
    page,
  }) => {
    const r = request(
      "Key of the office",
      { [f("kind")]: "access", [f("approver")]: ["dee"] },
      { ownerId: "dee", ownerName: "Dee" },
    );
    const { cy, ben } = await openOffice(page, board([r]), [
      { id: "cy", path: `all/${r.id}` },
      { id: "ben" },
    ]);
    await expect(cy!.getByText("The approver left the team")).toBeVisible();
    await button(cy!, "Choose another approver").click();
    const approver = cy!.getByRole("combobox", { name: "Who approves" });
    await expect(approver).toHaveValue("");
    // Ana asked: she is not offered.
    await expect(
      approver.getByRole("option", { name: "Ana Lopez" }),
    ).toHaveCount(0);
    await approver.selectOption("Ben Okafor");
    await button(cy!, "Save").click();
    await expect(list(ben!, "Waiting for you")).toContainText(
      "Key of the office",
    );
    expect((await held(page, r.id)).ownerId).toBe("ben");
  });

  test("Done comes after the decision, with Undo", async ({ page }) => {
    const r = request("Laptop", PURCHASE);
    const { ana, ben } = await openOffice(
      page,
      board([r]),
      both.map((p) => ({ ...p, path: `all/${r.id}` })),
    );
    await expect(state(ana!)).toHaveText("Waiting");
    await expect(button(ana!, "Mark as done")).toHaveCount(0);
    await button(ben!, "Approve").click();
    await button(ana!, "Mark as done").click();
    await expect(said(ana!, "The request is done")).toBeVisible();
    await expect(button(ana!, "Change the request")).toHaveCount(0);
    await button(ana!, "Undo").click();
    await expect.poll(async () => (await held(page, r.id)).status).toBe("TODO");
  });
});

test("a leave asks for its days, and for no word about it", async ({
  page,
}) => {
  const { ana } = await openOffice(page, board([]), [
    { id: "ana", path: "yours/new" },
  ]);
  await ana!.getByRole("radio", { name: "Leave" }).check();
  await expect(ana!.getByRole("textbox", { name: "What to buy" })).toHaveCount(
    0,
  );
  await expect(ana!.getByRole("textbox", { name: "Amount" })).toHaveCount(0);
  await ana!.getByLabel("First day").fill("2027-03-05");
  await ana!.getByLabel("Last day").fill("2027-03-01");
  await ana!.getByRole("combobox").selectOption("Ben Okafor");
  await button(ana!, "Continue").click();
  await expect(ana!.getByText("before the first one")).toBeVisible();
  await ana!.getByLabel("Last day").fill("2027-03-05");
  // No in Office's form: the request is still there.
  await page.evaluate(
    () =>
      void (window.office.says = {
        "cards.create": { code: "cancelled", message: "No." },
      }),
  );
  await button(ana!, "Continue").click();
  await expect(ana!.getByLabel("Last day")).toHaveValue("2027-03-05");
  await button(ana!, "Continue").click();
  await expect(list(ana!, "Yours")).toContainText("Leave: Ana Lopez");
  await expect(list(ana!, "Yours")).toContainText("5 Mar 2027");
});

test("alone in the team, or only reading: a sentence, and no control that would refuse", async ({
  page,
}) => {
  const alone = board([], { people: [{ id: "ana", name: "Ana Lopez" }] });
  const one = await openOffice(page, alone, [{ id: "ana", path: "yours/new" }]);
  await expect(one.ana!.getByText("Nobody else is in this team")).toBeVisible();
  await expect(button(one.ana!, "Continue")).toHaveCount(0);

  const r = request("Laptop", PURCHASE);
  const { ben } = await openOffice(page, board([r], { canChange: false }), [
    { id: "ben", path: `you/${r.id}` },
  ]);
  await expect(ben!.getByText("not make one")).toBeVisible();
  for (const name of ["New request", "Approve", "Refuse", "Change the request"])
    await expect(button(ben!, name)).toHaveCount(0);
});

for (const width of [1280, 390])
  test(`a card asks for a yes, by the keyboard, ${width}`, async ({
    page,
    browserName,
  }) => {
    await page.setViewportSize({ width, height: 844 });
    const laptop = { id: "c1", title: "New laptop" };
    const { ana } = await openOffice(page, board([]), [
      { id: "ana", path: "yours/new", card: laptop },
    ]);
    const what = ana!.getByRole("textbox", { name: "What to buy" });
    await expect(what).toHaveValue("New laptop");
    // Safari gives a page no cursor before the person's first key or click in it.
    if (browserName !== "webkit")
      await expect(ana!.getByRole("radio", { name: "Purchase" })).toBeFocused();
    // Nothing of the page is between it and the card for Back.
    expect(await page.evaluate(() => window.office.paths.ana)).toBeUndefined();

    // The button of another card, while the page is open.
    await page.evaluate(() =>
      window.office.goTo("ana", "yours/new", { id: "c2", title: "New chair" }),
    );
    await expect(what).toHaveValue("New chair");
    await expect(ana!.getByRole("radio", { name: "Purchase" })).toBeFocused();
    await page.keyboard.press("Tab");
    await page.keyboard.press("Tab");
    await page.keyboard.type("400");
    await ana!
      .getByRole("combobox", { name: "Who approves" })
      .selectOption("Ben Okafor");
    await button(ana!, "Continue").focus();
    await page.keyboard.press("Enter");
    await expect(list(ana!, "Yours")).toContainText("New chair");

    // The next one is not about that card.
    await button(ana!, "New request").click();
    await expect(what).toHaveValue("");
  });

test("who may only read the board is told so, from a card too", async ({
  page,
}) => {
  const { ana } = await openOffice(page, board([], { canChange: false }), [
    { id: "ana", path: "yours/new", card: { id: "c1", title: "New laptop" } },
  ]);
  await expect(ana!.getByText("not make one").first()).toBeVisible();
  await expect(ana!.getByText("New laptop")).toHaveCount(0);
});

test("who decides on nothing lands on their own; the keyboard alone goes through", async ({
  page,
}) => {
  const r = request("Laptop", PURCHASE);
  const { ana } = await openOffice(page, board([r]), [{ id: "ana" }]);
  await expect(tab(ana!, "Yours")).toHaveAttribute("aria-pressed", "true");
  await list(ana!, "Yours").getByRole("option").focus();
  await page.keyboard.press("Enter");
  await button(ana!, "Open the card").focus();
  await page.keyboard.press("Enter");
  await expect
    .poll(() => page.evaluate(() => window.office.calls.at(-1)))
    .toMatchObject({ method: "openCard", params: { id: r.id } });
  await page.evaluate(() => window.office.goTo("ana", "yours"));
  await expect(ana!.getByText("Select a request to read it")).toBeVisible();
});

test.describe("on a phone", () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true });
  test("Ben decides with his thumb, and goes Back", async ({ page }) => {
    const r = request("Laptop", PURCHASE);
    const { ben } = await openOffice(page, board([r]), [{ id: "ben" }]);
    await list(ben!, "Waiting for you").getByRole("option").tap();
    for (const b of await ben!.getByRole("button").all())
      if (await b.isVisible())
        expect((await b.boundingBox())!.height).toBeGreaterThanOrEqual(43.9);
    await button(ben!, "Approve").tap();
    await expect(state(ben!)).toHaveText("Approved");
    await button(ben!, "Back").tap();
    await expect(
      ben!.getByText("Nothing waits for your decision"),
    ).toBeVisible();
  });
});

for (const [width, dark] of [
  [1280, false],
  [1280, true],
  [390, false],
  [390, true],
] as const)
  test(`has no fault for a screen reader, ${width} ${dark ? "dark" : "light"}`, async ({
    page,
  }, info) => {
    await page.setViewportSize({ width, height: 844 });
    const mine = request("Laptop for the new designer", PURCHASE);
    const changed = request("Leave: Ana Lopez", {
      ...LEAVE,
      [f("reason")]: "Approved for 1 Mar 2027 to 3 Mar 2027",
    });
    const no = request("Access to the bank", {
      [f("kind")]: "access",
      [f("decision")]: "refused",
      [f("reason")]: "Ask for the read-only one.",
    });
    const { ben: at } = await openOffice(
      page,
      board([mine, changed, no]),
      [{ id: "ben", locale: dark ? "fr-FR" : "en-GB", path: "all" }],
      { dark },
    );
    const looks = async (name: string) => {
      const found = await new AxeBuilder({ page: page as never }).analyze();
      expect(
        found.violations.filter((v) =>
          v.nodes.some((n) => n.target.length > 2),
        ),
      ).toEqual([]);
      expect(
        await at!
          .locator("html")
          .evaluate((e) => e.scrollWidth - e.clientWidth),
      ).toBe(0);
      await page.screenshot({ path: info.outputPath(`${name}.png`) });
    };
    const show = async (path: string, seen: string) => {
      await page.evaluate((path) => window.office.goTo("ben", path), path);
      await expect(at!.getByText(seen).first()).toBeVisible();
    };
    await expect(at!.getByRole("option")).toHaveCount(3);
    await looks("list");
    await show(`you/${changed.id}`, dark ? "Approuver" : "Approve");
    await looks("changed");
    await show(`all/${no.id}`, "read-only one");
    await looks("refused");
    await show("yours/new", dark ? "Quoi acheter" : "What to buy");
    await at!
      .getByRole("button", { name: dark ? "Continuer" : "Continue" })
      .click();
    await looks("form");
  });
