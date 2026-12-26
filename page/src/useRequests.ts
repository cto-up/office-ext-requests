import { computed, ref, shallowRef } from "vue";
import type {
  AppBoard,
  AppCard,
  AppCardChange,
  OfficeApp,
} from "office-app-sdk";
import type { Words } from "./i18n";
import { listsOf } from "./requests";

type News = Parameters<Parameters<OfficeApp["onCards"]>[0]>[0];

/** The requests of the team, live, and how one is changed. */
export function useRequests(
  app: OfficeApp,
  w: Words,
  say: (sentence: string, undo?: () => void) => void,
) {
  const board = shallowRef<AppBoard>();
  const cards = shallowRef(new Map<string, AppCard>());
  const failed = ref("");

  /** News that come while the board is read are newer than what it answers. */
  let early: News | null = null;
  const stop = app.onCards((news) =>
    early ? early.push(...news) : take(news),
  );

  function take(news: News) {
    const now = new Map(cards.value);
    const first: [string, AppCard][] = [];
    for (const c of news) {
      const held = now.get(c.id);
      if (!("deleted" in c) && held && held.version > c.version) continue;
      now.delete(c.id);
      if (!("deleted" in c)) first.push([c.id, c]);
    }
    // The last changed first, as the board gives them.
    cards.value = new Map([...first, ...now]);
  }

  async function load() {
    failed.value = "";
    early = [];
    try {
      const read = await app.board();
      cards.value = new Map(read.cards.map((c) => [c.id, c]));
      board.value = read;
    } catch (e) {
      failed.value = (e as Error).message || w.failed;
    }
    const news = early;
    early = null;
    if (news.length) take(news);
  }

  const lists = computed(() =>
    listsOf(cards.value.values(), app.context.me.userId),
  );

  /** Makes one change; answers why it was not made, or "". */
  async function change(
    one: AppCardChange,
    says: string,
    back?: (now: AppCard) => AppCardChange,
  ): Promise<string> {
    try {
      const [now] = await app.changeCards([one]);
      if (now?.card) take([now.card]);
      if (now?.code === "changed_since") return w.meanwhile;
      if (!now?.card || now.code) return now?.message ?? w.failed;
      const { card } = now;
      say(says, back && (() => void undo(back(card))));
      return "";
    } catch (e) {
      return (e as Error).message || w.failed;
    }
  }

  async function undo(one: AppCardChange) {
    const why = await change(one, w.undone);
    if (why) say(why);
  }

  return { board, cards, lists, failed, load, stop, change };
}
export type Requests = ReturnType<typeof useRequests>;
