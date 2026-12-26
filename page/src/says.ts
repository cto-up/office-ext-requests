import type { AppBoard } from "office-app-sdk";
import type { Words } from "./i18n";
import type { Request } from "./requests";

/** How the page writes a request: names, days and amounts, as people read them. */
export function saysOf(w: Words, locale: string, me: string) {
  const day = new Intl.DateTimeFormat(locale, {
    day: "numeric",
    month: "short",
    year: "numeric",
    timeZone: "UTC",
  });
  const number = new Intl.NumberFormat(locale, { maximumFractionDigits: 2 });

  const names = (ids: string[], people: AppBoard["people"]) =>
    ids
      .flatMap((id) => {
        if (id === me) return [w.you];
        if (!people.length) return [];
        return [people.find((p) => p.id === id)?.name ?? w.left];
      })
      .join(", ");
  /** What the decision is about: the amount, or the days. */
  const about = ({ amount, from, to }: Request) =>
    amount !== null
      ? number.format(amount)
      : from && to
        ? day.formatRange(new Date(from), new Date(to))
        : "";
  return { names, about };
}
export type Says = ReturnType<typeof saysOf>;
