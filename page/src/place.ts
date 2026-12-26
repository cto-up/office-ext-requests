import { TABS, type Tab } from "./requests";

/** Where the person is, in the page's address: a list, and a request of it, or
 * NEW for the form. */
export interface Place {
  tab: Tab;
  id: string;
}
export const NEW = "new";

export function placeOf(path: string): Place {
  const [tab, id = ""] = path.split("/");
  const known = TABS.find((t) => t === tab);
  return { tab: known ?? "you", id: known ? id : "" };
}

export const pathOf = ({ tab, id }: Place) => (id ? `${tab}/${id}` : tab);
