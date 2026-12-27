# Requests

An extension of Office: ask for a yes, and see who gave it. A page, a type of card and a rule; no service, no database. The requests are cards: they stay when Requests is removed.

| File | Holds |
| --- | --- |
| `extension.json` | What the extension is: its page, the type *Request*, its fields, who may write *Decision*, what empties it, and the rule before *Done* |
| `page/src/requests.ts` | What a request is, its lists, its form, and what a decision or a change sends. Plain functions |
| `page/src/useRequests.ts` | The requests, live, and how one is changed and given back |
| `page/src/*.vue` | The page, in Vue, on [`office-app-sdk`](https://www.npmjs.com/package/office-app-sdk) |
| `apps/ctoup_requests_page/index.html` | The page as Office takes it, which `npm run build` writes |
| `test/browser/` | People on one board, in Chromium and WebKit, with a page that stands for Office |

To use it, read [docs/use-it.md](docs/use-it.md).

## Work on it

1. Run `npm install`, then `npm test`.
   Check: the tests pass, and `apps/ctoup_requests_page/index.html` is written.
2. Run `npm run test:browser`.
   Check: it says `passed` for both browsers.
3. Run `npm run dev`, give the address of a test organization, and select **Allow** in the browser.
   Check: **Requests** is in the menu. Ctrl+C removes it.

> Note: it needs `office-ext` and `office-app-sdk` 0.1.3 or later, for the people of a team and a field written by the person it is asked of.

> Note: Office refuses a decision by anybody but the approver, by whoever made the card, and by an AI agent. The page only hides the buttons.

> Note: a decision is sent with the kind, amount, dates and approver it is about. When one of them changed meanwhile, Office refuses it.

> Note: it is not a signature, and it keeps nothing private: the whole team reads a request.

## Release a version

1. Raise `version` in `extension.json` and `package.json`.
2. Push. Check: **test** is green under **Actions**.
3. Run `npm run submit -- --office <the address of your Office>`, with the provider's key in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`, and the address where you follow it.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.
