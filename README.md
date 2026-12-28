# Requests

An extension of Office: ask for a yes, and see who gave it. A page, a type of card and a rule; no service, no database. The requests are cards: they stay when Requests is removed.

| File | Holds |
| --- | --- |
| `extension.json` | What the extension is: its page, the type *Request*, its fields, who may write *Decision*, what empties it, and the rule before *Done* |
| `page/src/requests.ts` | What a request is, its lists, its form, and what a decision or a change sends. Plain functions |
| `page/src/useRequests.ts` | The requests, live, and how one is changed and given back |
| `page/src/*.vue` | The page, in Vue, on [`office-ext-sdk`](https://www.npmjs.com/package/office-ext-sdk) |
| `apps/ctoup_requests_page/index.html` | The page as Office takes it, which `npm run build` writes |
| `test/browser/` | People on one board, in Chromium and WebKit, with a page that stands for Office |

To use it, read [docs/use-it.md](docs/use-it.md).

## Work on it

1. Run `make install`, then `make test`. `make` alone lists every command.
   Check: the tests pass, and `apps/ctoup_requests_page/index.html` is written.
2. Run `make test-browser`.
   Check: it says `passed` for both browsers.
3. Run `make dev OFFICE=<address>`, with the address of a test organization, and select **Allow** in the browser.
   Check: **Requests** is in the menu. Ctrl+C removes it.

> Note: it needs `office-ext` and `office-ext-sdk` 0.2.0 or later, for the people of a team and a field written by the person it is asked of.

> Note: Office refuses a decision by anybody but the approver, by whoever made the card, and by an AI agent. The page only hides the buttons.

> Note: a decision is sent with the kind, amount, dates and approver it is about. When one of them changed meanwhile, Office refuses it.

> Note: it is not a signature, and it keeps nothing private: the whole team reads a request.

> Note: to give the address once for all: `git config office.address <address>`. Without `make`, as on Windows, `package.json` has the same commands: `npm run dev`.

## Release a version

1. Raise `version` in `extension.json` and `package.json`.
2. Push. Check: **test** is green under **Actions**.
3. Run `make submit OFFICE=<address of your Office>`, and paste the provider's key, or have it in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`, and the address where you follow it.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.
