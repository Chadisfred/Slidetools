# Slide Tools tests

These checks load the panel in a headless browser with a simulated PowerPoint, so they run without Office. The panel never loads anything from this folder.

## Running

You need Node.js and Playwright with Chromium.

```bash
node tests/run.js
```

Add part of a check's name to run only matching checks, for example `node tests/run.js Colours`.

## What's here

- `run.js` serves the add-in from the folder above, opens the panel and runs every file in `checks/`.
- `mock-office.js` stands in for PowerPoint. It has two decks: text boxes, shapes and tables (the default), and a picture deck for the tools that rebuild a slide. It counts PowerPoint runs, syncs, slide exports, inserts and deletes.
- `fixtures/` holds the small decks the simulated PowerPoint exports, as base64. `text-style-font.json` is a plain text style font that checks share (`t.FX.font` in a check, `__fx.font` in the page).
- `checks/` holds the checks, one file per area.

## Budgets

Some checks hold an action to a budget: the most PowerPoint runs, syncs or slide exports it may take. The run prints every budget with its measured value, and a check fails when it goes over. Lower a budget when a change makes an action cheaper, so it can't creep back up.
