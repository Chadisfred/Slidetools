# Slide Tools tests

These checks load the panel in a headless browser with a simulated PowerPoint, so they run without Office. The panel never loads anything from this folder.

## Running

You need Node.js. `npm ci` installs Playwright and ESLint at the versions in `package.json`, and `npx playwright install chromium` adds the browser.

```bash
npm run lint   # names used without being defined, in js/
npm test       # the checks (same as node tests/run.js)
```

GitHub runs both on every pull request and on every push to main (`.github/workflows/tests.yml`). Main only takes a merge once that run passes.

Add part of a check's name to run only matching checks, for example `node tests/run.js Colours`.

## What's here

- `run.js` serves the add-in from the folder above, opens the panel and runs every file in `checks/`.
- `mock-office.js` stands in for PowerPoint. It has three decks: text boxes, shapes and tables (the default), a picture deck for the tools that rebuild a slide, and `live`, which keeps the shapes it is given, writes them into its exports, and throws when a property is read without being loaded, as PowerPoint does. It counts PowerPoint runs, syncs, slide exports, inserts and deletes.
- `fixtures/` holds the small decks the simulated PowerPoint exports, as base64. `text-style-font.json` is a plain text style font that checks share (`t.FX.font` in a check, `__fx.font` in the page).
- `checks/` holds the checks, one file per area.
- `fuzz/` and `validate/` are described below.
- `checks/16-release.js` fails when a file in `taskpane.html` lacks the `?v=` of `version.json`, when a script in `js/` is never loaded, or when the newest changelog entry is another version.

To run the checks side by side, start one run for each file, such as `ls tests/checks | sed 's/\.js$//' | xargs -P4 -I{} node tests/run.js {}`.

## Looking for crashes

`fuzz/random-use.js` uses each tool with random selections, odd values and random clicks, and fails when the panel's code crashes or shows `NaN` or `undefined`. It is not part of `npm test`. Each check is one seed, and a seed always gives the same steps, so a failure can be run again on its own.

```bash
CHECKS=fuzz SEED=1 RUNS=40 node tests/run.js
```

A crash that is fixed gets its own check in `checks/`.

## Checking the slide files

Tools that rebuild a slide hand PowerPoint a whole file. `tests/validate` checks those files with Microsoft's Open XML validator, so a file PowerPoint might refuse or offer to repair fails the run. It needs the .NET 8 SDK. GitHub runs it after the checks.

```bash
SAVE_SLIDES=slides npm test
dotnet run --project tests/validate slides
```

## Budgets

Some checks hold an action to a budget: the most PowerPoint runs, syncs or slide exports it may take. The run prints every budget with its measured value, and a check fails when it goes over. Lower a budget when a change makes an action cheaper, so it can't creep back up.
