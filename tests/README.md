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
- `mock-office.js` stands in for PowerPoint. It has two decks: text boxes, shapes and tables (the default), and a picture deck for the tools that rebuild a slide. It counts PowerPoint runs, syncs, slide exports, inserts and deletes.
- `fixtures/` holds the small decks the simulated PowerPoint exports, as base64. `text-style-font.json` is a plain text style font that checks share (`t.FX.font` in a check, `__fx.font` in the page).
- `checks/` holds the checks, one file per area.
- `validate/` and `powerpoint/` are described below.
- `checks/16-release.js` fails when a file in `taskpane.html` lacks the `?v=` of `version.json`, when a script in `js/` is never loaded, or when the newest changelog entry is another version.

## Checking the slide files

Tools that rebuild a slide hand PowerPoint a whole file. `tests/validate` checks those files with Microsoft's Open XML validator, so a file PowerPoint might refuse or offer to repair fails the run. It needs the .NET 8 SDK. GitHub runs it after the checks.

```bash
SAVE_SLIDES=slides npm test
dotnet run --project tests/validate slides
```

## Real PowerPoint

`tests/powerpoint` runs in PowerPoint for Windows with nobody at the keyboard. The computer needs Slide Tools installed, Node.js, `npm ci`, and someone signed in to Windows with the screen unlocked. Close PowerPoint first: the runner stops if it is open.

```bash
node tests/powerpoint/run.js          # the files in this folder, before they are published
node tests/powerpoint/run.js --live   # the published add-in
node tests/powerpoint/run.js Colours  # only matching checks
```

It opens a scratch deck, clicks Slide Tools Panel and works the panel. PowerPoint's own automation makes the shapes and reads the results back. `tests/powerpoint/results` then holds `results.txt`, a picture of each slide, the builder's 3D view and the finished deck. Add a check to `tests/powerpoint/checks.js` when a feature depends on how PowerPoint itself behaves.

## Budgets

Some checks hold an action to a budget: the most PowerPoint runs, syncs or slide exports it may take. The run prints every budget with its measured value, and a check fails when it goes over. Lower a budget when a change makes an action cheaper, so it can't creep back up.
