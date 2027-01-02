# Slide Tools

A PowerPoint side panel (an Office web add-in) for grids, sizing with formulas, corners, matching similar shapes, and character, shape, table and chart styles. GitHub Pages serves main as it is, so a merge to main is a release to everyone who has the add-in. This repository is public.

Read these first and do not repeat them here:

- README.md: the tools, the project layout, how to add a tool and how to write panel text.
- tests/README.md: how to run and extend the checks, the simulated PowerPoint, budgets and the published site check.
- CHANGELOG.md: every release, newest first.

## Hard rules

- No build step for the panel. The one built part is the assembly builder window: after a change in `react/src`, or to the colours at the top of `css/panel.css`, run `npm ci` and `npm run build` in `react/` and commit `js/builder/` and `css/builder.css` with the change. Never edit those built files by hand.
- Every change that reaches the panel is a release. Raise `panel` in `version.json` (major for how the panel is organised, minor for a new feature, patch for a fix), give every `js/` and `css/` file loaded by `taskpane.html` and `assembly.html` the same `?v=`, and add a matching entry at the top of CHANGELOG.md. `tests/checks/16-release.js` fails otherwise. Raise `install`, with the `?install=` number in `slidetools-manifest.xml`, only when the install file changes, because everyone then needs the installer again.
- A function two tools need belongs in `js/core.js` or a shared module. A check fails when the same function body is written twice.
- Polish only through changes that make the panel better, more intuitive or more enjoyable to use. No additions for their own sake.
- Nothing personal or from anyone's work goes into the repository, its test decks, pictures or commits, because anyone can read it.

## Before a pull request

```bash
npm ci
npx playwright install chromium
npm run lint
npm test
node tests/compare.js checks   # after git fetch: new checks must fail on main
node tests/compare.js look     # pictures that differ from main
```

GitHub runs lint, the checks and the slide file validator on every pull request, and main only takes a merge once that passes. The owner merges. Say plainly what could not be tested, above all anything only real PowerPoint shows.

## Conventions

- Commit titles name the area first, with the version when it changes: `Panel: check saved values before use (4.33.2)`.
- Spelling as the project already uses it: colour, centre, organise.
- Commits, code comments, docs and pull requests describe the software only, with no tool attribution or session links.
