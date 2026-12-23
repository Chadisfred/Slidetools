// Builds dist/: assembly.html and its scripts, from the add-in's drawing code and this React window.
// Usage: node build.mjs
import { build } from "esbuild";
import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url)), repo = join(here, ".."), dist = join(here, "dist");
const read = p => readFileSync(join(repo, p), "utf8");
rmSync(dist, { recursive: true, force: true });
mkdirSync(dist, { recursive: true });

// Split in two or more files, so three.js is fetched only when 3D is opened
const { metafile } = await build({ entryPoints: [join(here, "src/app.jsx")], outdir: dist, bundle: true, splitting: true, format: "esm", minify: true, metafile: true, jsx: "automatic", target: "es2022", define: { "process.env.NODE_ENV": '"production"' }, legalComments: "none" });
const css = execFileSync(join(here, "node_modules/.bin/tailwindcss"), ["-i", join(here, "src/style.css"), "--minify"], { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"], cwd: here });
// The colours stay in one place: the :root blocks at the top of the add-in's stylesheet
const tokens = read("css/panel.css").split("* { box-sizing")[0];
if (!tokens.includes("--ease")) throw new Error("css/panel.css no longer starts with its colour tokens");
// js/assembly.js needs one helper from js/core.js
const esc = `window.ST = { esc: s => String(s).replace(/[&<>"']/g, c => "&#" + c.charCodeAt(0) + ";") };`;
const script = s => "<script>" + s.replace(/<\/script/gi, "<\\/script") + "</script>";

const page = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Assembly builder, React trial</title>
<meta name="claude:search" content="A wall, floor and roof assembly builder for building envelope details, rebuilt in React as a trial. Pick layers by guided questions or in a layer editor, drag them into order, and see a section or plan drawing with callouts in the style of construction detail sheets.">
<style>${tokens}${css}</style>
</head>
<body>
<div id="root"></div>
${script(esc)}
${script(read("js/assemblylib.js"))}
${script(read("js/assembly.js"))}
<script type="module" src="app.js"></script>
</body>
</html>
`;
writeFileSync(join(dist, "assembly.html"), page);
console.log("page", page.length, Object.entries(metafile.outputs).map(([f, o]) => f.split("/").pop() + " " + o.bytes).join(", "));
