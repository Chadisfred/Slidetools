// Builds the assembly builder window for the add-in: js/builder/ and css/builder.css, which assembly.html loads. They are
// committed, as GitHub Pages serves the repository as it is. dist/ gets the same window as a page on its own.
// Usage: npm ci, then npm run build
import { build } from "esbuild";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { cpSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url)), repo = join(here, ".."), dist = join(here, "dist"), out = join(repo, "js/builder");
const read = p => readFileSync(join(repo, p), "utf8");
for (const d of [dist, out]) { rmSync(d, { recursive: true, force: true }); mkdirSync(d, { recursive: true }); }

// Split in two or more files, so three.js is fetched only when 3D is opened
const { metafile } = await build({ entryPoints: [join(here, "src/app.jsx")], outdir: out, bundle: true, splitting: true, format: "esm", minify: true, metafile: true, jsx: "automatic", target: "es2022", define: { "process.env.NODE_ENV": '"production"' }, legalComments: "none" });
const css = execFileSync(join(here, "node_modules/.bin/tailwindcss"), ["-i", join(here, "src/style.css"), "--minify"], { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"], cwd: here });
// The colours stay in one place: the :root blocks at the top of the add-in's stylesheet
const tokens = read("css/panel.css").split("* { box-sizing")[0];
if (!tokens.includes("--ease")) throw new Error("css/panel.css no longer starts with its colour tokens");
writeFileSync(join(repo, "css/builder.css"), "/* Built from react/src by react/build.mjs. Do not edit */\n" + tokens + css);

// The licences of what is packed in
const packed = [...new Set(Object.values(metafile.outputs).flatMap(o => Object.entries(o.inputs)).filter(([, i]) => i.bytesInOutput).map(([f]) => (f.match(/^.*node_modules\/(?:@[^/]+\/)?[^/]+/) || [])[0]).filter(Boolean))].sort();
writeFileSync(join(out, "LICENSES.txt"), packed.map(d => {
  const dir = existsSync(d) ? d : join(here, d), p = JSON.parse(readFileSync(join(dir, "package.json"), "utf8")), f = readdirSync(dir).find(n => /^licen[sc]e/i.test(n));
  return `${p.name} ${p.version} (${p.license})\n\n${f ? readFileSync(join(dir, f), "utf8").trim() : "Licence text not included in the package. See " + (p.homepage || p.repository?.url || p.name)}\n`;
}).join("\n" + "-".repeat(80) + "\n\n"));

// What it was built from and what came out, so tests/checks/27-builder.js can tell when a change was not built or was made by hand
const sources = ["build.mjs", "package-lock.json", ...readdirSync(join(here, "src")).sort().map(f => "src/" + f)].map(f => readFileSync(join(here, f), "utf8")).concat(tokens);
const hash = texts => createHash("sha256").update(texts.join("\n").replace(/\r/g, "")).digest("hex");
const built = readdirSync(out).sort().flatMap(f => [f, readFileSync(join(out, f), "utf8")]).concat(read("css/builder.css"));
writeFileSync(join(out, "source.txt"), hash(sources) + "\n" + hash(built) + "\n");

// ---------- The page on its own ----------
// js/assembly.js needs one helper from js/core.js
const esc = `window.ST = { esc: s => String(s).replace(/[&<>"']/g, c => "&#" + c.charCodeAt(0) + ";") };`;
const script = s => "<script>" + s.replace(/<\/script/gi, "<\\/script") + "</script>";

const page = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Assembly builder</title>
<meta name="claude:search" content="A wall, floor and roof assembly builder for building envelope details. Pick layers by guided questions or in a layer editor, drag them into order, and see a section or plan drawing with callouts in the style of construction detail sheets.">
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
writeFileSync(join(dist, "index.html"), page);
cpSync(out, dist, { recursive: true, filter: f => !f.endsWith(".txt") });
console.log("page", page.length, Object.entries(metafile.outputs).map(([f, o]) => f.split("/").pop() + " " + o.bytes).join(", "));
