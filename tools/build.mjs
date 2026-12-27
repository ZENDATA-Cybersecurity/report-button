// Makes dist/, exactly what GitHub publishes. The same source always gives the same bytes.
//   node tools/build.mjs            for tests
//   node tools/build.mjs --release  refuses what must not be published
import { createHash } from "node:crypto";
import { cp, mkdir, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { join, relative, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const root = fileURLToPath(new URL("..", import.meta.url));
const dist = join(root, "dist");
const config = JSON.parse(await readFile(join(root, "config.json"), "utf8"));
const release = process.argv.includes("--release");
const out = join(dist, config.folder);
const url = `${config.origin}/${config.folder}`;

if (release) {
  const refuse = (/** @type {string} */ why) => {
    console.error("RESULT: FAIL  " + why);
    process.exit(1);
  };
  if (/^0{8}-/.test(config.clientId)) refuse("config.json holds no clientId yet");
  // Classic Outlook looks for .well-known at the root of the address. Only this repository can publish there.
  const wanted = new URL(config.origin).host;
  const name = (process.env.GITHUB_REPOSITORY || "").split("/")[1];
  if (name !== wanted) refuse(`the repository must be called ${wanted}, not ${name || "(unknown)"}`);
}

/** One entry for each French Outlook. @param {string} tag @param {string} text */
const french = (tag, text) =>
  ["fr", "fr-FR", "fr-CH", "fr-BE", "fr-LU", "fr-CA"].map((locale) => `<${tag} Locale="${locale}" Value="${text}"/>`).join("");

/** @param {string} text */
const manifest = (text) =>
  text
    .replaceAll("{{VERSION}}", config.manifestVersion)
    .replaceAll("{{URL}}", url)
    .replaceAll("{{ORIGIN}}", config.origin)
    .replace(/\{\{app-fr ([^{}]*)\}\}/g, (_, words) => french("Override", words))
    .replace(/\{\{fr ([^{}]*)\}\}/g, (_, words) => french("bt:Override", words));

await rm(dist, { recursive: true, force: true });
await mkdir(join(dist, ".well-known"), { recursive: true });
await mkdir(out, { recursive: true });

await build({
  absWorkingDir: root,
  entryPoints: ["src/event.js", "src/panel.js", "src/approved.js"],
  outdir: out,
  bundle: true,
  format: "iife",
  target: "es2016", // classic Outlook on Windows
  minify: true,
  charset: "ascii",
  legalComments: "none", // the licences are in third-party.txt
  logLevel: "warning",
});

for (const page of ["event.html", "panel.html", "help.html", "approved.html", "style.css"]) {
  await cp(join(root, "src/pages", page), join(out, page));
}
await cp(join(root, "src/pages/index.html"), join(dist, "index.html"));
await cp(join(root, "src/icons"), join(out, "icons"), { recursive: true });
for (const name of ["manifest.xml", "manifest-exchange.xml"]) {
  await writeFile(join(out, name), manifest(await readFile(join(root, "manifests", name), "utf8")));
}
await writeFile(
  join(dist, ".well-known/microsoft-officeaddins-allowed.json"),
  JSON.stringify({ allowed: [`${url}/event.js`] }, null, 2) + "\n",
);
await writeFile(
  join(out, "third-party.txt"),
  "This button contains the Microsoft Authentication Library for JavaScript.\n\n" +
    (await readFile(join(root, "node_modules/@azure/msal-browser/LICENSE"), "utf8")),
);

/** @type {Record<string, string>} */
const files = {};
for (const entry of await readdir(dist, { recursive: true, withFileTypes: true })) {
  if (!entry.isFile()) continue;
  const path = join(entry.parentPath, entry.name);
  files[relative(dist, path).split(sep).join("/")] = createHash("sha256").update(await readFile(path)).digest("hex");
}
const sorted = Object.fromEntries(Object.entries(files).sort(([a], [b]) => (a < b ? -1 : 1)));
await writeFile(join(out, "release.json"), JSON.stringify({ version: config.version, files: sorted }, null, 2) + "\n");
console.log(`RESULT: PASS  ${config.version}, ${Object.keys(sorted).length} files${release ? ", ready to publish" : ""}`);
