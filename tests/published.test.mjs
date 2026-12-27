// What GitHub will publish: dist/, made by tools/build.mjs.
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { TEXTS } from "../src/texts.js";

const root = fileURLToPath(new URL("..", import.meta.url));
const dist = join(root, "dist");
const read = (/** @type {string} */ path) => readFileSync(join(dist, path), "utf8");
const config = JSON.parse(readFileSync(join(root, "config.json"), "utf8"));
const url = `${config.origin}/${config.folder}`;
const manifests = ["manifest.xml", "manifest-exchange.xml"];
const FRENCH = ["fr", "fr-FR", "fr-CH", "fr-BE", "fr-LU", "fr-CA"];

/** The words of one string of a manifest. @param {string} manifest @param {string} id */
function words(manifest, id) {
  const block = new RegExp(`<bt:(?:String|Url) id="${id.replace(".", "\\.")}" DefaultValue="([^"]*)">((?:<bt:Override [^>]*/>)*)<`).exec(manifest);
  assert.ok(block, id);
  const found = Object.fromEntries([...block[2].matchAll(/Locale="([^"]+)" Value="([^"]*)"/g)].map((match) => [match[1], match[2]]));
  assert.deepEqual(Object.keys(found), FRENCH, id);
  assert.equal(new Set(Object.values(found)).size, 1, id);
  return { en: block[1].replace("&#x2757;", "\u2757"), fr: found.fr.replace("&#x2757;", "\u2757") };
}

for (const name of manifests) {
  const manifest = read(`${config.folder}/${name}`);

  test(name + ": every name leads somewhere, every address is ours and exists", () => {
    assert.doesNotMatch(manifest, /\{\{|\}\}/, "nothing left to fill in");
    const defined = [...manifest.matchAll(/<bt:(?:Image|Url|String) id="([^"]+)"/g)].map((match) => match[1]);
    const used = [...manifest.matchAll(/resid="([^"]+)"/g)].map((match) => match[1]);
    assert.deepEqual([...new Set(used)].sort(), [...defined].sort());
    for (const [, address] of manifest.matchAll(/(?:DefaultValue|Value)="(https:[^"]+)"/g)) {
      assert.ok(address.startsWith(url + "/"), address);
      assert.ok(existsSync(join(dist, config.folder, address.slice(url.length + 1).replace(/[?#].*/, ""))), address);
    }
  });

  test(name + ": Microsoft's limits for the length of the words", () => {
    const limits = /** @type {const} */ ([["ShortStrings", 125], ["LongStrings", 250]]);
    for (const [group, limit] of limits) {
      const block = manifest.slice(manifest.indexOf(`<bt:${group}>`), manifest.indexOf(`</bt:${group}>`));
      for (const [, text] of block.matchAll(/Value="([^"]*)"/g)) assert.ok(text.length <= limit, text);
    }
  });

  test(name + ": each picture has the size it is used for", () => {
    const files = Object.fromEntries([...manifest.matchAll(/<bt:Image id="([^"]+)" DefaultValue="([^"]+)"/g)].map((match) => [match[1], match[2]]));
    for (const [, size, scale, id] of manifest.matchAll(/<bt:Image size="(\d+)"(?: scale="(\d)")? resid="([^"]+)"/g)) {
      const png = readFileSync(join(dist, config.folder, files[id].slice(url.length + 1)));
      assert.equal(png.toString("latin1", 1, 4), "PNG");
      assert.equal(png.readUInt32BE(16), Number(size) * Number(scale || 1), id);
      assert.equal(png.readUInt32BE(20), png.readUInt32BE(16), id);
    }
  });
}

test("the two installation files: different buttons, least rights", () => {
  const [cloud, server] = manifests.map((name) => read(`${config.folder}/${name}`));
  const id = (/** @type {string} */ text) => /<Id>([0-9a-f-]{36})<\/Id>/.exec(text)?.[1];
  assert.ok(id(cloud) && id(server) && id(cloud) !== id(server));
  assert.match(cloud, /<Permissions>ReadItem<\/Permissions>/);
  assert.match(server, /<Permissions>ReadWriteMailbox<\/Permissions>/);
  assert.ok(cloud.includes(`<Version>${config.manifestVersion}</Version>`));
  assert.ok(!server.includes("ReportPhishingCommandSurface") && !server.includes("MobileFormFactor"));
});

test("Outlook's window: one tick with a red sign, the same words as the panel", () => {
  const manifest = read(`${config.folder}/manifest.xml`);
  assert.equal(manifest.match(/<Option /g)?.length, 1);
  assert.doesNotMatch(manifest, /inputType/);
  const clicked = words(manifest, "Window.Clicked");
  assert.equal(clicked.en, "\u2757 " + TEXTS.en.clicked);
  assert.equal(clicked.fr, "\u2757 " + TEXTS.fr.clicked);
  for (const [id, key] of /** @type {const} */ ([["Window.Title", "title"], ["Window.Comment", "comment"], ["Window.Help", "help"]])) {
    assert.deepEqual(words(manifest, id), { en: TEXTS.en[key], fr: TEXTS.fr[key] });
  }
  const text = words(manifest, "Window.Text");
  assert.ok(text.en.startsWith(TEXTS.en.intro) && text.fr.startsWith(TEXTS.fr.intro));
  assert.equal(words(manifest, "Help.Page").fr, url + "/help.html#fr");
});

test("classic Outlook may let exactly one script sign in", () => {
  const { allowed } = JSON.parse(read(".well-known/microsoft-officeaddins-allowed.json"));
  assert.deepEqual(allowed, [`${url}/event.js`]);
  assert.ok(read(`${config.folder}/manifest.xml`).includes(`<bt:Url id="Event.Script" DefaultValue="${allowed[0]}"`));
});

test("the pages run our scripts and Microsoft's library, nothing else", () => {
  for (const page of ["event.html", "panel.html", "help.html", "approved.html"]) {
    const html = read(`${config.folder}/${page}`);
    const policy = /http-equiv="Content-Security-Policy" content="([^"]+)"/.exec(html)?.[1] || "";
    assert.match(policy, /^default-src 'none';/, page);
    const allowed = /script-src ([^;]*)/.exec(policy)?.[1];
    assert.ok([undefined, "'self'", "'self' https://officeapis.public.onecdn.static.microsoft"].includes(allowed), page);
    for (const [, source] of html.matchAll(/<script[^>]* src="([^"]+)"/g)) {
      assert.ok(source === "https://officeapis.public.onecdn.static.microsoft/1/office.js" || existsSync(join(dist, config.folder, source)), source);
    }
    assert.doesNotMatch(html, /<script(?![^>]* src=)|\son\w+=|style="/, page + ": no inline script or style");
  }
});

test("no secret and no long dash in the source", () => {
  for (const file of ["src", "manifests", "tools"].flatMap((folder) => readdirSync(join(root, folder), { recursive: true, withFileTypes: true }))) {
    if (!file.isFile() || file.name.endsWith(".png")) continue;
    const text = readFileSync(join(file.parentPath, file.name), "utf8");
    assert.doesNotMatch(text, /PRIVATE KEY|client_?secret|api_?key|eyJ[A-Za-z0-9_-]{20}|\u2014/i, file.name);
  }
});

test("the list of files is complete, and the same source gives the same bytes", () => {
  const { files } = JSON.parse(read(`${config.folder}/release.json`));
  const onDisk = readdirSync(dist, { recursive: true, withFileTypes: true }).filter((file) => file.isFile()).length;
  assert.equal(Object.keys(files).length, onDisk - 1, "all but the list itself");
  for (const [path, hash] of Object.entries(files)) {
    assert.equal(createHash("sha256").update(readFileSync(join(dist, path))).digest("hex"), hash, path);
  }
  const before = read(`${config.folder}/release.json`);
  execFileSync(process.execPath, ["tools/build.mjs"], { cwd: root, env: { ...process.env, TZ: "Asia/Dubai", LANG: "fr_CH" } });
  assert.equal(read(`${config.folder}/release.json`), before);
});

test("a release is refused from the wrong repository or without a client ID", () => {
  const release = (/** @type {string} */ repository) =>
    spawnSync(process.execPath, ["tools/build.mjs", "--release"], { cwd: root, env: { ...process.env, GITHUB_REPOSITORY: repository }, encoding: "utf8" });
  const wrong = release("ZENDATA-Cybersecurity/report-button");
  assert.equal(wrong.status, 1);
  assert.match(wrong.stderr, /RESULT: FAIL/);
  const right = release("ZENDATA-Cybersecurity/zendata-cybersecurity.github.io");
  if (/^0{8}-/.test(config.clientId)) assert.match(right.stderr, /no clientId yet/);
  else assert.match(right.stdout, /ready to publish/);
});
