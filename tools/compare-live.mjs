// Is what GitHub serves exactly what this source gives? Run after "npm ci" and "npm run build".
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";

const config = JSON.parse(await readFile(new URL("../config.json", import.meta.url), "utf8"));
const built = JSON.parse(await readFile(new URL(`../dist/${config.folder}/release.json`, import.meta.url), "utf8"));
const origin = process.env.LIVE_ORIGIN || config.origin;

let different = 0;
for (const [path, wanted] of Object.entries(built.files)) {
  const answer = await fetch(`${origin}/${path}`, { cache: "no-store", redirect: "error" });
  const found = answer.ok ? createHash("sha256").update(Buffer.from(await answer.arrayBuffer())).digest("hex") : `HTTP ${answer.status}`;
  if (found !== wanted) {
    different++;
    console.log(`DIFFERENT  ${path}  ${found}`);
  }
}
console.log(different ? `RESULT: FAIL  ${different} of ${Object.keys(built.files).length} files differ` : `RESULT: PASS  ${origin} serves version ${built.version}, unchanged`);
process.exitCode = different ? 1 : 0;
