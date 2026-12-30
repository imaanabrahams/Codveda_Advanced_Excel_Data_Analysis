import { cp, mkdir, readdir, rm } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const distAssets = join(root, "dist", "assets");
const rootAssets = join(root, "assets");

await mkdir(rootAssets, { recursive: true });
for (const name of await readdir(rootAssets)) {
  await rm(join(rootAssets, name), { recursive: true, force: true });
}
await cp(distAssets, rootAssets, { recursive: true });
await cp(join(root, "dist", "index.html"), join(root, "index.html"));
console.log("Published React build to root index.html and assets/");
