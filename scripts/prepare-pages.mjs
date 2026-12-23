// After `vite build --base=./`, complete the GitHub Pages output so every
// URL referenced by manifest.production.xml actually exists on the site:
// - assets/icon-*.png (ribbon icons live in /assets, outside Vite's public dir)
// - manifest.xml (the downloadable production manifest, same content as
//   manifest.production.xml in the repo root)
import { copyFileSync, mkdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const dist = join(root, "dist");

mkdirSync(join(dist, "assets"), { recursive: true });
for (const size of [16, 32, 80]) {
  copyFileSync(join(root, "assets", `icon-${size}.png`), join(dist, "assets", `icon-${size}.png`));
}
copyFileSync(join(root, "manifest.production.xml"), join(dist, "manifest.xml"));
console.log("Pages output completed: icons + manifest.xml copied into dist/");
