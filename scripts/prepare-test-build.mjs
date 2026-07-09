import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";

const buildDir = resolve(".test-build");
await mkdir(buildDir, { recursive: true });
await writeFile(resolve(buildDir, "package.json"), '{ "type": "commonjs" }\n');

