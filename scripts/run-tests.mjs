import { readdir } from "node:fs/promises";
import { join, resolve } from "node:path";
import { spawn } from "node:child_process";

const testsDir = resolve("tests");
const testFiles = (await readdir(testsDir))
  .filter((file) => file.endsWith(".test.cjs"))
  .sort()
  .map((file) => join(testsDir, file));

if (testFiles.length === 0) {
  console.error("No test files found.");
  process.exit(1);
}

const child = spawn(process.execPath, ["--test", ...testFiles], {
  stdio: "inherit"
});

child.on("exit", (code, signal) => {
  if (signal) {
    console.error(`Test runner stopped by signal ${signal}.`);
    process.exit(1);
  }
  process.exit(code ?? 1);
});

