#!/usr/bin/env node
/**
 * Executable CLI entrypoint for sovereign-ooxml-text-extract.
 *
 * @packageDocumentation
 */

import { readFileSync } from "node:fs";
import { cliMain } from "./cliMain.js";
import { realProcess } from "./feedbackSystem.js";
import { buildAgeHintLine, TOOL_RELEASE_DATE } from "./updateNotice.js";

interface PackageMeta {
  readonly name: string;
  readonly version: string;
}

function loadPackageMeta(): PackageMeta {
  const url = new URL("../package.json", import.meta.url);
  return JSON.parse(readFileSync(url, "utf8")) as PackageMeta;
}

function createStdIo(): { out: (text: string) => void; err: (text: string) => void } {
  return {
    out: (text: string): void => {
      process.stdout.write(text);
    },
    err: (text: string): void => {
      process.stderr.write(text);
    },
  };
}

const argv = process.argv.slice(2);
const pkg = loadPackageMeta();
process.exitCode = await cliMain(argv, pkg, createStdIo(), {
  proc: realProcess(),
  update: {
    ...(process.argv[1] !== undefined ? { scriptPath: process.argv[1] } : {}),
    env: process.env,
  },
  cwd: process.cwd(),
});

// Offline build-age hint: stderr only, interactive terminals only, zero network calls.
const ageHint = buildAgeHintLine({
  toolName: pkg.name,
  version: pkg.version,
  releaseDate: TOOL_RELEASE_DATE,
  now: new Date(),
  isStderrTty: process.stderr.isTTY,
  argv,
  env: process.env,
});
if (ageHint !== null) process.stderr.write(ageHint + "\n");
