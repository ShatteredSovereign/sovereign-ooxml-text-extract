#!/usr/bin/env node
/**
 * Executable CLI entrypoint for sovereign-ooxml-text-extract.
 *
 * @packageDocumentation
 */

import { readFileSync } from "node:fs";
import { cliMain } from "./cliMain.js";
import { realProcess } from "./feedbackSystem.js";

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

process.exitCode = await cliMain(process.argv.slice(2), loadPackageMeta(), createStdIo(), { proc: realProcess() });
