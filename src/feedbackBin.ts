#!/usr/bin/env node
import { readFileSync } from "node:fs";
import { feedbackMain, realProcess } from "./feedbackSystem.js";

const pkg = JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")) as { name: string; version: string };
const [command, ...rest] = process.argv.slice(2);

if (command === "feedback") {
  process.exitCode = await feedbackMain(rest, pkg, "npx " + pkg.name, undefined, realProcess());
} else {
  const help = command === undefined || command === "--help" || command === "-h";
  const text =
    pkg.name + " " + pkg.version + " is a library; see its README for how to use it in code.\n" +
    "Usage: npx " + pkg.name + " feedback    Report a bug or request a feature (run with --help for options).\n";
  (help ? process.stdout : process.stderr).write(text);
  process.exitCode = help ? 0 : 2;
}
