/** Build the CLI with the local TypeScript compiler, without spawning npm. */
import { execFileSync } from "node:child_process";
import path from "node:path";

/**
 * Compile `src/` into `dist/` using `process.execPath` and the local `tsc`.
 *
 * @param root - Repository root.
 */
export function buildCli(root: string): void {
  const tsc = path.join(root, "node_modules", "typescript", "bin", "tsc");
  execFileSync(process.execPath, [tsc, "-p", "tsconfig.build.json"], { cwd: root, stdio: "ignore" });
}
