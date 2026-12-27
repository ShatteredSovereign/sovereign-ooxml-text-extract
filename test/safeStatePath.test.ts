import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { isVaultOrSecretPath, splitPathSegments, userPathProblem, type PathFs, type PathStat } from "../src/safeStatePath.js";

const dirs: string[] = [];
function tempDir(): string {
  const dir = mkdtempSync(path.join(tmpdir(), "safe-path-"));
  dirs.push(dir);
  return dir;
}

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

function stat(kind: "file" | "dir" | "link"): PathStat {
  return {
    isSymbolicLink: () => kind === "link",
    isFile: () => kind === "file",
    isDirectory: () => kind === "dir",
  };
}

describe("splitPathSegments and vault detection", () => {
  it("splits POSIX and Windows separators", () => {
    expect(splitPathSegments("/tmp/vault/state.json")).toContain("vault");
    expect(splitPathSegments("C:\\Users\\u\\.vault\\state.json")).toContain(".vault");
  });

  it.each(["vault", "VAULT", ".vault", "secrets", "Secret"])("flags %s as a vault or secret segment", (segment) => {
    expect(isVaultOrSecretPath("/tmp/" + segment + "/state.json")).toBe(true);
    expect(isVaultOrSecretPath("C:\\data\\" + segment + "\\state.json")).toBe(true);
  });

  it("does not flag an ordinary config path", () => {
    expect(isVaultOrSecretPath("/tmp/sovereign/whats-new.json")).toBe(false);
  });
});

describe("userPathProblem", () => {
  it("rejects empty, NUL, and overlong paths", () => {
    expect(userPathProblem("")).toMatch(/non-empty/);
    expect(userPathProblem("a\0b")).toMatch(/NUL/);
    expect(userPathProblem("x".repeat(5000))).toMatch(/too long/);
    expect(userPathProblem(12)).toMatch(/non-empty/);
  });

  it("rejects a real symlink and a file-as-parent path", () => {
    const dir = tempDir();
    const target = path.join(dir, "real.json");
    writeFileSync(target, "{}\n");
    const link = path.join(dir, "link.json");
    symlinkSync(target, link);
    expect(userPathProblem(link)).toMatch(/symlink/i);

    const parent = path.join(dir, "file-parent");
    writeFileSync(parent, "x");
    expect(userPathProblem(path.join(parent, "child.json"))).toMatch(/parent is a file/i);
  });

  it("rejects a directory used as the state file", () => {
    const dir = tempDir();
    mkdirSync(path.join(dir, "folder"));
    expect(userPathProblem(path.join(dir, "folder"))).toMatch(/directory/i);
  });

  it("accepts a missing file under a real directory", () => {
    const dir = tempDir();
    expect(userPathProblem(path.join(dir, "seen.json"))).toBeNull();
  });

  it("uses path.posix rules for synthetic POSIX checks", () => {
    const fs: PathFs = {
      lstatSync: (target) => {
        if (target === "/tmp/file-parent") return stat("file");
        const error = Object.assign(new Error("ENOENT"), { code: "ENOENT" });
        throw error;
      },
    };
    expect(userPathProblem("/tmp/file-parent/child.json", { platform: "linux", fs })).toMatch(/parent is a file/i);
    expect(userPathProblem("/tmp/.vault/state.json", { platform: "linux", fs })).toMatch(/vault|secret/i);
  });

  it("treats Windows file-as-parent ENOENT as a refused path by checking ancestors", () => {
    const fs: PathFs = {
      lstatSync: (target) => {
        const normalized = target.replace(/\//g, "\\");
        if (/^[cC]:\\data\\file-parent$/i.test(normalized)) return stat("file");
        if (/^[cC]:\\data$/i.test(normalized) || /^[cC]:\\$/i.test(normalized) || /^[cC]:$/i.test(normalized)) return stat("dir");
        // Windows lstat of file\child throws ENOENT rather than ENOTDIR.
        throw Object.assign(new Error("ENOENT"), { code: "ENOENT" });
      },
    };
    expect(userPathProblem("C:\\data\\file-parent\\child.json", { platform: "win32", fs })).toMatch(/parent is a file/i);
    expect(userPathProblem("c:\\data\\file-parent\\child.json", { platform: "win32", fs })).toMatch(/parent is a file/i);
  });

  it("compares Windows drive letters without regard to case", () => {
    const seen: string[] = [];
    const fs: PathFs = {
      lstatSync: (target) => {
        seen.push(target);
        throw Object.assign(new Error("ENOENT"), { code: "ENOENT" });
      },
    };
    expect(userPathProblem("C:\\Users\\u\\state.json", { platform: "win32", fs })).toBeNull();
    expect(seen.some((item) => item.startsWith("c:\\") || item.startsWith("C:\\"))).toBe(true);
  });

  it("maps ENOTDIR to a file-as-parent refusal", () => {
    const fs: PathFs = {
      lstatSync: () => {
        throw Object.assign(new Error("ENOTDIR"), { code: "ENOTDIR" });
      },
    };
    expect(userPathProblem("/tmp/file/child.json", { platform: "linux", fs })).toMatch(/parent is a file/i);
  });

  it("refuses a relative path that resolves under a vault directory", () => {
    const dir = tempDir();
    const vault = path.join(dir, "vault");
    mkdirSync(vault);
    const previous = process.cwd();
    process.chdir(vault);
    try {
      expect(userPathProblem("state.json")).toMatch(/vault|secret/i);
    } finally {
      process.chdir(previous);
    }
  });

  it("treats a non-Error lstat failure as a missing path", () => {
    const fs: PathFs = {
      lstatSync: () => {
        // Node can reject with a non-Error; the walker must treat that as missing.
        // eslint-disable-next-line @typescript-eslint/only-throw-error -- coverage for a non-Error lstat failure.
        throw "boom";
      },
    };
    expect(userPathProblem("/tmp/missing-state.json", { platform: "linux", fs })).toBeNull();
  });

  it("refuses a symlink ancestor", () => {
    const dir = tempDir();
    const real = path.join(dir, "real");
    mkdirSync(real);
    const link = path.join(dir, "link-dir");
    symlinkSync(real, link);
    expect(userPathProblem(path.join(link, "state.json"))).toMatch(/symlink/i);
  });

  it("allows an OS root symlink ancestor such as macOS /var", () => {
    const fs: PathFs = {
      lstatSync: (target) => {
        if (target === "/var") return stat("link");
        if (target === "/" || target === "/var/folders" || target === "/var/folders/xx") return stat("dir");
        throw Object.assign(new Error("ENOENT"), { code: "ENOENT" });
      },
    };
    expect(userPathProblem("/var/folders/xx/seen.json", { platform: "darwin", fs })).toBeNull();
    expect(userPathProblem("/var", { platform: "darwin", fs })).toMatch(/symlink/i);
  });
});
