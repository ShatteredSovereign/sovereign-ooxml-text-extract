/**
 * Manual update check against the npm registry, used only by the opt-in
 * `update` command. Nothing calls it on startup or in the background.
 *
 * @packageDocumentation
 */

import { compareSemVer, parseSemVer } from "./semver.js";

/** Exit code: the check ran (up to date, update available, or not published). */
export const CHECK_UPDATE_OK = 0;
/** Exit code: the registry could not be checked. */
export const CHECK_UPDATE_FAILED = 2;

/** Time limit for the registry request, in milliseconds. */
export const CHECK_UPDATE_TIMEOUT_MS = 5000;

const MAX_RESPONSE_BYTES = 1024 * 1024;
const PACKAGE_NAME = /^(?:@[a-z0-9][a-z0-9._~-]*\/)?[a-z0-9][a-z0-9._~-]*$/;
const HTTP_OK = 200;
const HTTP_NOT_FOUND = 404;
const MAX_NPM_PACKAGE_NAME_LENGTH = 214;
const MAX_ERROR_DETAIL_CHARS = 200;

/** Outcome of a check. */
export type CheckUpdateStatus = "up-to-date" | "update-available" | "unpublished" | "error";

/** Machine-readable result of an npm registry check. */
export interface CheckUpdateResult {
  /** Package name. */
  readonly package: string;
  /** Installed version, from package.json. */
  readonly currentVersion: string;
  /** Version tagged `latest` on the registry, or null when it is unknown. */
  readonly latestVersion: string | null;
  /** True only when the registry's `latest` is newer than the installed version. */
  readonly updateAvailable: boolean;
  /** What the check found. */
  readonly status: CheckUpdateStatus;
  /** How to install the newer version; present only when an update is available. */
  readonly upgradeCommand?: string;
  /** Why the check failed; present only when `status` is `error`. */
  readonly error?: string;
}

/** The part of an HTTP response the check reads. */
export interface RegistryResponse {
  /** HTTP status code. */
  readonly status: number;
  /** Response body as text. */
  readonly text: () => Promise<string>;
}

/** Options for one registry request. */
export interface RegistryRequest {
  /** HTTP method; always GET. */
  readonly method: "GET";
  /** Abort signal that fires at the time limit. */
  readonly signal: AbortSignal;
  /** Request headers. */
  readonly headers: Readonly<Record<string, string>>;
  /** Redirect handling; redirects are refused so the request stays on the registry. */
  readonly redirect: "error";
}

/** Performs one HTTP GET. Replaced in tests so they never touch the network. */
export type RegistryFetcher = (url: string, init: RegistryRequest) => Promise<RegistryResponse>;

/** Options for {@link checkForUpdate}. */
export interface CheckUpdateOptions {
  /** HTTP client; defaults to the built-in `fetch`. */
  readonly fetcher?: RegistryFetcher;
  /** Time limit in milliseconds; defaults to {@link CHECK_UPDATE_TIMEOUT_MS}. */
  readonly timeoutMs?: number;
}

/** Where a registry check writes. */
export interface CheckUpdateIo {
  /** Write to standard output. */
  readonly out: (text: string) => void;
  /** Write to standard error. */
  readonly err: (text: string) => void;
}

/** Package name and installed version. */
export interface PackageInfo {
  /** Package name. */
  readonly name: string;
  /** Installed version. */
  readonly version: string;
}

/** The registry URL for a package's `latest` manifest. */
export function registryLatestUrl(name: string): string {
  const encoded = name.startsWith("@") ? "@" + encodeURIComponent(name.slice(1)) : encodeURIComponent(name);
  return "https://registry.npmjs.org/" + encoded + "/latest";
}

function failure(pkg: PackageInfo, error: string, latestVersion: string | null = null): CheckUpdateResult {
  return { package: pkg.name, currentVersion: pkg.version, latestVersion, updateAvailable: false, status: "error", error };
}

const defaultFetcher: RegistryFetcher = (url, init) => fetch(url, { ...init, signal: init.signal });

async function readBody(response: RegistryResponse): Promise<string | undefined> {
  const text = await response.text();
  return Buffer.byteLength(text, "utf8") > MAX_RESPONSE_BYTES ? undefined : text;
}

function manifestVersion(body: string): { version: string } | { problem: string } {
  let parsed: unknown;
  try {
    parsed = JSON.parse(body);
  } catch {
    return { problem: "the npm registry returned invalid JSON" };
  }
  if (typeof parsed !== "object" || parsed === null || Array.isArray(parsed)) {
    return { problem: "the npm registry returned an unexpected response" };
  }
  const version = (parsed as { version?: unknown }).version;
  if (typeof version !== "string" || parseSemVer(version) === undefined) {
    return { problem: "the npm registry returned no valid version" };
  }
  return { version };
}

async function readRegistryResponse(
  response: RegistryResponse,
): Promise<{ body: string } | { status: number } | { problem: string }> {
  if (response.status !== HTTP_OK) return { status: response.status };
  const body = await readBody(response);
  return body === undefined ? { problem: "the npm registry response was too large" } : { body };
}

function describeError(error: unknown): string {
  if (!(error instanceof Error)) return "network error";
  const cause = error.cause;
  const detail = cause instanceof Error && cause.message !== "" ? cause.message : error.message;
  const line = detail.split("\n", 1).join("");
  return line === "" ? "network error" : line.slice(0, MAX_ERROR_DETAIL_CHARS);
}

function fetchProblem(error: unknown, aborted: boolean, timeoutMs: number): { problem: string } {
  if (aborted) return { problem: "the npm registry did not answer within " + String(timeoutMs / 1000) + " seconds" };
  return { problem: "could not reach the npm registry (" + describeError(error) + ")" };
}

async function fetchLatest(
  pkg: PackageInfo,
  options: CheckUpdateOptions,
): Promise<{ body: string } | { status: number } | { problem: string }> {
  const controller = new AbortController();
  const timeoutMs = options.timeoutMs ?? CHECK_UPDATE_TIMEOUT_MS;
  const timer = setTimeout(() => {
    controller.abort();
  }, timeoutMs);
  try {
    const fetcher = options.fetcher ?? defaultFetcher;
    const response = await fetcher(registryLatestUrl(pkg.name), {
      method: "GET",
      signal: controller.signal,
      headers: { accept: "application/json" },
      redirect: "error",
    });
    return await readRegistryResponse(response);
  } catch (error) {
    return fetchProblem(error, controller.signal.aborted, timeoutMs);
  } finally {
    clearTimeout(timer);
  }
}

function statusResult(pkg: PackageInfo, status: number): CheckUpdateResult {
  if (status === HTTP_NOT_FOUND) {
    return { package: pkg.name, currentVersion: pkg.version, latestVersion: null, updateAvailable: false, status: "unpublished" };
  }
  return failure(pkg, "the npm registry answered with HTTP " + String(status));
}

function versionResult(pkg: PackageInfo, latest: string): CheckUpdateResult {
  const current = parseSemVer(pkg.version);
  const parsedLatest = parseSemVer(latest);
  if (current !== undefined && parsedLatest !== undefined && compareSemVer(parsedLatest, current) > 0) {
    return {
      package: pkg.name,
      currentVersion: pkg.version,
      latestVersion: latest,
      updateAvailable: true,
      status: "update-available",
      upgradeCommand: "npm install -g " + pkg.name + "@latest",
    };
  }
  return { package: pkg.name, currentVersion: pkg.version, latestVersion: latest, updateAvailable: false, status: "up-to-date" };
}

/**
 * Ask the npm registry once whether a newer version is published. Never throws.
 *
 * @param pkg - Package name and installed version.
 * @param options - Replaceable HTTP client and time limit.
 */
export async function checkForUpdate(pkg: PackageInfo, options: CheckUpdateOptions = {}): Promise<CheckUpdateResult> {
  if (parseSemVer(pkg.version) === undefined) {
    return failure(pkg, "the installed version " + JSON.stringify(pkg.version) + " is not a semantic version");
  }
  if (pkg.name.length > MAX_NPM_PACKAGE_NAME_LENGTH || !PACKAGE_NAME.test(pkg.name)) {
    return failure(pkg, "the package name is not a valid npm package name");
  }
  const fetched = await fetchLatest(pkg, options);
  if ("problem" in fetched) return failure(pkg, fetched.problem);
  if ("status" in fetched) return statusResult(pkg, fetched.status);
  const manifest = manifestVersion(fetched.body);
  return "problem" in manifest ? failure(pkg, manifest.problem) : versionResult(pkg, manifest.version);
}

/**
 * Human-readable lines for a registry check result.
 *
 * @param result - Registry check result.
 */
export function formatCheckUpdate(result: CheckUpdateResult): { readonly text: string; readonly isError: boolean } {
  const name = result.package;
  switch (result.status) {
    case "up-to-date": {
      const latest = result.latestVersion ?? "";
      const current = parseSemVer(result.currentVersion);
      const parsedLatest = parseSemVer(latest);
      const ahead = current !== undefined && parsedLatest !== undefined && compareSemVer(current, parsedLatest) > 0;
      const text = ahead
        ? name + " " + result.currentVersion + " is newer than the npm latest (" + latest + ").\n"
        : name + " " + result.currentVersion + " is up to date.\n";
      return { text, isError: false };
    }
    case "update-available":
      return {
        text:
          "Update available for " + name + ": " + result.currentVersion + " -> " + (result.latestVersion ?? "") + "\n" +
          "To upgrade: " + (result.upgradeCommand ?? "") + "\n" +
          "Or run the latest once with: npx " + name + "@latest\n" +
          "Nothing was installed.\n",
        isError: false,
      };
    case "unpublished":
      return { text: name + " " + result.currentVersion + ": no published version was found on the npm registry.\n", isError: false };
    case "error":
      return { text: "Could not check for updates: " + (result.error ?? "unknown error") + ".\n", isError: true };
  }
}
