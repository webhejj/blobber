import { UserError } from "./config.ts";

/**
 * The rclone subcommands blobber may run. None of them writes to a remote: `copy` must have an absolute local path
 * as its destination (checked below), `check` only compares, `config` only edits the local rclone.conf.
 */
const ALLOWED = new Set(["lsjson", "lsf", "listremotes", "copy", "check", "config", "version"]);

export interface RunResult {
  code: number;
  stdout: string;
  stderr: string;
}

export async function rclone(args: string[], options: { inherit?: boolean } = {}): Promise<RunResult> {
  if (!ALLOWED.has(args[0])) throw new Error(`blobber: refusing to run rclone ${args[0]}`);
  if (args[0] === "copy" && !args[2]?.startsWith("/")) throw new Error(`blobber: refusing to copy to ${args[2]}: not a local path`);
  let proc;
  try {
    proc = Bun.spawn(["rclone", ...args], {
      stdin: options.inherit ? "inherit" : "ignore",
      stdout: options.inherit ? "inherit" : "pipe",
      stderr: options.inherit ? "inherit" : "pipe",
    });
  } catch {
    throw new UserError("blobber: rclone is not installed or not on PATH (https://rclone.org/install/)");
  }
  const [stdout, stderr] = options.inherit
    ? ["", ""]
    : await Promise.all([new Response(proc.stdout as ReadableStream).text(), new Response(proc.stderr as ReadableStream).text()]);
  return { code: await proc.exited, stdout, stderr };
}

export interface Entry {
  /** Relative to the listed directory, forward slashes. */
  path: string;
  size: number;
  modified: string;
  isDir: boolean;
}

/** Every file and folder below `target`, recursively, or `depth` levels of them. Folders are listed so empty ones count. */
export async function list(target: string, depth?: number): Promise<Entry[]> {
  const args = ["lsjson", target, "--no-mimetype", "--fast-list"];
  if (depth === undefined) args.push("-R");
  else args.push("--max-depth", String(depth));
  const result = await rclone(args);
  if (result.code !== 0) throw new UserError(`blobber: rclone could not list ${target}\n${lastLines(result.stderr)}`);
  const raw = JSON.parse(result.stdout || "[]") as { Path: string; Size: number; ModTime: string; IsDir: boolean }[];
  return raw.map((e) => ({ path: e.Path, size: e.IsDir ? 0 : e.Size, modified: e.ModTime, isDir: e.IsDir }));
}

export async function remotes(): Promise<Set<string>> {
  const result = await rclone(["listremotes"]);
  return new Set(result.stdout.split("\n").filter(Boolean).map((r) => r.replace(/:$/, "")));
}

export function lastLines(text: string, n = 3): string {
  return text.trim().split("\n").slice(-n).join("\n");
}
