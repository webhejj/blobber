import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { type Config, type Remote, rcloneTarget } from "./config.ts";
import { type Entry, list } from "./rclone.ts";

/** A remote's full file listing, saved so find and toc work without asking the remote again. */
export interface Snapshot {
  remote: string;
  taken: string;
  files: Entry[];
}

export function snapshotFile(config: Config, remote: string): string {
  return join(config.state, "listings", `${remote}.json`);
}

export async function takeSnapshot(config: Config, remote: Remote): Promise<Snapshot> {
  const files = await list(rcloneTarget({ remote, path: "" }));
  const snapshot = { remote: remote.name, taken: new Date().toISOString(), files };
  mkdirSync(join(config.state, "listings"), { recursive: true });
  writeFileSync(snapshotFile(config, remote.name), JSON.stringify(snapshot));
  return snapshot;
}

export function readSnapshot(config: Config, remote: string): Snapshot | undefined {
  const file = snapshotFile(config, remote);
  return existsSync(file) ? (JSON.parse(readFileSync(file, "utf8")) as Snapshot) : undefined;
}

/** What is below one folder, counted recursively. */
export interface Folder {
  path: string;
  files: number;
  bytes: number;
  modified: string;
  children: Map<string, Folder>;
  /** Files directly in this folder, by name. */
  own: Entry[];
}

/** Builds the folder tree, with recursive counts, from a flat recursive listing; folder entries only add the folder. */
export function folderTree(entries: Entry[]): Folder {
  const root: Folder = { path: "", files: 0, bytes: 0, modified: "", children: new Map(), own: [] };
  for (const file of entries) {
    const parts = file.path.split("/");
    let node = root;
    const isDir = file.isDir;
    if (!isDir) add(node, file);
    for (let i = 0; i < (isDir ? parts.length : parts.length - 1); i++) {
      let child = node.children.get(parts[i]);
      if (!child) {
        child = { path: parts.slice(0, i + 1).join("/"), files: 0, bytes: 0, modified: "", children: new Map(), own: [] };
        node.children.set(parts[i], child);
      }
      node = child;
      if (!isDir) add(node, file);
    }
    if (!isDir) node.own.push(file);
  }
  return root;
}

function add(folder: Folder, file: Entry) {
  folder.files += 1;
  folder.bytes += file.size;
  if (file.modified > folder.modified) folder.modified = file.modified;
}

export function findFolder(root: Folder, path: string): Folder | undefined {
  if (!path) return root;
  let node: Folder | undefined = root;
  for (const part of path.split("/")) node = node?.children.get(part);
  return node;
}

export function humanSize(bytes: number): string {
  const units = ["B", "KB", "MB", "GB", "TB"];
  let value = bytes;
  let unit = 0;
  while (value >= 1000 && unit < units.length - 1) {
    value /= 1000;
    unit += 1;
  }
  return `${value < 10 && unit > 0 ? value.toFixed(1) : Math.round(value)} ${units[unit]}`;
}

export function fileCount(n: number): string {
  return n === 1 ? "1 file" : `${n} files`;
}

export function day(iso: string): string {
  return iso.slice(0, 10);
}

/** Every file below a local directory, recursively, in the same shape as a remote listing. Empty if it is missing. */
export function listLocal(dir: string): Entry[] {
  const out: Entry[] = [];
  const walk = (abs: string, rel: string) => {
    let names: string[];
    try {
      names = readdirSync(abs);
    } catch {
      return;
    }
    for (const name of names) {
      if (name === ".DS_Store" || name.startsWith("~$") || name.startsWith(".~lock.")) continue;
      const path = rel ? `${rel}/${name}` : name;
      const stat = statSync(join(abs, name));
      if (stat.isDirectory()) walk(join(abs, name), path);
      else out.push({ path, size: stat.size, modified: stat.mtime.toISOString(), isDir: false });
    }
  };
  walk(dir, "");
  return out;
}

/** "3 files, 1.2 MB, 2026-11-30", or "empty" for a folder with no files below it. */
export function folderFacts(folder: Folder): string {
  return folder.files === 0 ? "empty" : `${fileCount(folder.files)}, ${humanSize(folder.bytes)}, ${day(folder.modified)}`;
}
