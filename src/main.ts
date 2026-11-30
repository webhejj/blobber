import { appendFileSync, existsSync, mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import {
  accountHome,
  type Collection,
  type Config,
  formatLoc,
  joinPath,
  loadConfig,
  type Loc,
  localPath,
  parseLoc,
  rcloneTarget,
  type Remote,
  shortPath,
  UserError,
} from "./config.ts";
import { day, fileCount, type Folder, folderFacts, folderTree, humanSize, listLocal, readSnapshot, takeSnapshot } from "./listing.ts";
import { lastLines, list, rclone, remotes } from "./rclone.ts";
import { webLink } from "./sharepoint.ts";
import { checkToc, renderToc } from "./toc.ts";

const USAGE = `blobber: find your way around remote file stores

A remote is where files live (a SharePoint document library, a bucket). A collection is a named folder in a
remote, usually copied to this computer. Locations are <remote>:<path> or <collection>:<path>; a bare path is
in the default one.

  find <words>...               search notes, the saved remote listings and the local copies (offline)
  ls [<loc>] [--depth N]        live listing of the remote: folders with file counts, size, last change
  ls --local [<loc>]            the same for the copy on this computer
  get <loc> [--to DIR]          copy a file or folder from the remote to this computer
  open <loc>                    print the browser link (SharePoint remotes)

  remote list                   the remotes, whether their account is set up, read-only or writable
  remote setup [<remote>]       set up the account (once per sign-in); you sign in with your own account
  remote check [<remote>]       can blobber reach it
  collection list               the collections, their remote folder and local copy
  collection status [<name>]    the local copy against the remote
  collection pull [<name>] [--dry-run]
                                copy what is new or changed on the remote to this computer (never deletes)

  toc build                     list every remote again, write the table of contents, then check
  toc check                     notes or collections whose folder is gone, folders with no note

  config                        which blobber.yaml was found, what it imports, what each file defines

Configuration: the nearest blobber.yaml at or above this directory, plus whatever it imports.
Every command is logged to <state>/blobber.log. Not yet: search (SharePoint full text), push.`;

export async function main(args: string[]): Promise<number> {
  try {
    return await dispatch(args);
  } catch (error) {
    if (error instanceof UserError) {
      console.error(error.message);
      return error.code;
    }
    throw error;
  }
}

async function dispatch(args: string[]): Promise<number> {
  const [command, ...rest] = args;
  if (command === undefined || command === "-h" || command === "--help" || command === "help") {
    console.log(USAGE);
    return command === undefined ? 2 : 0;
  }
  const config = loadConfig();
  log(config, args);
  const { positional, flags } = parseArgs(rest);
  const depth = numberFlag(flags, "depth", 1);
  switch (command) {
    case "find":
      return find(config, positional);
    case "ls":
      return flags.local !== undefined ? lsLocal(config, positional[0], depth) : ls(config, positional[0], depth);
    case "get":
      return get(config, positional[0], flags.to);
    case "open":
      return open(config, positional[0]);
    case "remote":
      return remote(config, positional);
    case "collection":
      return collection(config, positional, flags);
    case "toc":
      return toc(config, positional);
    case "config":
      return showConfig(config);
    default:
      throw new UserError(`blobber: unknown command "${command}"; blobber --help lists them`, 2);
  }
}

const BOOLEAN_FLAGS = new Set(["local", "dry-run"]);

function parseArgs(args: string[]): { positional: string[]; flags: Record<string, string> } {
  const positional: string[] = [];
  const flags: Record<string, string> = {};
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (!arg.startsWith("--")) {
      positional.push(arg);
      continue;
    }
    const [key, value] = arg.slice(2).split("=", 2);
    flags[key] = value ?? (BOOLEAN_FLAGS.has(key) ? "" : (args[++i] ?? ""));
  }
  return { positional, flags };
}

function numberFlag(flags: Record<string, string>, name: string, fallback: number): number {
  if (flags[name] === undefined) return fallback;
  const value = Number(flags[name]);
  if (!Number.isInteger(value) || value < 1) throw new UserError(`blobber: --${name} must be a whole number above 0`, 2);
  return value;
}

/** One JSON line per command, so there is a record of what blobber was asked to do and from where. */
function log(config: Config, args: string[]) {
  try {
    mkdirSync(config.state, { recursive: true });
    const entry = { at: new Date().toISOString(), cwd: process.cwd(), args, user: process.env.USER };
    appendFileSync(join(config.state, "blobber.log"), JSON.stringify(entry) + "\n");
  } catch {
    // A log that cannot be written never stops a read.
  }
}

function fold(text: string): string {
  return text.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase();
}

function linkLine(loc: Loc, isFile: boolean): string {
  const link = webLink(loc, isFile);
  return link ? `\n    ${link}` : "";
}

/** A path find saw: on the remote's saved listing, in a local copy, or both. */
interface Hit {
  remote: Remote;
  path: string;
  isDir: boolean;
  onRemote: boolean;
  local?: string;
}

async function find(config: Config, words: string[]): Promise<number> {
  if (words.length === 0) throw new UserError("blobber: find needs at least one word", 2);
  const terms = words.map(fold);
  const matches = (text: string) => terms.every((t) => fold(text).includes(t));
  const shown = new Set<string>();
  let found = 0;

  for (const note of config.notes) {
    if (!matches(`${note.key} ${note.note} ${note.tags.join(" ")} ${note.owner ?? ""}`)) continue;
    const loc = { remote: config.remotes.get(note.remote)!, path: note.path };
    const copy = localPath(config, loc);
    console.log(`${note.key}  [note]\n    ${note.note}${linkLine(loc, false)}${copy && existsSync(copy) ? `\n    local: ${shortPath(copy)}` : ""}`);
    shown.add(note.key);
    found += 1;
  }

  const hits = new Map<string, Hit>();
  const add = (remote: Remote, path: string, isDir: boolean, local?: string) => {
    const key = `${remote.name}:${path}`;
    const hit = hits.get(key) ?? { remote, path, isDir, onRemote: false };
    if (local === undefined) hit.onRemote = true;
    else hit.local = local;
    hits.set(key, hit);
  };
  /** Adds a file and every folder above it; `local` maps a remote path to its copy, absent for the remote. */
  const addWithFolders = (remote: Remote, path: string, local?: (p: string) => string) => {
    const parts = path.split("/");
    for (let i = 1; i <= parts.length; i++) {
      const p = parts.slice(0, i).join("/");
      add(remote, p, i < parts.length, local?.(p));
    }
  };

  const ages: string[] = [];
  const listed = new Set<string>();
  for (const r of config.remotes.values()) {
    const snapshot = readSnapshot(config, r.name);
    if (snapshot) listed.add(r.name);
    if (!snapshot) {
      ages.push(`${r.name}: no saved listing, run blobber toc build`);
      continue;
    }
    const days = Math.floor((Date.now() - Date.parse(snapshot.taken)) / 86_400_000);
    ages.push(`${r.name} listed ${day(snapshot.taken)}${days > 7 ? `, ${days} days ago: blobber toc build refreshes it` : ""}`);
    for (const f of snapshot.files) {
      if (f.isDir) add(r, f.path, true);
      else addWithFolders(r, f.path);
    }
  }
  // What is on this computer: each remote's mirror, and the collections kept outside it.
  for (const r of config.remotes.values()) {
    for (const f of listLocal(r.local)) addWithFolders(r, f.path, (p) => join(r.local, p));
  }
  for (const c of config.collections.values()) {
    if (!c.outside || !c.local) continue;
    for (const f of listLocal(c.local)) addWithFolders(c.remote, joinPath(c.root, f.path), (p) => join(c.local!, p.slice(c.root.length)));
  }

  const matched = [...hits.entries()].filter(([key, h]) => !shown.has(key) && matches(h.path));
  // A path below a folder that also matched adds nothing: show the shallowest matches.
  const keys = new Set([...matched.map(([k]) => k), ...shown]);
  const shallow = matched
    .filter(([, h]) => {
      const parts = h.path.split("/");
      for (let i = 1; i < parts.length; i++) if (keys.has(`${h.remote.name}:${parts.slice(0, i).join("/")}`)) return false;
      return true;
    })
    .sort(([a], [b]) => a.localeCompare(b, "hu"));

  for (const [key, h] of shallow.slice(0, 50)) {
    // "local only" is a claim about the remote, so it needs a listing of it; without one, just "local".
    const where = h.onRemote && h.local ? "remote+local" : h.onRemote ? "remote" : listed.has(h.remote.name) ? "local only" : "local";
    console.log(`${key}${h.isDir ? "/" : ""}  [${where}]${linkLine({ remote: h.remote, path: h.path }, !h.isDir)}${h.local ? `\n    local: ${shortPath(h.local)}` : ""}`);
    found += 1;
  }
  if (shallow.length > 50) console.log(`… and ${shallow.length - 50} more`);
  console.error(`(${ages.join("; ")})`);
  if (found === 0) console.error("blobber: nothing found");
  return found > 0 ? 0 : 1;
}

async function ls(config: Config, arg: string | undefined, depth: number): Promise<number> {
  const loc = parseLoc(config, arg);
  printTree(formatLoc(loc), folderTree(await list(rcloneTarget(loc))), depth);
  return 0;
}

function lsLocal(config: Config, arg: string | undefined, depth: number): number {
  const loc = parseLoc(config, arg);
  const dir = localPath(config, loc);
  if (!existsSync(dir)) throw new UserError(`blobber: nothing of ${formatLoc(loc)} on this computer yet (${shortPath(dir)}); blobber get or collection pull fetches it`);
  printTree(`${formatLoc(loc)} (local: ${shortPath(dir)})`, folderTree(listLocal(dir)), depth);
  return 0;
}

function printTree(title: string, root: Folder, depth: number) {
  console.log(`${title}  ${fileCount(root.files)}, ${humanSize(root.bytes)}${root.modified ? `, last change ${day(root.modified)}` : ""}`);
  printLevel(root, depth, "");
}

function printLevel(folder: Folder, depth: number, indent: string) {
  const children = [...folder.children.values()].sort((a, b) => a.path.localeCompare(b.path, "hu"));
  for (const child of children) {
    console.log(`${indent}${child.path.split("/").pop()}/  ${folderFacts(child)}`);
    if (depth > 1) printLevel(child, depth - 1, indent + "  ");
  }
  for (const file of folder.own.sort((a, b) => a.path.localeCompare(b.path, "hu"))) {
    console.log(`${indent}${file.path.split("/").pop()}  ${humanSize(file.size)}, ${day(file.modified)}`);
  }
}

/** Copies to the location's place in its remote's mirror (or in a collection kept outside it), unless --to says otherwise. */
async function get(config: Config, arg: string | undefined, to: string | undefined): Promise<number> {
  if (!arg) throw new UserError("blobber: get needs a location", 2);
  const loc = parseLoc(config, arg);
  const name = loc.path.split("/").pop() ?? "";
  const parentPath = loc.path.includes("/") ? loc.path.slice(0, loc.path.lastIndexOf("/")) : "";
  const isDir = (await list(rcloneTarget({ remote: loc.remote, path: parentPath }), 1)).some((e) => e.path === name && e.isDir);
  const target = to
    ? join(to.startsWith("/") ? to : join(process.cwd(), to), name)
    : localPath(config, loc);
  mkdirSync(isDir ? target : dirname(target), { recursive: true });
  const result = await rclone(["copy", rcloneTarget(loc), isDir ? target : dirname(target)]);
  if (result.code !== 0) throw new UserError(`blobber: rclone could not copy ${formatLoc(loc)}\n${lastLines(result.stderr)}`);
  console.log(shortPath(target));
  return 0;
}

function open(config: Config, arg: string | undefined): number {
  const loc = parseLoc(config, arg);
  const link = webLink(loc, /\.[A-Za-z0-9]{1,5}$/.test(loc.path));
  if (!link) throw new UserError(`blobber: remote ${loc.remote.name} has no browser link (not a SharePoint remote)`);
  console.log(link);
  return 0;
}

async function remote(config: Config, args: string[]): Promise<number> {
  const [sub, name] = args;
  const pick = (n: string | undefined): Remote[] => {
    if (!n) return [...config.remotes.values()];
    const r = config.remotes.get(n);
    if (!r) throw new UserError(`blobber: no remote "${n}"`, 2);
    return [r];
  };
  switch (sub) {
    case "list": {
      const known = await remotes().catch(() => new Set<string>());
      for (const r of config.remotes.values()) {
        const flags = [r.backend, r.writable ? "writable" : "read-only", known.has(r.account) ? `account ${r.account}` : `account ${r.account} NOT SET UP`];
        console.log(`${r.name}${r.name === config.defaultName ? " (default)" : ""}  [${flags.join(", ")}]`);
        if (r.description) console.log(`    ${r.description}`);
        if (r.sharepoint) console.log(`    ${r.sharepoint.web}`);
      }
      return 0;
    }
    case "setup":
      return setup(config, pick(name));
    case "check": {
      let failed = 0;
      for (const r of pick(name)) {
        const result = await rclone(["lsf", rcloneTarget({ remote: r, path: "" }), "--max-depth", "1", "--dirs-only"]);
        if (result.code !== 0) failed += 1;
        const top = result.stdout.split("\n").filter(Boolean).length;
        console.log(`${r.name}: ${result.code === 0 ? `reachable, ${top} folders at the top` : `NOT reachable\n${lastLines(result.stderr)}`}`);
      }
      return failed ? 1 : 0;
    }
    default:
      throw new UserError("blobber: remote list | setup [<remote>] | check [<remote>]", 2);
  }
}

/**
 * Sets up each account the given remotes use, once: an rclone onedrive remote for the tenant. rclone opens the
 * browser and the person signs in with their own account. Remotes sharing an account need no setup of their own.
 */
async function setup(config: Config, targets: Remote[]): Promise<number> {
  const known = await remotes();
  const done = new Set<string>();
  for (const r of targets) {
    if (done.has(r.account)) continue;
    done.add(r.account);
    if (known.has(r.account)) {
      console.log(`${r.name}: account ${r.account} is set up; to sign in again: rclone config reconnect ${r.account}:`);
      continue;
    }
    if (!r.sharepoint) {
      console.log(`${r.name}: blobber sets up only SharePoint accounts; create rclone remote ${r.account} with rclone config`);
      continue;
    }
    // rclone keeps one library in the account; blobber overrides it on every call, but `account:path` used directly
    // by another script reaches this one, so it must be the library people mean by the account's name.
    const home = accountHome(config, r.account) ?? r;
    console.log(`${r.name}: setting up account ${r.account} (its own library: ${home.name}); sign in with your own account when the browser opens`);
    const result = await rclone(
      ["config", "create", r.account, "onedrive", `tenant=${home.sharepoint!.tenant}`, `drive_id=${home.sharepoint!.drive}`, "drive_type=documentLibrary"],
      { inherit: true },
    );
    if (result.code !== 0) throw new UserError(`blobber: rclone config create failed for ${r.account}`);
  }
  return 0;
}

/** Never copied or compared: macOS metadata and the lock files Office and LibreOffice leave beside open files. */
const JUNK = ["--filter", "- .DS_Store", "--filter", "- ~$*", "--filter", "- .~lock.*#"];

async function collection(config: Config, args: string[], flags: Record<string, string>): Promise<number> {
  const [sub, name] = args;
  const pick = (n: string | undefined): Collection[] => {
    if (!n) return [...config.collections.values()].filter((c) => c.local);
    const c = config.collections.get(n);
    if (!c) throw new UserError(`blobber: no collection "${n}"`, 2);
    if (!c.local) throw new UserError(`blobber: collection ${n} is not copied to this computer (sync: none)`);
    return [c];
  };
  switch (sub) {
    case "list":
      for (const c of config.collections.values()) {
        const copy = c.local ? `${shortPath(c.local)}${c.outside ? " (outside the mirror)" : ""}${existsSync(c.local) ? "" : " (not pulled yet)"}` : "no local copy";
        console.log(`${c.name}  ${c.remote.name}:${c.root}  [${c.sync}]\n    local: ${copy}${c.description ? `\n    ${c.description}` : ""}`);
      }
      return 0;
    case "status": {
      let differ = 0;
      for (const c of pick(name)) {
        if (!existsSync(c.local!)) {
          console.log(`${c.name}: not pulled yet (blobber collection pull ${c.name})`);
          differ += 1;
          continue;
        }
        // rclone check --combined: "=" same, "+" only on the remote, "-" only local, "*" differs, "!" error.
        const result = await rclone(["check", rcloneTarget({ remote: c.remote, path: c.root }), c.local!, "--combined", "-", ...JUNK]);
        const lines = result.stdout.split("\n").filter(Boolean);
        const pick = (mark: string) => lines.filter((l) => l.startsWith(`${mark} `));
        const [same, remoteOnly, localOnly, changed, errors] = ["=", "+", "-", "*", "!"].map(pick);
        if (remoteOnly.length + localOnly.length + changed.length + errors.length) differ += 1;
        console.log(
          `${c.name}: ${same.length} same, ${remoteOnly.length} only on the remote, ${localOnly.length} only local, ` +
            `${changed.length} changed${errors.length ? `, ${errors.length} errors` : ""}`,
        );
        for (const l of [...remoteOnly, ...changed, ...localOnly, ...errors].slice(0, 10)) console.log(`    ${l}`);
      }
      return differ ? 1 : 0;
    }
    case "pull": {
      const dry = flags["dry-run"] !== undefined;
      // Without a name only plain pull collections: one that is also pushed from here may hold local work not yet
      // published, which a pull would overwrite. Those are pulled by name, deliberately.
      const targets = name ? pick(name) : pick(undefined).filter((c) => c.sync === "pull");
      for (const c of pick(undefined).filter((c) => !name && c.sync !== "pull")) console.log(`${c.name}: sync is ${c.sync}; pull it by name`);
      for (const c of targets) {
        if (c.sync === "push") {
          console.log(`${c.name}: sync is push; nothing to pull`);
          continue;
        }
        mkdirSync(c.local!, { recursive: true });
        console.log(`${c.name}: ${c.remote.name}:${c.root} -> ${shortPath(c.local!)}${dry ? " (dry run)" : ""}`);
        const args = ["copy", rcloneTarget({ remote: c.remote, path: c.root }), c.local!, "-v", "--stats-one-line", ...JUNK];
        if (dry) args.push("--dry-run");
        const result = await rclone(args, { inherit: true });
        if (result.code !== 0) throw new UserError(`blobber: pulling ${c.name} failed`);
      }
      return 0;
    }
    default:
      throw new UserError("blobber: collection list | status [<name>] | pull [<name>] [--dry-run]", 2);
  }
}

async function toc(config: Config, args: string[]): Promise<number> {
  switch (args[0]) {
    case "build": {
      const snapshots = [];
      const skipped: string[] = [];
      for (const r of config.remotes.values()) {
        process.stderr.write(`listing ${r.name}… `);
        try {
          const snapshot = await takeSnapshot(config, r);
          process.stderr.write(`${fileCount(snapshot.files.filter((f) => !f.isDir).length)}\n`);
          snapshots.push(snapshot);
        } catch (error) {
          // One remote that can't be reached (not signed in, offline) doesn't stop the others.
          if (!(error instanceof UserError)) throw error;
          process.stderr.write("failed\n");
          skipped.push(`${r.name}: ${error.message.split("\n").slice(-1)[0]}`);
        }
      }
      mkdirSync(dirname(config.toc.out), { recursive: true });
      writeFileSync(config.toc.out, renderToc(config, snapshots));
      console.log(shortPath(config.toc.out));
      const status = report(checkToc(config, snapshots));
      if (skipped.length) {
        console.log(`\nRemotes left out, could not be listed (${skipped.length}):`);
        for (const s of skipped) console.log(`  ${s}`);
        return 1;
      }
      return status;
    }
    case "check": {
      const snapshots = [...config.remotes.keys()].map((r) => readSnapshot(config, r)).filter((s) => s !== undefined);
      if (snapshots.length === 0) throw new UserError("blobber: no saved listings yet; run blobber toc build");
      return report(checkToc(config, snapshots));
    }
    default:
      throw new UserError("blobber: toc build | check", 2);
  }
}

function report({ orphans, lostCollections, unnoted }: ReturnType<typeof checkToc>): number {
  if (orphans.length) {
    console.log(`\nNotes whose path is gone (${orphans.length}):`);
    for (const n of orphans) console.log(`  ${n.key}  (${shortPath(n.source)})`);
  }
  if (lostCollections.length) {
    console.log(`\nCollections whose folder is gone (${lostCollections.length}):`);
    for (const c of lostCollections) console.log(`  ${c.name}: ${c.remote.name}:${c.root}  (${shortPath(c.source)})`);
  }
  if (unnoted.length) {
    console.log(`\nFolders without a note (${unnoted.length}):`);
    for (const k of unnoted) console.log(`  ${k}`);
  }
  return orphans.length || lostCollections.length ? 1 : 0;
}

function showConfig(config: Config): number {
  console.log(`project: ${config.project}`);
  console.log(`local copies: ${shortPath(config.local)}   state: ${shortPath(config.state)}   toc: ${shortPath(config.toc.out)}`);
  if (config.defaultName) console.log(`default: ${config.defaultName}`);
  for (const [i, file] of config.files.entries()) {
    const r = [...config.remotes.values()].filter((x) => x.source === file).map((x) => x.name);
    const c = [...config.collections.values()].filter((x) => x.source === file).map((x) => x.name);
    const n = config.notes.filter((x) => x.source === file).length;
    const parts = [r.length ? `remotes ${r.join(", ")}` : "", c.length ? `collections ${c.join(", ")}` : "", n ? `${n} notes` : ""].filter(Boolean);
    console.log(`${i === 0 ? "found  " : "imports"} ${shortPath(file)}${parts.length ? `: ${parts.join("; ")}` : ""}`);
  }
  return 0;
}
