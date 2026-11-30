import { existsSync, readdirSync, readFileSync, realpathSync, statSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";

/** Raised for a problem the user has to fix; main prints the message and exits with the code. */
export class UserError extends Error {
  constructor(
    message: string,
    readonly code = 1,
  ) {
    super(message);
  }
}

/** How a remote is reached. `sharepoint` is rclone's onedrive backend plus SharePoint links. */
export type Backend = "sharepoint" | "rclone";

export interface SharePointSettings {
  /** Microsoft Entra tenant id; used when the account is set up. */
  tenant: string;
  /** The document library's drive id, as Graph and rclone call it. */
  drive: string;
  /** The library's web URL, e.g. https://contoso.sharepoint.com/sites/X/Shared Documents (spaces allowed). */
  web: string;
}

/** Where files live, and how to reach them. */
export interface Remote {
  name: string;
  backend: Backend;
  /**
   * The rclone remote that holds the sign-in, without the colon. Several remotes can share one account: for a
   * SharePoint remote blobber chooses the document library on each call (`account,drive_id=…:path`), so one
   * sign-in reaches every library the person can open.
   */
  account: string;
  /** A folder inside the remote that blobber starts at; empty for all of it. */
  root: string;
  /** Whether push may write to it. Everything else blobber does only reads from a remote. */
  writable: boolean;
  /**
   * Where this remote's files are copied on this computer, absolute: paths below it are the remote's paths, so
   * where a copy came from can be read off its path. Default `<local>/<remote name>`.
   */
  local: string;
  description?: string;
  sharepoint?: SharePointSettings;
  /** The config file that defined it. */
  source: string;
}

export type Sync = "pull" | "push" | "push-then-pull" | "none";

/** A named, curated part of a remote, optionally copied to this computer. */
export interface Collection {
  name: string;
  remote: Remote;
  /** The folder in the remote, relative to the remote's root. */
  root: string;
  /**
   * Where the copy lives on this computer, absolute; undefined when the collection is not copied. By default the
   * collection's place in its remote's mirror (`<remote local>/<root>`); `outside` when the config put it elsewhere.
   */
  local?: string;
  outside: boolean;
  sync: Sync;
  description?: string;
  source: string;
}

/** A hand-written note about a folder or file, stored under its remote path. */
export interface Note {
  /** `<remote>:<path>`. */
  key: string;
  remote: string;
  path: string;
  note: string;
  owner?: string;
  tags: string[];
  /** Show a one-line summary in the TOC instead of the subtree. */
  collapse: boolean;
  source: string;
}

export interface TocSettings {
  /** The Markdown file `toc build` writes, absolute. */
  out: string;
  /** How many folder levels the tree shows below each remote's root. */
  depth: number;
  /** `toc check` lists folders without a note down to this level. */
  noteDepth: number;
}

export interface Config {
  /** The directory holding the blobber.yaml that was found. */
  project: string;
  /** That blobber.yaml, then every imported file, in the order they were read. */
  files: string[];
  remotes: Map<string, Remote>;
  collections: Map<string, Collection>;
  notes: Note[];
  defaultName?: string;
  /** The base directory for collection copies, absolute. */
  local: string;
  /** Where listings and the log go, absolute. Keep it out of git. */
  state: string;
  toc: TocSettings;
}

export const CONFIG_NAME = "blobber.yaml";

/** The nearest blobber.yaml at or above `from`. */
export function findConfig(from: string): string | undefined {
  let dir = resolve(from);
  for (;;) {
    const file = join(dir, CONFIG_NAME);
    if (existsSync(file)) return file;
    const parent = dirname(dir);
    if (parent === dir) return undefined;
    dir = parent;
  }
}

/**
 * Reads the nearest blobber.yaml and everything it imports. `import:` takes a file or a directory (every *.yaml
 * in it, by name), or a list of them, relative to the importing file; imported files may import further. Project
 * settings (`default`, `local`, `state`, `toc`) are read from the found blobber.yaml only; every file may add
 * `remotes`, `collections` and `notes`, and a name defined twice is an error naming both files.
 */
export function loadConfig(from: string = process.cwd()): Config {
  const rootFile = findConfig(from);
  if (!rootFile) throw new UserError(`blobber: no ${CONFIG_NAME} here or in any directory above`, 2);
  const project = dirname(rootFile);

  const files: string[] = [];
  const docs: { file: string; raw: Record<string, any> }[] = [];
  const visiting: string[] = [];
  const read = (file: string) => {
    const real = realpathSync(file);
    if (visiting.includes(real)) throw new UserError(`blobber: import cycle: ${[...visiting, real].join(" -> ")}`);
    if (files.includes(real)) return;
    visiting.push(real);
    files.push(real);
    let raw: Record<string, any>;
    try {
      raw = (Bun.YAML.parse(readFileSync(real, "utf8")) ?? {}) as Record<string, any>;
    } catch (error) {
      throw new UserError(`${real}: ${(error as Error).message} (a value containing ": " needs quotes)`);
    }
    docs.push({ file: real, raw });
    for (const target of toList(raw.import)) {
      const path = resolve(dirname(real), String(target));
      if (!existsSync(path)) throw new UserError(`${real}: import ${target}: no such file or directory`);
      if (statSync(path).isDirectory()) {
        for (const name of readdirSync(path).filter((n) => /\.ya?ml$/.test(n)).sort()) read(join(path, name));
      } else read(path);
    }
    visiting.pop();
  };
  read(rootFile);

  const root = docs[0].raw;
  const local = resolve(project, root.local ?? "data/blobber/local");
  const remotes = new Map<string, Remote>();
  const collections = new Map<string, Collection>();
  const owner = new Map<string, string>();

  const claim = (name: string, file: string, what: string) => {
    if (!/^[a-z0-9][a-z0-9-]*$/.test(name)) throw new UserError(`${file}: ${what} name "${name}" must be lower-case letters, digits and dashes`);
    const previous = owner.get(name);
    if (previous) throw new UserError(`blobber: "${name}" is defined in both ${previous} and ${file}; remote and collection names share one namespace`);
    owner.set(name, file);
  };

  for (const { file, raw } of docs) {
    for (const [name, r] of Object.entries((raw.remotes ?? {}) as Record<string, any>)) {
      claim(name, file, "remote");
      const backend = (r.backend ?? "rclone") as Backend;
      if (backend !== "sharepoint" && backend !== "rclone") throw new UserError(`${file}: remote ${name}: unknown backend "${backend}"`);
      if (r.rclone && !r.account) throw new UserError(`${file}: remote ${name}: "rclone:" is now "account:", the rclone remote holding the sign-in`);
      if (!r.account) throw new UserError(`${file}: remote ${name}: account (the rclone remote holding the sign-in) is required`);
      if (backend === "sharepoint" && !(r.sharepoint?.tenant && r.sharepoint?.drive && r.sharepoint?.web)) {
        throw new UserError(`${file}: remote ${name}: a sharepoint remote needs sharepoint.tenant, .drive and .web`);
      }
      remotes.set(name, {
        name,
        backend,
        account: String(r.account),
        // Only the trailing slash goes: some backends (local, sftp) need an absolute root.
        root: String(r.root ?? "").replace(/\/+$/, ""),
        writable: r.writable === true,
        // Explicit paths are relative to the project; the default is the remote's name under the local base.
        local: r.local ? resolve(project, String(r.local)) : join(local, name),
        description: r.description,
        sharepoint: r.sharepoint,
        source: file,
      });
    }
  }
  for (const { file, raw } of docs) {
    for (const [name, c] of Object.entries((raw.collections ?? {}) as Record<string, any>)) {
      claim(name, file, "collection");
      const remote = remotes.get(c.remote);
      if (!remote) throw new UserError(`${file}: collection ${name}: no remote "${c.remote}"`);
      const sync = (c.sync ?? (c.local === false ? "none" : "pull")) as Sync;
      if (!["pull", "push", "push-then-pull", "none"].includes(sync)) throw new UserError(`${file}: collection ${name}: unknown sync "${sync}"`);
      // No `local:` puts the copy in the remote's mirror at the collection's root; a path (relative to the project)
      // puts it elsewhere, for a copy that predates blobber; `local: false` or `sync: none` keeps no copy.
      const root = trimSlashes(String(c.root ?? ""));
      const outside = typeof c.local === "string";
      const copy = c.local === false || sync === "none" ? undefined : outside ? resolve(project, String(c.local)) : join(remote.local, root);
      collections.set(name, { name, remote, root, local: copy, outside, sync, description: c.description, source: file });
    }
  }

  const config: Config = {
    project,
    files,
    remotes,
    collections,
    notes: [],
    defaultName: root.default,
    local,
    state: resolve(project, root.state ?? "data/blobber"),
    toc: {
      out: resolve(project, root.toc?.out ?? "toc.md"),
      depth: root.toc?.depth ?? 4,
      noteDepth: root.toc?.noteDepth ?? 2,
    },
  };
  if (!config.defaultName && remotes.size === 1) config.defaultName = [...remotes.keys()][0];
  if (config.defaultName && !owner.has(config.defaultName)) throw new UserError(`${rootFile}: default "${config.defaultName}" is not a remote or collection`);

  for (const { file, raw } of docs) {
    for (const [i, n] of ((raw.notes ?? []) as any[]).entries()) {
      let loc: Loc;
      try {
        loc = parseLoc(config, String(n.path ?? ""));
      } catch (error) {
        throw new UserError(`${file}: note ${i + 1}: ${(error as Error).message.replace(/^blobber: /, "")}`);
      }
      config.notes.push({
        key: remoteKey(loc),
        remote: loc.remote.name,
        path: loc.path,
        note: String(n.note ?? ""),
        owner: n.owner,
        tags: n.tags ?? [],
        collapse: n.collapse === true,
        source: file,
      });
    }
  }
  return config;
}

function toList(value: unknown): unknown[] {
  if (value === undefined || value === null) return [];
  return Array.isArray(value) ? value : [value];
}

export function trimSlashes(path: string): string {
  return path.replace(/^\/+|\/+$/g, "");
}

export function joinPath(...parts: string[]): string {
  return parts.filter(Boolean).join("/");
}

/** A place in a remote. `path` is relative to the remote's root; `collection` is set when it was named through one. */
export interface Loc {
  remote: Remote;
  path: string;
  collection?: Collection;
}

/** `<remote>:<path>` or `<collection>:<path>`; a bare path is in the default remote or collection. */
export function parseLoc(config: Config, arg: string | undefined): Loc {
  const text = arg ?? "";
  const match = /^([a-z0-9][a-z0-9-]*):(.*)$/.exec(text);
  const name = match ? match[1] : config.defaultName;
  if (!name) throw new UserError(`blobber: "${text}" names no remote and there is no default; write <remote>:<path>`, 2);
  const rest = trimSlashes(match ? match[2] : text);
  const remote = config.remotes.get(name);
  if (remote) return { remote, path: rest };
  const collection = config.collections.get(name);
  if (collection) return { remote: collection.remote, path: joinPath(collection.root, rest), collection };
  throw new UserError(`blobber: no remote or collection "${name}"; blobber remote list and blobber collection list show them`, 2);
}

export function remoteKey(loc: Loc): string {
  return `${loc.remote.name}:${loc.path}`;
}

/** How a location is shown: through its collection when it was named through one. */
export function formatLoc(loc: Loc): string {
  if (loc.collection) return `${loc.collection.name}:${trimSlashes(loc.path.slice(loc.collection.root.length))}`;
  return remoteKey(loc);
}

/**
 * The rclone argument for a location. A SharePoint remote overrides the account's library on the call:
 * `account,drive_id=…,drive_type=documentLibrary:root/path`; any other remote is `account:root/path`.
 */
export function rcloneTarget(loc: Loc): string {
  const path = joinPath(loc.remote.root, loc.path);
  const sp = loc.remote.sharepoint;
  if (sp) return `${loc.remote.account},drive_id=${quoteParam(sp.drive)},drive_type=documentLibrary:${path}`;
  return `${loc.remote.account}:${path}`;
}

/** rclone connection-string values with a comma, colon or quote must be quoted, doubling inner quotes. */
function quoteParam(value: string): string {
  return /[,:'"]/.test(value) ? `'${value.replace(/'/g, "''")}'` : value;
}

/** The collection whose copy is kept outside the mirror and holds this location, deepest first. */
export function outsideCollection(config: Config, loc: Loc): Collection | undefined {
  const candidates = [...config.collections.values()].filter(
    (c) => c.outside && c.local && c.remote === loc.remote && (c.root === "" || loc.path === c.root || loc.path.startsWith(`${c.root}/`)),
  );
  return candidates.sort((a, b) => b.root.length - a.root.length)[0];
}

/** Where a location's copy is, or would be, on this computer: its place in the remote's mirror, unless a collection keeps it elsewhere. */
export function localPath(config: Config, loc: Loc): string {
  const c = outsideCollection(config, loc);
  if (c?.local) return join(c.local, trimSlashes(loc.path.slice(c.root.length)));
  return join(loc.remote.local, loc.path);
}

export function shortPath(path: string): string {
  const rel = relative(process.cwd(), path);
  return rel.startsWith("../../..") ? path : rel || ".";
}

/**
 * The remote whose library an account's rclone remote is created with. rclone saves one library in the account, and
 * tools other than blobber that use the account's name directly (`account:path`) reach that library, so it must be
 * the one people mean by that name: the remote named like the account, else the default remote, else the first.
 */
export function accountHome(config: Config, account: string): Remote | undefined {
  const sharing = [...config.remotes.values()].filter((r) => r.account === account && r.sharepoint);
  const named = sharing.find((r) => r.name === account);
  if (named) return named;
  const d = config.defaultName;
  const fallback = d ? (config.remotes.get(d) ?? config.collections.get(d)?.remote) : undefined;
  if (fallback && sharing.includes(fallback)) return fallback;
  return sharing[0];
}
