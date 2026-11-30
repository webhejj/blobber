// End to end, offline: a throwaway workspace and an rclone remote of type `local`, in an rclone config of its own,
// so nothing here touches a real remote or the user's rclone.conf.
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import { appendFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, unlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

const BLOBBER = resolve(import.meta.dir, "../bin/blobber");
let base: string;
let ws: string; // the workspace: blobber.yaml here
let checkout: string; // a nested directory to run from
let store: string; // what the fake remote serves
let env: Record<string, string>;

function write(path: string, text: string) {
  mkdirSync(join(path, ".."), { recursive: true });
  writeFileSync(path, text);
}

async function run(args: string[], cwd = checkout) {
  const proc = Bun.spawn([BLOBBER, ...args], { cwd, env, stdout: "pipe", stderr: "pipe" });
  const [stdout, stderr] = await Promise.all([new Response(proc.stdout).text(), new Response(proc.stderr).text()]);
  return { code: await proc.exited, stdout, stderr, all: stdout + stderr };
}

beforeAll(() => {
  base = mkdtempSync(join(process.env.TMPDIR ?? tmpdir(), "blobber-e2e-"));
  ws = join(base, "workspace");
  checkout = join(ws, "some-repo", "src");
  store = join(base, "store");
  mkdirSync(checkout, { recursive: true });

  // The fake remote: requirements with a subfolder, an empty folder, an archive.
  write(join(store, "Requirements/Mobile/spec.docx"), "mobile spec v1");
  write(join(store, "Requirements/Mobile/feedback.xlsx"), "feedback");
  write(join(store, "Requirements/Map/map-spec.docx"), "map spec");
  write(join(store, "Archive/2024/old.txt"), "old");
  mkdirSync(join(store, "Empty"), { recursive: true });
  write(join(store, "readme.txt"), "top-level file");

  const rcloneConf = join(base, "rclone.conf");
  writeFileSync(rcloneConf, "[fake]\ntype = local\n");
  env = { ...(process.env as Record<string, string>), RCLONE_CONFIG: rcloneConf };

  // A shared project repo beside the checkouts, imported by the workspace's blobber.yaml.
  write(
    join(ws, "blobber.yaml"),
    ["import: shared-project/blobber/", "default: files", "local: data/local", "state: data/state", "toc: {out: docs/toc.md, depth: 3, noteDepth: 1}", ""].join("\n"),
  );
  write(
    join(ws, "shared-project/blobber/10-files.yaml"),
    [
      "remotes:",
      "  files:",
      "    backend: rclone",
      "    account: fake",
      `    root: ${JSON.stringify(store)}`,
      "    description: Fake store",
      "  nowhere:",
      "    account: not-set-up",
      "collections:",
      "  req:",
      "    remote: files",
      "    root: Requirements",
      "  archive:",
      "    remote: files",
      "    root: Archive",
      "    sync: none",
      "  old:",
      "    remote: files",
      "    root: Archive/2024",
      "    local: legacy/old-copy",
      "",
    ].join("\n"),
  );
  write(
    join(ws, "shared-project/blobber/20-notes.yaml"),
    [
      "notes:",
      '  - path: "files:"',
      "    note: The fake store's root",
      "  - path: req:Mobile",
      "    note: Mobile app requirements and user feedback",
      "    tags: [mobile]",
      "  - path: files:Archive",
      "    note: Frozen",
      "    collapse: true",
      "  - path: files:Gone/Folder",
      "    note: A folder that does not exist",
      "",
    ].join("\n"),
  );
});

afterAll(() => {
  if (base && !process.env.KEEP) rmSync(base, { recursive: true, force: true });
});

describe("configuration", () => {
  test("found by walking up, imports a directory, says what each file defines", async () => {
    const r = await run(["config"]);
    expect(r.code).toBe(0);
    expect(r.stdout).toContain(`project: ${ws}`);
    expect(r.stdout).toMatch(/imports .*10-files\.yaml: remotes files, nowhere; collections req, archive, old/);
    expect(r.stdout).toMatch(/imports .*20-notes\.yaml: 4 notes/);
  });

  test("no blobber.yaml above: exit 2", async () => {
    const r = await run(["config"], base);
    expect(r.code).toBe(2);
    expect(r.stderr).toContain("no blobber.yaml");
  });

  test("help without a config", async () => {
    const r = await run(["--help"], base);
    expect(r.code).toBe(0);
    expect(r.stdout).toContain("collection pull");
  });

  test("unknown location", async () => {
    const r = await run(["ls", "nope:x"]);
    expect(r.code).toBe(2);
    expect(r.stderr).toContain('no remote or collection "nope"');
  });
});

describe("remotes", () => {
  test("list shows which accounts are set up", async () => {
    const r = await run(["remote", "list"]);
    expect(r.stdout).toMatch(/files \(default\)\s+\[rclone, read-only, account fake\]/);
    expect(r.stdout).toContain("account not-set-up NOT SET UP");
  });

  test("check: reachable and not", async () => {
    const ok = await run(["remote", "check", "files"]);
    expect(ok.code).toBe(0);
    expect(ok.stdout).toContain("files: reachable, 3 folders at the top");
    const bad = await run(["remote", "check", "nowhere"]);
    expect(bad.code).toBe(1);
    expect(bad.stdout).toContain("NOT reachable");
  });

  test("open needs a SharePoint remote", async () => {
    const r = await run(["open", "req:Mobile"]);
    expect(r.code).toBe(1);
    expect(r.stderr).toContain("not a SharePoint remote");
  });
});

describe("listing", () => {
  test("ls counts files recursively and shows empty folders", async () => {
    const r = await run(["ls", "--depth", "2"]);
    expect(r.code).toBe(0);
    expect(r.stdout).toMatch(/^files:\s+5 files/);
    expect(r.stdout).toContain("Empty/  empty");
    expect(r.stdout).toMatch(/Requirements\/\s+3 files/);
    expect(r.stdout).toMatch(/\n  Mobile\/\s+2 files/);
    expect(r.stdout).toContain("readme.txt");
  });

  test("ls through a collection", async () => {
    const r = await run(["ls", "req:"]);
    expect(r.stdout).toMatch(/^req:\s+3 files/);
    expect(r.stdout).toContain("Map/");
  });

  test("find before any listing: notes only, and says there is no listing", async () => {
    const r = await run(["find", "mobile"]);
    expect(r.code).toBe(0);
    expect(r.stdout).toContain("files:Requirements/Mobile  [note]");
    expect(r.stderr).toContain("no saved listing");
  });
});

describe("table of contents", () => {
  test("build writes the tree with notes and collections, then reports", async () => {
    const r = await run(["toc", "build"]);
    expect(r.code).toBe(1); // one note points at a folder that does not exist
    const toc = readFileSync(join(ws, "docs/toc.md"), "utf8");
    expect(toc).toContain("Generated by `blobber toc build`");
    expect(toc).toContain("The fake store's root");
    expect(toc).toMatch(/- Requirements\/ · 3 files, .* · collection `req`/);
    expect(toc).toMatch(/- Mobile\/ · 2 files, .* · Mobile app requirements/);
    expect(toc).toMatch(/- Archive\/ · 1 file, .* · collection `archive` · Frozen/);
    expect(toc).not.toContain("2024/"); // collapsed
    expect(toc).toContain("- Empty/ · empty");
    expect(r.stdout).toContain("Notes whose path is gone (1)");
    expect(r.stdout).toContain("files:Gone/Folder");
    expect(r.stdout).toContain("files:Empty"); // no note
    expect(r.stdout).toContain("Remotes left out, could not be listed (1)");
    expect(r.stdout).toContain("nowhere:");
  });

  test("check reuses the saved listing", async () => {
    const r = await run(["toc", "check"]);
    expect(r.code).toBe(1);
    expect(r.stdout).toContain("files:Gone/Folder");
  });
});

describe("collections", () => {
  test("list shows copies, and archive has none", async () => {
    const r = await run(["collection", "list"]);
    expect(r.stdout).toMatch(/req\s+files:Requirements\s+\[pull\]/);
    expect(r.stdout).toContain("(not pulled yet)");
    expect(r.stdout).toMatch(/archive[\s\S]*no local copy/);
  });

  test("status before the first pull", async () => {
    const r = await run(["collection", "status", "req"]);
    expect(r.code).toBe(1);
    expect(r.stdout).toContain("not pulled yet");
  });

  test("pull --dry-run copies nothing", async () => {
    const r = await run(["collection", "pull", "req", "--dry-run"]);
    expect(r.code).toBe(0);
    expect(existsSync(join(ws, "data/local/files/Requirements/Mobile/spec.docx"))).toBe(false);
  });

  test("pull, then status is clean", async () => {
    expect((await run(["collection", "pull", "req"])).code).toBe(0);
    expect(readFileSync(join(ws, "data/local/files/Requirements/Mobile/spec.docx"), "utf8")).toBe("mobile spec v1");
    const r = await run(["collection", "status", "req"]);
    expect(r.code).toBe(0);
    expect(r.stdout).toContain("req: 3 same, 0 only on the remote, 0 only local, 0 changed");
  });

  test("status sees a changed, a missing and a local-only file", async () => {
    appendFileSync(join(ws, "data/local/files/Requirements/Mobile/feedback.xlsx"), " edited");
    unlinkSync(join(ws, "data/local/files/Requirements/Map/map-spec.docx"));
    write(join(ws, "data/local/files/Requirements/notes-of-mine.txt"), "mine");
    const r = await run(["collection", "status", "req"]);
    expect(r.code).toBe(1);
    expect(r.stdout).toContain("1 same, 1 only on the remote, 1 only local, 1 changed");
  });

  test("pull restores the missing file and never deletes the local-only one", async () => {
    expect((await run(["collection", "pull", "req"])).code).toBe(0);
    expect(existsSync(join(ws, "data/local/files/Requirements/Map/map-spec.docx"))).toBe(true);
    expect(existsSync(join(ws, "data/local/files/Requirements/notes-of-mine.txt"))).toBe(true);
  });

  test("ls --local and find see both sides", async () => {
    const ls = await run(["ls", "--local", "req:"]);
    expect(ls.stdout).toContain("(local: ");
    expect(ls.stdout).toContain("notes-of-mine.txt");
    const found = await run(["find", "spec"]);
    expect(found.stdout).toMatch(/files:Requirements\/Map\/map-spec\.docx\s+\[remote\+local\]/);
    const mine = await run(["find", "notes", "of", "mine"]);
    expect(mine.stdout).toMatch(/files:Requirements\/notes-of-mine\.txt\s+\[local only\]/);
  });

  test("find folds accents and folds matches under a noted folder into the note", async () => {
    write(join(store, "Requirements/Követelmények/átvétel.txt"), "x");
    await run(["toc", "build"]);
    const r = await run(["find", "kovetelmenyek"]);
    expect(r.stdout).toContain("files:Requirements/Követelmények/  [remote]");
    const mobile = await run(["find", "mobile"]);
    expect(mobile.stdout).toContain("[note]");
    expect(mobile.stdout).not.toContain("Mobile/spec.docx");
  });

  test("a collection kept outside the mirror is pulled there, and ls --local and get follow it", async () => {
    expect((await run(["collection", "pull", "old"])).code).toBe(0);
    expect(readFileSync(join(ws, "legacy/old-copy/old.txt"), "utf8")).toBe("old");
    expect(existsSync(join(ws, "data/local/files/Archive"))).toBe(false);
    const ls = await run(["ls", "--local", "files:Archive/2024"]);
    expect(ls.stdout).toContain("legacy/old-copy");
    const list = await run(["collection", "list"]);
    expect(list.stdout).toContain("(outside the mirror)");
  });

  test("a collection with sync: none cannot be pulled", async () => {
    const r = await run(["collection", "pull", "archive"]);
    expect(r.code).toBe(1);
    expect(r.stderr).toContain("not copied");
  });
});

describe("get", () => {
  test("a file inside a copied collection lands in the copy", async () => {
    write(join(store, "Requirements/Map/new.docx"), "new");
    const r = await run(["get", "req:Map/new.docx"]);
    expect(r.code).toBe(0);
    expect(readFileSync(join(ws, "data/local/files/Requirements/Map/new.docx"), "utf8")).toBe("new");
  });

  test("a file outside any collection lands in the remote's mirror too", async () => {
    const r = await run(["get", "files:readme.txt"]);
    expect(r.code).toBe(0);
    expect(readFileSync(join(ws, "data/local/files/readme.txt"), "utf8")).toBe("top-level file");
  });

  test("a folder, with --to", async () => {
    const r = await run(["get", "files:Archive/2024", "--to", join(base, "out")]);
    expect(r.code).toBe(0);
    expect(readFileSync(join(base, "out/2024/old.txt"), "utf8")).toBe("old");
  });
});

describe("safety", () => {
  test("rclone refuses anything that could write to a remote", async () => {
    const { rclone } = await import("../src/rclone.ts");
    for (const cmd of ["sync", "delete", "purge", "move", "moveto", "copyto", "mkdir", "rmdir", "bisync"]) {
      await expect(rclone([cmd, "fake:x", "fake:y"])).rejects.toThrow("refusing to run rclone");
    }
    await expect(rclone(["copy", "/tmp/x", "fake:dest"])).rejects.toThrow("not a local path");
  });

  test("the store was not changed by anything above, except the files the test wrote into it", () => {
    expect(readFileSync(join(store, "Requirements/Mobile/feedback.xlsx"), "utf8")).toBe("feedback");
    expect(existsSync(join(store, "Requirements/notes-of-mine.txt"))).toBe(false);
  });

  test("every command was logged", () => {
    const lines = readFileSync(join(ws, "data/state/blobber.log"), "utf8").trim().split("\n");
    expect(lines.length).toBeGreaterThan(15);
    const first = JSON.parse(lines[0]);
    expect(first.args).toEqual(["config"]);
    expect(first.cwd).toBe(checkout);
  });
});

describe("configuration errors", () => {
  test("a name defined twice names both files", async () => {
    write(join(ws, "shared-project/blobber/30-dup.yaml"), "remotes:\n  files: {account: fake}\n");
    const r = await run(["config"]);
    expect(r.code).toBe(1);
    expect(r.stderr).toMatch(/"files" is defined in both .*10-files\.yaml and .*30-dup\.yaml/);
    unlinkSync(join(ws, "shared-project/blobber/30-dup.yaml"));
  });

  test("bad YAML names the file", async () => {
    write(join(ws, "shared-project/blobber/30-bad.yaml"), "notes:\n  - path: req:\n    note: x\n");
    const r = await run(["config"]);
    expect(r.code).toBe(1);
    expect(r.stderr).toContain("30-bad.yaml");
    unlinkSync(join(ws, "shared-project/blobber/30-bad.yaml"));
  });

  test("an old rclone: key says what it is now", async () => {
    write(join(ws, "shared-project/blobber/30-old.yaml"), "remotes:\n  old: {rclone: fake}\n");
    const r = await run(["config"]);
    expect(r.stderr).toContain('"rclone:" is now "account:"');
    unlinkSync(join(ws, "shared-project/blobber/30-old.yaml"));
  });
});
