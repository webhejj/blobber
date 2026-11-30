// Which library `remote setup` saves in an account: the one people mean when they use the account's name directly.
import { expect, test } from "bun:test";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { accountHome, loadConfig } from "../src/config.ts";

const sp = (drive: string) => `{tenant: t, drive: ${drive}, web: https://x.sharepoint.com/sites/A/Docs}`;

function project(yaml: string) {
  const dir = mkdtempSync(join(process.env.TMPDIR ?? tmpdir(), "blobber-accounts-"));
  writeFileSync(join(dir, "blobber.yaml"), yaml);
  return loadConfig(dir);
}

test("the remote named like the account wins, even when another sorts first", () => {
  const config = project(
    ["remotes:", `  aaa: {backend: sharepoint, account: team, sharepoint: ${sp("d-aaa")}}`, `  team: {backend: sharepoint, account: team, sharepoint: ${sp("d-team")}}`].join("\n"),
  );
  expect(accountHome(config, "team")?.name).toBe("team");
});

test("else the default remote, not the first one read", () => {
  const config = project(
    [
      "default: dios",
      "remotes:",
      `  adatcsapat: {backend: sharepoint, account: shelton-dios, sharepoint: ${sp("d-adat")}}`,
      `  dios: {backend: sharepoint, account: shelton-dios, sharepoint: ${sp("d-dios")}}`,
    ].join("\n"),
  );
  expect(accountHome(config, "shelton-dios")?.sharepoint?.drive).toBe("d-dios");
});

test("a default given as a collection counts as its remote", () => {
  const config = project(
    [
      "default: req",
      "remotes:",
      `  first: {backend: sharepoint, account: acc, sharepoint: ${sp("d-first")}}`,
      `  second: {backend: sharepoint, account: acc, sharepoint: ${sp("d-second")}}`,
      "collections:",
      "  req: {remote: second, root: Requirements}",
    ].join("\n"),
  );
  expect(accountHome(config, "acc")?.name).toBe("second");
});

test("else the first SharePoint remote on the account", () => {
  const config = project(["remotes:", `  one: {backend: sharepoint, account: acc, sharepoint: ${sp("d-one")}}`, `  two: {backend: sharepoint, account: acc, sharepoint: ${sp("d-two")}}`].join("\n"));
  expect(accountHome(config, "acc")?.name).toBe("one");
});
