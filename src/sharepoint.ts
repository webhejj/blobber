import type { Loc } from "./config.ts";

/**
 * The browser link for a location in a SharePoint document library. A folder opens in the library view; a file
 * opens the view of its folder, since a file link depends on the file type.
 */
export function webLink(loc: Loc, isFile: boolean): string | undefined {
  const sp = loc.remote.sharepoint;
  if (!sp) return undefined;
  const library = new URL(sp.web.replace(/ /g, "%20"));
  const libraryPath = decodeURIComponent(library.pathname).replace(/\/+$/, "");
  const parts = [loc.remote.root, loc.path].filter(Boolean).join("/").split("/").filter(Boolean);
  if (isFile) parts.pop();
  const folder = [libraryPath, ...parts].join("/");
  return `${library.origin}${library.pathname.replace(/\/+$/, "")}/Forms/AllItems.aspx?id=${encodeURIComponent(folder)}`;
}
