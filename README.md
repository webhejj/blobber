# blobber

Find your way around remote file stores: a SharePoint document library today, other rclone or rsync stores later.
A project names its **remotes** (where files live), its **collections** (folders in a remote worth a name, usually
copied to this computer) and keeps short **notes** about folders. blobber lists the remotes, writes a table of
contents from the listing and the notes, finds things in the notes, the remotes and the local copies, and copies
what you need to your computer.

```bash
blobber find requirements mobile          # notes, saved remote listings and local copies, offline
blobber ls requirements: --depth 2        # live listing with file counts, size, last change
blobber ls --local requirements:          # the copy on this computer
blobber collection pull requirements      # copy what is new on the remote (never deletes)
blobber collection status                 # local copies against the remotes
blobber open requirements:Mobile          # the SharePoint link
blobber toc build                         # list every remote, write the table of contents
blobber toc check                         # notes whose folder is gone, folders without a note
```

**Status: early.** It reads SharePoint libraries through rclone. Not yet: full-text search, push.

## Why

Shared drives grow by everyone putting things wherever they were when they had the file. After a year nobody,
the people who made it included, can say where anything is, and agents can't either. A hand-written table of
contents goes stale the week after it is written. blobber splits it: the tree is generated from the remote every
time, and only the notes, which no listing can produce, are written by hand. `toc check` says which notes have
lost their folder and which folders have no note, so keeping it current is a short list, not a re-survey.

## Install

Requires [Bun](https://bun.sh) and [rclone](https://rclone.org/install/). From a checkout:

```bash
bun install
ln -s "$PWD/bin/blobber" ~/.local/bin/blobber
```

## Configuration

blobber reads the nearest `blobber.yaml` at or above the directory you run it in, and every file it imports.
`blobber config` shows which file was found and what each imported file defines. See
[examples/workspace](examples/workspace).

- **`blobber.yaml`** holds the project settings: `default`, `local` (the base directory for copies), `state`
  (listings and the log) and `toc`. It can also hold anything an imported file can.
- **`import:`** takes a file or a directory (every `*.yaml` in it, by name), or a list of them, relative to the
  importing file. Imported files may import further. So the SharePoint remotes can be versioned in one file, a
  bucket in another, and a workspace-level `blobber.yaml` can import them from a shared project repository.
- **`remotes:`** where files live: `backend` (`sharepoint` or `rclone`), `account` (the rclone remote that holds
  the sign-in), an optional `root` inside it, `writable` (default false) and, for SharePoint, `tenant`, `drive`
  (the document library's id) and `web` (its URL).
- **`collections:`** a named folder in a remote: `remote`, `root`, `sync` (`pull` by default, `push`,
  `push-then-pull`, `none`) and `local` (only for a copy kept outside the mirror, see below; `false` for none).
- **`notes:`** `{path, note, owner?, tags?, collapse?}`, a flat list so a moved folder is a one-line change.
  `collapse: true` shows one line in the TOC instead of the subtree.

### Local copies mirror the remote

Everything blobber copies to this computer lands in its remote's **mirror**, `<local>/<remote>/<path as on the
remote>`: `blobber get docs:Requirements/Mobile/spec.docx` puts it in `<local>/docs/Requirements/Mobile/spec.docx`,
and a collection with root `Requirements` is copied to `<local>/docs/Requirements`. Where a copy came from can be
read off its path, collections that overlap share their files, and renaming a collection moves nothing. A remote
can set its own `local:` (relative to the project) when it belongs elsewhere, and a collection can set one for a
copy that predates blobber. blobber writes only inside these directories, so a `local:` base can sit beside other
material that blobber does not manage.

A name defined in two files is an error naming both. Remotes and collections share one namespace, so a location
is `<remote>:<path>` or `<collection>:<path>`; a bare path is in the default. Notes are stored under the remote
path, so they don't depend on how collections are cut. In YAML, a value that contains `": "` or ends in `:`
needs quotes: `path: "requirements:"`.

### Accounts and sign-in

An **account** is an rclone remote that holds one person's sign-in. blobber never reads or stores the token:
rclone keeps it in that person's `rclone.conf` and refreshes it there. For a SharePoint remote, blobber picks the
document library on each call by overriding the account's library
(`account,drive_id=…,drive_type=documentLibrary:path`), so **one sign-in reaches every library** the person can
open, and adding a library is a few lines of config, not another sign-in.

`blobber remote setup` creates each account that isn't there yet, once. rclone still saves one library in the
account, and a script that uses the account's name directly (`account:path`) reaches that one, so setup saves the
library of the remote named like the account, else the default remote's, else the first. rclone opens a browser and **you sign in
with your own account**; nobody copies anyone's config.

To keep the token encrypted at rest, encrypt `rclone.conf` (`rclone config`, then `s` for "set configuration
password") and let rclone ask the macOS Keychain for the password on each run, e.g.
`export RCLONE_PASSWORD_COMMAND="security find-generic-password -a $USER -s rclone -w"`.

## Safety

- Nothing blobber does today writes to a remote. It runs only these rclone subcommands: `lsjson`, `lsf`,
  `listremotes`, `check`, `version`, `config` (the local rclone.conf only) and `copy` with an absolute local path
  as the destination. The allow-list and the destination check are in [src/rclone.ts](src/rclone.ts).
- `collection pull` uses `copy`, not `sync`: it never deletes a local file either.
- Every command is logged, one JSON line, to `<state>/blobber.log`.
- The planned `push` will be the only command that writes to a remote, only to one marked `writable: true`, and
  a dry run unless given `--yes`.

## Not yet

- `search`: SharePoint full-text search through Microsoft Graph, which also looks inside documents.
- `collection push`: guarded uploads for collections with `sync: push` or `push-then-pull`.
- An `rsync` backend, for NAS shares and photo archives.
