# CLAUDE.md

Builds a dataroom folder from the WPC Excel document catalogue. It reads the catalogue, picks the rows flagged for the chosen room, and copies each linked SharePoint file from the local OneDrive sync into an `Area/Area2/.../Area5` folder tree (blank levels skipped). It renames each file to `yyyyMMdd <Short Title><ext>` and writes a timestamped `Catalog.xlsx` index of the room.

## Running

```
npm install
node buildroom.js
```

There are no npm scripts and no tests. Lint with `npx eslint .` (the `standard` style: no semicolons, 2-space indent, a space before function parens). It needs Node 18+ for global `fetch`. Paths are Windows-only and are built with `\\`.

## Files

- [buildroom.js](buildroom.js): the main script. It runs at load time, with no exports.
- [graph.js](graph.js): MSAL device-code login and Microsoft Graph `/shares` lookup, used to resolve SharePoint short links. Tokens are cached in `.msal-cache.json`, which is gitignored and must never be committed.
- [config.js](config.js): all settings, edited by hand before each run.
- [shims/buffer-equal-constant-time](shims/buffer-equal-constant-time): a local replacement for a transitive msal dependency that breaks on Node 25+ (`SlowBuffer` was removed). It is wired in through `overrides` in package.json.

## config.js

- `folderSet` selects the machine profile (`laptop`, `sable`, `cloud`). Each profile gives the catalogue location, the `outFolder`, and `sps`, which maps SharePoint site names (e.g. `WPCWorking`) to their local synced folders.
- `room` is a key of `rooms`. Its `filterColumn` is the catalogue column that must be truthy for a row to be included; `false` includes every row. The output goes to `outFolder + room`.
- `dryrun` builds the folders and the catalogue without copying files. `folderOnly` skips copying and logging the copies.
- `catalogColumns` are the extra columns copied into the room's Catalog.xlsx.
- `HSSColumns` is used only by the `___HSS` room branch, which is currently disabled because no room has that name.

Machine-specific edits to config.js (`folderSet`, paths) are routine, and the working tree often has them uncommitted.

## Catalogue expectations

- Worksheet `Documents`, header in row 1.
- Required columns: `Link`, `Folder`, `FileName`, `Date`, `Short Title`, `Area` (`Area2`–`Area5` optional; the list is `areaColumns` in buildroom.js), plus the room's filter column.
- The script parses three kinds of link:
  1. Full `.../Shared Documents/...` URLs.
  2. Library view links (`AllItems.aspx?id=...`).
  3. Short sharing links (`/:x:/s/...`). These are resolved through Graph and cached back into the `Folder` (`site/path/`) and `FileName` columns.
- When any short links are resolved, the master catalogue is rewritten (a `.bak.xlsx` copy is made first), even on a dry run. This fails if the file is open in Excel.
- Files that already exist in the output are not copied again. They are marked with status `New` only when they were just copied.
