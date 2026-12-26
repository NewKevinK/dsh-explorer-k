# Windows 11 Explorer

A left-sidebar **Explorador** panel that recreates the Windows 11 File
Explorer inside DeepSeek Harness, built for a laptop (mouse/keyboard) with a
touch fallback for phones. It runs beside — never replacing — the older
*Editor* plugin, so both can be compared in parallel.

## What it does

- **Tabs.** Folder tabs keep their own history (back / forward / up) and
  address; opening a file opens a viewer tab. `+` starts a new folder tab,
  `×` closes one.
- **Navigation.** Back, forward, up, and clickable breadcrumbs that turn into
  an editable path field for pasting absolute paths. No search bar.
- **Command bar** (collapsible with `⌄`/`⌃`): *Nuevo* (folder, `.txt`, `.md`,
  `.html`, `.bat`), cut / copy / paste / rename / delete (with confirmation)
  / attach & upload, sort by name / date / type / size, two view modes
  (Details list vs. large icons), and a properties panel.
- **Two-column body.** Pinned folders (persisted in `localStorage`, reorderable),
  quick access (workspace, Desktop, Downloads, Documents, Pictures) and this
  PC's drives on the left; files and viewers on the right. The left column
  collapses below 860px.
- **Drag & drop and fast paste.** Dropping laptop files uploads them to the
  active folder; `Ctrl+V` uploads clipboard files, or performs the internal
  cut/copy when the plugin's clipboard holds entries.
- **Windows 11 context menu** (right-click on PC, ~500 ms long-press on touch):
  open in new tab, run `.bat`/`.cmd`, download (or as `.zip`), compress to
  `.rar`/`.zip`, extract here / into folder, cut, copy, paste, rename, delete,
  pin/unpin, properties.
- **Viewers.** Images (checkerboard background, zoom, pixel size, download),
  PDF (native `<iframe>`), video (HTML5 `<video>` over a Range-aware stream),
  text/code (editable monospace with save + `*` dirty marker, plain view with
  markdown rendering and isolated `srcdoc` HTML preview, symbol bar on touch),
  and Office `.docx`/`.xlsx`/`.pptx` with a two-choice selector: exact
  **Office PDF** view via local COM, or a quick in-browser render
  (`mammoth`, `xlsx`, slide-text extraction).

## Host routes and security

All routes live under `/win11-explorer` and are registered with the web
server's `auth: 'required'` policy, so only authenticated browser sessions
(login cookie) reach a handler; since DSH 0.3.0 the old
`connection.requestRejection` fence no longer exists. Listing, read, write,
mkdir, upload, download, preview
(binary streaming with HTTP `Range` support for video seeking), move, copy,
delete (recursive, with drive-root and system-directory validation), run
(`.bat`/`.cmd` through `cmd.exe /c` with a timeout), archive/extract (WinRAR
`Rar.exe`, with PowerShell `Compress-Archive`/`Expand-Archive` fallback for
`.zip`), on-the-fly `.zip` download, and on-demand Office→PDF conversion
(temporary PowerShell COM script, output cached in `os.tmpdir()` by mtime).

## Configuration

The shipped default root is the DSH workspace folder
(`Documents\deepseek-harness\default-workspace` under the user's home directory)
when it exists, and the home directory otherwise. A plugin row may override it
with `config.root` in `cordis.patch.yml`. Absolute paths navigate anywhere the
Host process can read; every route stays behind the authenticated connection
fence.

## Limitations

- Text reads stop at 2 MiB; binary files are refused instead of shown as
  mojibake.
- `.rar` creation and `.rar`/`.7z` extraction need WinRAR; `.zip` works
  without it through PowerShell. `.7z` without WinRAR needs 7-Zip.
- Office conversion needs the matching Office application installed (COM);
  PowerPoint opens visibly during conversion because its COM server requires
  a visible window.
- Deletes are real deletes (no recycle bin) and are confirmed in the UI.
