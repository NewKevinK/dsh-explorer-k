# dsh-explorer-k

A Windows 11-style file explorer inside DeepSeek Harness (DSH): an **Explorador** entry in the left sidebar with folder/file tabs, breadcrumbs, a command bar, quick access, drag & drop uploads, rich viewers, WinRAR compression, and `.bat`/`.cmd` execution.

> **Note on names:** the repository is `dsh-explorer-k`, but the npm package inside keeps the historical name `@local/dsh-plugin-win11-explorer` so existing installs keep working.

## Features

- **Tabs** — folder tabs keep their own history (back / forward / up) and address; opening a file opens a viewer tab.
- **Navigation** — back, forward, up, and clickable breadcrumbs that turn into an editable path field for pasting absolute paths.
- **Command bar** — new folder / `.txt` / `.md` / `.html` / `.bat`, cut / copy / paste / rename / delete (with confirmation), attach & upload, sorting, two view modes, and a properties panel.
- **Two-column body** — pinned folders (reorderable, persisted in `localStorage`), quick access (workspace, Desktop, Downloads, Documents, Pictures), and this PC's drives; the column collapses on narrow windows.
- **Drag & drop and fast paste** — dropping files uploads them to the active folder; `Ctrl+V` uploads clipboard files or performs the internal cut/copy.
- **Windows 11 context menu** — open in new tab, run `.bat`/`.cmd`, download (or as `.zip`), compress to `.rar`/`.zip`, extract here / into folder, cut, copy, paste, rename, delete, pin/unpin, properties.
- **Viewers** — images (zoom, pixel size), PDF (native), video (Range-aware streaming for seeking), text/code (editable with save, markdown rendering, isolated HTML preview), and Office `.docx`/`.xlsx`/`.pptx` with a choice between exact Office PDF (via local COM) and quick in-browser rendering.

Full behavior details and the security model live in [docs/DETAIL.md](docs/DETAIL.md).

## Requirements

- **Windows** — the plugin uses `cmd.exe`, PowerShell, and Win32 COM.
- **DeepSeek Harness 0.4.x** (`engines.dsh: ^0.4.0-rc.2`).
- Optional, each unlocking one feature family:
  - **WinRAR** — `.rar` creation and `.rar`/`.7z` extraction.
  - **7-Zip** — `.7z` extraction without WinRAR.
  - **Microsoft Office** — exact Office→PDF conversion (PowerPoint opens visibly during conversion because its COM server requires a visible window).
  - `.zip` works everywhere through PowerShell, with no extra tools.

## Install

The repository ships prebuilt `index.js` / `client.js`, so installation needs **no build step and no build-script permission**.

**Straight from GitHub** (CLI):

```sh
dsh plugin --profile <your-profile> add github:NewKevinK/dsh-explorer-k
```

**From the Web GUI:** ask your DSH agent to install the bundle `github:NewKevinK/dsh-explorer-k`, or use **Plugins → Add plugin** after cloning (below).

**From a clone:**

```sh
git clone https://github.com/NewKevinK/dsh-explorer-k.git
dsh plugin --profile <your-profile> add ./dsh-explorer-k
```

After installing, the **Explorador** row appears in the left sidebar. Pin folders and UI preferences persist per browser.

## Configuration

The default root is the DSH workspace folder (`Documents\deepseek-harness\default-workspace` under your home directory) when it exists, and your home directory otherwise. Override it per profile in `cordis.patch.yml`:

```yaml
- id: win11-explorer
  name: '@local/dsh-plugin-win11-explorer'
  config:
    root: 'D:\Projects'
```

Remember a patch row replaces the whole `config` of the row it targets.

## Security

This plugin reads, writes, deletes, compresses, and **executes** files on the host machine. It is built for a personal DSH instance you trust:

- Every host route sits behind DSH's authenticated-session policy, so only logged-in browser sessions reach a handler.
- Deletes are real deletes (no recycle bin), confirmed in the UI, and refuse drive roots, the configured root, and system directories.
- Only `.bat`/`.cmd` scripts can be run, through `cmd.exe` with a timeout; extraction refuses zip-slip entries.
- **Only expose your DSH web server on a trusted network.** Never forward its port to the internet.

See [SECURITY.md](SECURITY.md) for reporting vulnerabilities.

## Development

```sh
npm install
npm run typecheck   # tsc --noEmit, zero errors
npm run build       # esbuild -> index.js + client.js
node test/smoke.mjs # route smoke test (Windows; runs in a temp folder)
node test/office.mjs # optional: needs Microsoft Office (Word COM)
```

`index.js` and `client.js` are **generated from `src/` and committed** so installs need no build. If you change anything under `src/`, run `npm run build` and commit the rebuilt artifacts together with the source change.

Layout: `src/host.ts` (host routes), `src/client.ts` (sidebar panel + viewers), `build.mjs` (esbuild), `docs/DETAIL.md` (full feature and security notes).

## Limitations

- Text reads stop at 2 MiB; binary files are refused instead of shown as mojibake.
- `.rar` needs WinRAR; `.7z` needs 7-Zip or WinRAR; `.zip` needs nothing extra.
- Office→PDF needs the matching Office application installed.
- Deletes bypass the recycle bin.

## Contributing

Contributions are welcome — see [CONTRIBUTING.md](CONTRIBUTING.md). Please open an issue first for large changes.

## License

[MIT](LICENSE)