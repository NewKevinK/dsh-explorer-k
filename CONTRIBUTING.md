# Contributing

Thanks for your interest in improving `dsh-explorer-k`! Small fixes and new
viewer features are very welcome; open an issue first for large changes so we
can agree on the shape before you invest the work.

## Ground rules

- The plugin is **Windows-only** by design (`cmd.exe`, PowerShell, Win32 COM).
  Keep it that way unless there is a strong reason to discuss.
- It runs with the full file permissions of the DSH host process and can
  execute `.bat`/`.cmd` scripts. Treat every change to routes, path
  handling, or the delete/run code as security-sensitive and call it out in
  the pull request.
- Never commit personal paths, tokens, or machine-specific configuration.
  Machine facts belong in `config.root` overrides, not in the source.

## Development setup

Requires Node.js 20+ on Windows.

```sh
npm install
npm run typecheck   # must pass with zero errors
npm run build       # esbuild -> index.js + client.js
node test/smoke.mjs # exercises every host route in a temp folder
```

`node test/office.mjs` additionally verifies the Office→PDF COM conversion
and needs Microsoft Word installed; skip it otherwise.

The smoke test creates everything under a temporary directory and cleans it
up afterwards; it never touches your workspace. Steps that need optional
desktop tools (WinRAR, Office) skip or note themselves instead of failing on
machines that lack them.

## Generated artifacts

`index.js` and `client.js` are built from `src/` by `build.mjs` and are
**committed on purpose**: the repository ships prebuilt so that installing
from GitHub needs no build step and no build-script permission.

If you change anything under `src/`:

1. `npm run typecheck`
2. `npm run build`
3. Commit the rebuilt `index.js` / `client.js` **together with** the source
   change, in the same commit.

A pull request whose built artifacts do not match its sources will be asked
to rebuild.

## Style

- TypeScript strict mode; `npm run typecheck` must be clean.
- Match the existing style: no semicolons at line ends, single quotes,
  two-space indentation.
- Keep comments explanatory ("why"), not narrating ("what").
- UI strings go through the EN/ES dictionaries in `src/client.ts` (and
  `locale/*.json` for metadata); do not hardcode user-facing copy.

## Pull requests

- One feature or fix per pull request.
- Describe what changed, why, and how you verified it (which commands you
  ran, what you clicked).
- Note any DSH version compatibility impact; the bundle declares
  `engines.dsh` and DSH re-checks it at install time.
- By contributing you agree your contributions are licensed under the
  project's [MIT license](LICENSE).