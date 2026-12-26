# Security policy

## Threat model

`dsh-explorer-k` gives an authenticated DSH browser session full control of
the host file system within the configured root: listing, reading, writing,
uploading, downloading, moving, copying, **deleting** (recursively, no recycle
bin), compressing, extracting, converting Office documents through local COM,
and **executing `.bat`/`.cmd` scripts** through `cmd.exe`. It also spawns
PowerShell, WinRAR, and 7-Zip.

This is intended for a personal DSH instance on a trusted network. The
built-in mitigations are:

- Every route is registered with the web server's `auth: 'required'` policy,
  so unauthenticated requests never reach a handler.
- Deletes refuse drive roots, the configured root, and known system
  directories (`C:\Windows`, `Program Files`, …), and are confirmed in the UI.
- Only `.bat` and `.cmd` files can be executed, with a bounded timeout.
- Extraction refuses zip-slip entries (paths escaping the destination).
- Text reads are bounded (2 MiB) and binary files are refused.

These mitigations reduce accidents; they do **not** make the plugin safe to
expose to untrusted users.

## Deployment guidance

- **Never forward the DSH web server port to the internet or an untrusted
  network.** Anyone who authenticates to DSH can read, change, and delete
  files on the host.
- Set `config.root` to the narrowest folder that is useful; the plugin can
  navigate anywhere the host process can read via absolute paths regardless.
- Review any `.bat`/`.cmd` files you keep near folders the explorer shows —
  they are one right-click away from running.

## Reporting a vulnerability

Please **do not** open a public issue for security problems. Use GitHub's
private reporting: open the **Security** tab of this repository and click
**"Report a vulnerability"** (draft security advisory). Include the DSH
version, the plugin commit, and a minimal reproduction if you have one.