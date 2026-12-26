/**
 * Host half of the Windows 11 explorer bundle.
 *
 * All routes live under `/win11-explorer` on the composition's `webServer`.
 * Since DSH 0.3.0 the trust fence is a registration policy: routes default to
 * `auth: 'required'`, so the web server admits only authenticated browser
 * sessions (login cookie) before the handler runs, and `connection.requestRejection`
 * no longer exists — calling it would throw and kill the socket. The handler
 * therefore trusts the admitted request and normalizes paths itself.
 *
 * Paths are always normalized with `node:path.resolve`, so `\` and `/` both
 * work on Windows; a relative value resolves against the configured root
 * (shipped default: the DSH workspace folder when present, otherwise the
 * user's home directory) while absolute paths navigate the whole machine
 * the Host process can read.
 */

import { spawn } from 'node:child_process'
import { createReadStream, createWriteStream, existsSync } from 'node:fs'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { access, constants, cp, mkdir, readFile, readdir, rename, rm, stat, writeFile } from 'node:fs/promises'
import { homedir, tmpdir } from 'node:os'
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path'

/** Cordis function-plugin name. */
export const name = 'win11-explorer'

/** The route carrier; the web server's default `auth: 'required'` is the fence. */
export const inject = ['webServer']

/** Route prefix owned by this bundle. */
const API_BASE = '/win11-explorer'

/**
 * The shipped root default, used until the plugin row configures another
 * one: the DSH workspace folder (`Documents\deepseek-harness\default-workspace`
 * under the user's home directory) when it exists on this machine, otherwise
 * the home directory itself.
 */
function defaultRoot(): string {
  const workspace = join(homedir(), 'Documents', 'deepseek-harness', 'default-workspace')
  return existsSync(workspace) ? workspace : homedir()
}

/** Text reads (the editor) refuse files past this ceiling. */
const MAX_TEXT_BYTES = 2 * 1024 * 1024

/** Entries returned from one listing; the rest is reported as cut. */
const MAX_ENTRIES = 5000

/** Default wall-clock ceiling for one .bat/.cmd run, in milliseconds. */
const RUN_TIMEOUT_MS = 60_000

/** Hard ceiling for a .bat/.cmd run, whatever the client asks for. */
const RUN_TIMEOUT_MAX_MS = 600_000

/** Captured stdout/stderr bytes per run before truncation. */
const RUN_OUTPUT_LIMIT = 1024 * 1024

/** COM Office conversions refuse past this wall-clock ceiling. */
const OFFICE_TIMEOUT_MS = 180_000

/** Drive/tool metadata is cached this long before refreshing. */
const TOOLS_CACHE_MS = 5 * 60_000

/** Drives are cached separately (they change less often than nothing). */
const DRIVES_CACHE_MS = 60_000

/** Exact content types for the streaming routes. */
const MIME_TYPES: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.pdf': 'application/pdf',
  '.mp4': 'video/mp4',
  '.webm': 'video/webm',
  '.mov': 'video/quicktime',
  '.txt': 'text/plain; charset=utf-8',
  '.md': 'text/markdown; charset=utf-8',
  '.html': 'text/html; charset=utf-8',
  '.htm': 'text/html; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.bat': 'text/plain; charset=utf-8',
  '.cmd': 'text/plain; charset=utf-8',
}

/** Archive extensions this bundle knows how to extract. */
const ARCHIVE_EXTENSIONS = new Set(['.zip', '.rar', '.7z'])

/** Office extensions convertible through local COM. */
const OFFICE_EXTENSIONS = new Set(['.docx', '.xlsx', '.pptx'])

/** Directories the delete route refuses to touch, even recursively. */
const PROTECTED_PREFIXES = [
  'C:\\Windows',
  'C:\\Program Files',
  'C:\\Program Files (x86)',
  'C:\\ProgramData',
  'C:\\boot',
  'C:\\bootmgr',
  'C:\\Recovery',
  'C:\\System Volume Information',
  'C:\\$Recycle.Bin',
]

/** One directory entry as the wire sees it. */
interface Entry {
  name: string
  type: 'dir' | 'file'
  path: string
  size: number
  birthtime: string
  mtime: string
  ext: string
}

/** One Windows drive as the wire sees it. */
interface DriveInfo {
  path: string
  label: string
  size: number
  free: number
}

/** Tool locations discovered on this machine. */
interface Tools {
  rar: string | null
  sevenZip: string | null
  powershell: string
  office: { word: boolean; excel: boolean; powerpoint: boolean }
}

/** JSON response (no-store: the tree is live state). */
function sendJson(res: ServerResponse, status: number, payload: unknown): void {
  res.statusCode = status
  res.setHeader('content-type', 'application/json; charset=utf-8')
  res.setHeader('cache-control', 'no-store')
  res.end(JSON.stringify(payload))
}

/** 405 naming the one method the route accepts. */
function sendMethodNotAllowed(res: ServerResponse, allow: string): void {
  res.statusCode = 405
  res.setHeader('allow', allow)
  res.end()
}

/** Read a bounded request body as UTF-8 text; null past the ceiling. */
async function readBoundedBody(req: NodeJS.ReadableStream & { on(event: string, listener: () => void): unknown }): Promise<string | null> {
  const chunks: Buffer[] = []
  let size = 0
  for await (const chunk of req as AsyncIterable<Buffer>) {
    size += chunk.byteLength
    if (size > MAX_TEXT_BYTES) {
      (req as NodeJS.ReadableStream).resume()
      return null
    }
    chunks.push(chunk)
  }
  return Buffer.concat(chunks).toString('utf8')
}

/** Parse a JSON object body, returning either the body or a failure descriptor. */
async function readJsonObject(req: NodeJS.ReadableStream): Promise<{ body: Record<string, unknown> } | { failure: { status: number; code: string; message: string } }> {
  const essence = String((req as { headers?: Record<string, string | string[] | undefined> }).headers?.['content-type'] ?? '')
  const media = essence.split(';', 1)[0]?.trim().toLowerCase() ?? ''
  if (media !== 'application/json') {
    return { failure: { status: 415, code: 'unsupported-media-type', message: 'content-type must be application/json' } }
  }
  let text: string | null
  try {
    text = await readBoundedBody(req as NodeJS.ReadableStream & { on(event: string, listener: () => void): unknown })
  } catch {
    return { failure: { status: 400, code: 'bad-request', message: 'request body unreadable' } }
  }
  if (text === null) return { failure: { status: 413, code: 'payload-too-large', message: `request body exceeds ${MAX_TEXT_BYTES} bytes` } }
  try {
    const body: unknown = JSON.parse(text)
    if (typeof body !== 'object' || body === null || Array.isArray(body)) {
      return { failure: { status: 400, code: 'bad-request', message: 'request body must be a JSON object' } }
    }
    return { body: body as Record<string, unknown> }
  } catch {
    return { failure: { status: 400, code: 'bad-request', message: 'request body must be valid JSON' } }
  }
}

/** Map a filesystem rejection to a status, code, and readable message. */
function failureOf(error: unknown): { status: number; code: string; message: string } {
  const record = error as { code?: unknown; status?: unknown; message?: unknown }
  const code = typeof record?.code === 'string' ? record.code : 'unknown'
  const message = error instanceof Error ? error.message : String(error)
  if (typeof record?.status === 'number') return { status: record.status, code, message }
  if (code === 'ENOENT') return { status: 404, code: 'not-found', message }
  if (code === 'EACCES' || code === 'EPERM') return { status: 403, code: 'permission-denied', message }
  if (code === 'ENOTDIR') return { status: 400, code: 'not-a-directory', message }
  if (code === 'EISDIR') return { status: 400, code: 'is-a-directory', message }
  if (code === 'EEXIST') return { status: 409, code: 'already-exists', message }
  if (code === 'EXDEV') return { status: 400, code: 'cross-device', message }
  if (code === 'EBADPATH' || code === 'EBADCONTENT') return { status: 400, code: 'bad-request', message }
  if (code === 'EFBIG') return { status: 413, code: 'file-too-large', message }
  if (code === 'ENOTEXT') return { status: 415, code: 'not-text', message }
  if (code === 'ENOSPC') return { status: 507, code: 'insufficient-storage', message }
  return { status: 500, code, message }
}

/** An error the JSON envelope already describes. */
class HttpError extends Error {
  status: number
  code: string
  constructor(status: number, code: string, message: string) {
    super(message)
    this.status = status
    this.code = code
  }
}

/**
 * Resolve one wire path. Absolute paths are used as given (normalized with
 * `path.resolve` so `\` and `/` mix safely); relative values resolve against
 * the configured root. Empty means the root itself.
 */
function resolveWirePath(root: string, raw: unknown): string {
  const base = resolve(root)
  const value = typeof raw === 'string' ? raw.trim().replace(/\0/g, '') : ''
  if (value === '') return base
  if (isAbsolute(value) || /^[A-Za-z]:[\\/]/.test(value) || value.startsWith('\\\\')) return resolve(value)
  return resolve(base, value)
}

/** Parent directory, or null when the path is a filesystem root. */
function parentOf(target: string): string | null {
  const parent = dirname(target)
  return parent === target ? null : parent
}

/** True when the path is a drive root like `C:\` (delete refuses these). */
function isDriveRoot(target: string): boolean {
  return /^([A-Za-z]:\\+|\\\\[^\\]+\\[^\\]+\\?)$/.test(target)
}

/** The root the row configures, or the shipped default. */
function rootOf(config: unknown): string {
  const record = typeof config === 'object' && config !== null ? config as { root?: unknown } : {}
  const configured = record.root
  if (typeof configured === 'string' && configured.trim() !== '') return resolve(configured.trim())
  return defaultRoot()
}

/** One entry's metadata, never failing the whole listing for one unreadable child. */
async function entryOf(directory: string, childName: string): Promise<Entry | null> {
  const entryPath = resolve(directory, childName)
  let info
  try {
    info = await stat(entryPath)
  } catch {
    return null
  }
  const directoryEntry = info.isDirectory()
  const extension = directoryEntry ? '' : extname(childName).slice(1).toLowerCase()
  return {
    name: childName,
    type: directoryEntry ? 'dir' : 'file',
    path: entryPath,
    size: directoryEntry ? 0 : info.size,
    birthtime: info.birthtime.toISOString(),
    mtime: info.mtime.toISOString(),
    ext: extension,
  }
}

/** Folders first, then files, each by natural name order. */
function compareEntries(left: Entry, right: Entry): number {
  if (left.type !== right.type) return left.type === 'dir' ? -1 : 1
  return left.name.localeCompare(right.name, undefined, { numeric: true, sensitivity: 'base' })
}

/** The content type for one path, from the extension map or octet-stream. */
function mimeOf(target: string): string {
  return MIME_TYPES[extname(target).toLowerCase()] ?? 'application/octet-stream'
}

/** Parse one `Range: bytes=...` header; returns null when absent or unsatisfiable is unknown. */
function parseRange(header: string | undefined, size: number): { start: number; end: number } | 'invalid' | null {
  if (typeof header !== 'string' || !header.startsWith('bytes=')) return null
  const spec = header.slice(6).split(',')[0]?.trim() ?? ''
  const match = /^(\d*)-(\d*)$/.exec(spec)
  if (match === null || (match[1] === '' && match[2] === '')) return 'invalid'
  if (match[1] === '') {
    // Suffix range: the last N bytes.
    const length = Number(match[2])
    if (!Number.isFinite(length) || length <= 0) return 'invalid'
    const start = Math.max(0, size - length)
    return { start, end: size - 1 }
  }
  const start = Number(match[1])
  const end = match[2] === '' ? size - 1 : Math.min(Number(match[2]), size - 1)
  if (!Number.isFinite(start) || start < 0 || start >= size || end < start) return 'invalid'
  return { start, end }
}

/**
 * Stream one file with optional HTTP Range support (video seeking) and an
 * optional attachment disposition (downloads). Streams from disk; nothing
 * large is ever held in memory.
 */
function streamFile(
  req: IncomingMessage,
  res: ServerResponse,
  target: string,
  options: { disposition?: 'inline' | 'attachment'; filename?: string } = {},
): void {
  stat(target).then((info) => {
    if (info.isDirectory()) throw new HttpError(400, 'is-a-directory', `is a directory: ${target}`)
    const size = info.size
    res.setHeader('content-type', mimeOf(target))
    res.setHeader('accept-ranges', 'bytes')
    res.setHeader('cache-control', 'no-store')
    if (options.disposition === 'attachment') {
      const filename = options.filename ?? basename(target)
      res.setHeader('content-disposition', `attachment; filename="${filename.replace(/["\\\r\n]/g, '_')}"; filename*=UTF-8''${encodeURIComponent(filename)}`)
    }
    const range = parseRange(req.headers.range, size)
    let start = 0
    let end = size - 1
    if (range === 'invalid') {
      res.statusCode = 416
      res.setHeader('content-range', `bytes */${size}`)
      res.end()
      return
    }
    if (range !== null) {
      start = range.start
      end = range.end
      res.statusCode = 206
      res.setHeader('content-range', `bytes ${start}-${end}/${size}`)
    } else {
      res.statusCode = 200
    }
    res.setHeader('content-length', end - start + 1)
    const stream = createReadStream(target, { start, end })
    stream.on('error', () => { res.destroy() })
    res.on('close', () => { stream.destroy() })
    stream.pipe(res)
  }).catch((error) => {
    const failure = failureOf(error)
    if (res.headersSent) {
      res.destroy()
      return
    }
    sendJson(res, failure.status, { ok: false, code: failure.code, error: failure.message })
  })
}

/** Run one PowerShell command string; resolves with stdout, rejects with stderr. */
function runPowerShell(powershell: string, script: string[], timeoutMs: number, cwd?: string): Promise<string> {
  return new Promise((resolvePromise, rejectPromise) => {
    // Stop makes cmdlet failures terminating, so they exit non-zero with
    // stderr instead of silently exiting 0 after a non-terminating error.
    const command = "$ErrorActionPreference = 'Stop'; " + script.join(' ')
    const child = spawn(powershell, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', command], { windowsHide: true, cwd })
    let stdout = ''
    let stderr = ''
    const timer = setTimeout(() => { child.kill() }, timeoutMs)
    child.stdout.setEncoding('utf8')
    child.stderr.setEncoding('utf8')
    child.stdout.on('data', (chunk: string) => { stdout += chunk })
    child.stderr.on('data', (chunk: string) => { stderr += chunk })
    child.on('error', (error) => { clearTimeout(timer); rejectPromise(error) })
    child.on('close', (code) => {
      clearTimeout(timer)
      if (code === 0) resolvePromise(stdout)
      else rejectPromise(new Error(stderr.trim() === '' ? `powershell exited with code ${code}` : stderr.trim()))
    })
  })
}

/** The Windows filesystem drives, cached for a minute. */
async function detectDrives(powershell: string, cache: { at: number; value: DriveInfo[] }): Promise<DriveInfo[]> {
  if (Date.now() - cache.at < DRIVES_CACHE_MS) return cache.value
  try {
    const output = await runPowerShell(powershell, [
      "Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' | ForEach-Object { [pscustomobject]@{ path = $_.DeviceID; label = [string]$_.VolumeName; size = [int64]$_.Size; free = [int64]$_.FreeSpace } } | ConvertTo-Json -Compress",
    ], 20_000)
    const text = output.trim()
    if (text === '') {
      cache.value = []
    } else {
      const parsed: unknown = JSON.parse(text)
      const rows = Array.isArray(parsed) ? parsed : [parsed]
      cache.value = rows
        .map((row) => row as Record<string, unknown>)
        .filter((row) => typeof row.path === 'string')
        .map((row) => {
          // Win32_LogicalDisk reports `C:`; resolve() would resolve that to the
          // process's current folder on C:, so normalize to `C:\`.
          const raw = String(row.path)
          const path = /^[A-Za-z]:$/.test(raw) ? raw + '\\' : raw
          return {
            path,
            label: typeof row.label === 'string' ? row.label : '',
            size: typeof row.size === 'number' ? row.size : 0,
            free: typeof row.free === 'number' ? row.free : 0,
          }
        })
    }
  } catch {
    cache.value = cache.at === 0 ? [] : cache.value
  }
  cache.at = Date.now()
  return cache.value
}

/** Locate Rar.exe, 7z.exe, and the Office COM servers once, then cache. */
async function detectTools(powershell: string, cache: { at: number; value: Tools | null }): Promise<Tools> {
  if (cache.value !== null && Date.now() - cache.at < TOOLS_CACHE_MS) return cache.value
  const rarCandidates = ['C:\\Program Files\\WinRAR\\Rar.exe', 'C:\\Program Files (x86)\\WinRAR\\Rar.exe']
  let rar: string | null = null
  for (const candidate of rarCandidates) {
    try {
      await access(candidate, constants.F_OK)
      rar = candidate
      break
    } catch {
      // Keep looking.
    }
  }
  if (rar === null) {
    try {
      const output = await runPowerShell(powershell, ["(Get-Command Rar.exe -ErrorAction SilentlyContinue).Source"], 15_000)
      const found = output.trim()
      if (found !== '' && found !== 'Source') rar = found
    } catch {
      // WinRAR is simply not on PATH.
    }
  }
  let sevenZip: string | null = null
  for (const candidate of ['C:\\Program Files\\7-Zip\\7z.exe', 'C:\\Program Files (x86)\\7-Zip\\7z.exe']) {
    try {
      await access(candidate, constants.F_OK)
      sevenZip = candidate
      break
    } catch {
      // Keep looking.
    }
  }
  let office = { word: false, excel: false, powerpoint: false }
  try {
    const output = await runPowerShell(powershell, [
      "$w = $null -ne [type]::GetTypeFromProgID('Word.Application'); $x = $null -ne [type]::GetTypeFromProgID('Excel.Application'); $p = $null -ne [type]::GetTypeFromProgID('PowerPoint.Application'); Write-Output ($w.ToString() + ' ' + $x.ToString() + ' ' + $p.ToString())",
    ], 20_000)
    const parts = output.trim().split(/\s+/)
    office = { word: parts[0] === 'True', excel: parts[1] === 'True', powerpoint: parts[2] === 'True' }
  } catch {
    // COM probing is best-effort.
  }
  cache.value = { rar, sevenZip, powershell, office }
  cache.at = Date.now()
  return cache.value
}

/** The standard user folders on disk (English names are the real directories). */
function userFoldersOf(): Record<string, string> {
  const home = homedir()
  return {
    desktop: join(home, 'Desktop'),
    downloads: join(home, 'Downloads'),
    documents: join(home, 'Documents'),
    pictures: join(home, 'Pictures'),
  }
}

/** A unique archive path next to the first selected item. */
async function uniqueArchivePath(directory: string, baseName: string, extension: string): Promise<string> {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const candidate = join(directory, baseName + (attempt === 0 ? '' : ` (${attempt})`) + extension)
    try {
      await access(candidate, constants.F_OK)
    } catch {
      return candidate
    }
  }
  throw new HttpError(409, 'already-exists', 'could not find a free archive name')
}

/** The longest common directory of a set of paths (case-insensitive, Windows). */
function commonAncestorOf(paths: string[]): string {
  let parts: string[] | null = null
  for (const path of paths) {
    const split = path.split('\\')
    if (parts === null) {
      parts = split
      continue
    }
    let index = 0
    while (index < parts.length && index < split.length && parts[index].toLowerCase() === split[index].toLowerCase()) index += 1
    parts = parts.slice(0, index)
  }
  const joined = parts === null ? '' : parts.join('\\')
  return joined === '' ? dirname(paths[0] ?? process.cwd()) : joined
}

/**
 * Archiving layout for a selection of absolute paths: the folder the archive
 * tool runs from plus the bare names of the selected items, so a selected
 * folder keeps its own name inside the archive and loose files land at its
 * root — exactly what Windows Explorer does. When the selection spans drives
 * (no shared ancestor), it degrades to absolute names.
 */
function archiveLayout(targets: string[]): { cwd: string; items: string[] } {
  const parents = targets.map((target) => dirname(target))
  const items = targets.map((target) => basename(target))
  const cwd = commonAncestorOf(parents)
  const covered = parents.every((parent) => parent.toLowerCase().startsWith(cwd.toLowerCase() + '\\') || parent.toLowerCase() === cwd.toLowerCase())
  if (!covered) return { cwd: parents[0] ?? process.cwd(), items: targets }
  return { cwd, items }
}

/** Create one .rar archive with Rar.exe; `items` are relative to `cwd`. */
function rarCreate(rar: string, archive: string, cwd: string, items: string[]): Promise<void> {
  return new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(rar, ['a', '-idq', '-ed', archive, ...items], { cwd, windowsHide: true })
    let stderr = ''
    child.stderr.setEncoding('utf8')
    child.stderr.on('data', (chunk: string) => { stderr += chunk })
    child.on('error', rejectPromise)
    child.on('close', (code) => {
      if (code === 0) resolvePromise()
      else rejectPromise(new Error(stderr.trim() === '' ? `Rar.exe exited with code ${code}` : stderr.trim()))
    })
  })
}

/** Extract one archive with the best tool available for its format. */
async function extractArchive(tools: Tools, archive: string, dest: string): Promise<void> {
  const extension = extname(archive).toLowerCase()
  if (!ARCHIVE_EXTENSIONS.has(extension)) {
    throw new HttpError(415, 'unsupported-archive', `cannot extract ${extension || 'unknown'} archives`)
  }
  await mkdir(dest, { recursive: true })
  if (extension === '.zip') {
    // Recent Rar.exe builds open RAR containers only, and some PowerShell 5.1
    // installs cannot resolve the three-argument ExtractToDirectory overload
    // Expand-Archive needs. The ZipFile entry API below works everywhere and
    // refuses zip-slip entries (paths escaping the destination).
    const esc = (value: string) => value.replace(/'/g, "''")
    const destFull = resolve(dest)
    const script = [
      'Add-Type -AssemblyName System.IO.Compression.FileSystem',
      `$zip = [System.IO.Compression.ZipFile]::OpenRead('${esc(archive)}')`,
      'try {',
      '  foreach ($entry in $zip.Entries) {',
      `    $target = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine('${esc(destFull)}', $entry.FullName))`,
      `    if (-not ($target -ieq '${esc(destFull)}' -or $target.StartsWith('${esc(destFull)}\\', [System.StringComparison]::OrdinalIgnoreCase))) { throw 'zip-slip entry refused' }`,
      `    if ($entry.FullName.EndsWith('\\') -or $entry.FullName.EndsWith('/')) {`,
      '      New-Item -ItemType Directory -Force -Path $target | Out-Null',
      '    } else {',
      '      $parent = [System.IO.Path]::GetDirectoryName($target)',
      '      if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Force -Path $parent | Out-Null }',
      '      [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target, $true)',
      '    }',
      '  }',
      '} finally {',
      '  $zip.Dispose()',
      '}',
    ].join('\n')
    await runPowerShell(tools.powershell, [script], OFFICE_TIMEOUT_MS)
    return
  }
  if ((extension === '.7z') && tools.rar === null && tools.sevenZip !== null) {
    await runSpawn(tools.sevenZip, ['x', '-y', '-o' + dest, archive], OFFICE_TIMEOUT_MS)
    return
  }
  if (tools.rar === null) {
    throw new HttpError(501, 'no-extractor', 'WinRAR (Rar.exe) was not found and no 7-Zip fallback is available for this format')
  }
  const rar = tools.rar
  await new Promise<void>((resolvePromise, rejectPromise) => {
    const child = spawn(rar, ['x', '-idq', '-y', '-o+', archive, dest + '\\'], { windowsHide: true })
    let stderr = ''
    child.stderr.setEncoding('utf8')
    child.stderr.on('data', (chunk: string) => { stderr += chunk })
    child.on('error', rejectPromise)
    child.on('close', (code) => {
      if (code === 0) resolvePromise()
      else rejectPromise(new Error(stderr.trim() === '' ? `Rar.exe exited with code ${code}` : stderr.trim()))
    })
  })
}

/** Spawn an arbitrary helper (7-Zip) and wait for success. */
function runSpawn(program: string, args: string[], timeoutMs: number): Promise<void> {
  return new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(program, args, { windowsHide: true })
    let stderr = ''
    child.stderr.setEncoding('utf8')
    child.stderr.on('data', (chunk: string) => { stderr += chunk })
    const timer = setTimeout(() => { child.kill() }, timeoutMs)
    child.on('error', (error) => { clearTimeout(timer); rejectPromise(error) })
    child.on('close', (code) => {
      clearTimeout(timer)
      if (code === 0) resolvePromise()
      else rejectPromise(new Error(stderr.trim() === '' ? `${program} exited with code ${code}` : stderr.trim()))
    })
  })
}

/** Create a .zip in the temp directory from absolute paths; returns its path. */
async function createTempZip(tools: Tools, paths: string[]): Promise<string> {
  const target = join(tmpdir(), `dsh-win11-explorer-${Date.now()}-${Math.floor(Math.random() * 1e6)}.zip`)
  // Rar.exe on current builds refuses ZIP containers, so Compress-Archive —
  // present in every PowerShell 5+ — is the zip path on every machine.
  const layout = archiveLayout(paths)
  const list = layout.items.map((item) => `'${item.replace(/'/g, "''")}'`).join(',')
  await runPowerShell(tools.powershell, [
    `Compress-Archive -LiteralPath ${list} -DestinationPath '${target.replace(/'/g, "''")}' -Force`,
  ], OFFICE_TIMEOUT_MS, layout.cwd)
  return target
}

/** The Office-to-PDF conversion script, written once into the temp directory. */
const OFFICE_PS1 = [
  '$ErrorActionPreference = \'Stop\'',
  '$src = $args[0]',
  '$dst = $args[1]',
  '$ext = [System.IO.Path]::GetExtension($src).ToLowerInvariant()',
  '$app = $null',
  '$doc = $null',
  '$wb = $null',
  '$pres = $null',
  'function Release($value) {',
  '  if ($null -ne $value) {',
  '    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($value) } catch { }',
  '  }',
  '}',
  'try {',
  '  switch ($ext) {',
  '    \'.docx\' {',
  '      $app = New-Object -ComObject Word.Application',
  '      $app.Visible = $false',
  '      $app.DisplayAlerts = 0',
  '      $doc = $app.Documents.Open($src, $false, $true)',
  '      $doc.ExportAsFixedFormat($dst, 17)',
  '    }',
  '    \'.xlsx\' {',
  '      $app = New-Object -ComObject Excel.Application',
  '      $app.Visible = $false',
  '      $app.DisplayAlerts = $false',
  '      $wb = $app.Workbooks.Open($src, $false, $true)',
  '      $wb.ExportAsFixedFormat(0, $dst)',
  '    }',
  '    \'.pptx\' {',
  '      $app = New-Object -ComObject PowerPoint.Application',
  '      $pres = $app.Presentations.Open($src, $true, $false, $false)',
  '      $pres.SaveAs($dst, 32)',
  '    }',
  '    default { throw "unsupported office extension: $ext" }',
  '  }',
  // No catch block: $ErrorActionPreference = 'Stop' makes any failure
  // propagate through the finally cleanup and exit non-zero, so the Host
  // reports the PowerShell stderr instead of parsing hand-built JSON.
  '} finally {',
  '  if ($null -ne $doc) { try { $doc.Close($false) } catch { } }',
  '  if ($null -ne $wb) { try { $wb.Close($false) } catch { } }',
  '  if ($null -ne $pres) { try { $pres.Close() } catch { } }',
  '  Release $doc',
  '  Release $wb',
  '  Release $pres',
  '  if ($null -ne $app) { try { $app.Quit() } catch { } }',
  '  Release $app',
  '  [GC]::Collect()',
  '  [GC]::WaitForPendingFinalizers()',
  '}',
].join('\r\n')

/** Convert one Office document to a cached PDF under os.tmpdir(); returns the PDF path. */
async function officeToPdf(tools: Tools, source: string): Promise<string> {
  const extension = extname(source).toLowerCase()
  if (!OFFICE_EXTENSIONS.has(extension)) {
    throw new HttpError(415, 'not-office', `${extension || 'this file'} is not a .docx, .xlsx, or .pptx document`)
  }
  const info = await stat(source)
  const scriptPath = join(tmpdir(), 'dsh-win11-explorer-office.ps1')
  await writeFile(scriptPath, OFFICE_PS1, 'utf8')
  const pdfPath = join(tmpdir(), `dsh-win11-explorer-${info.mtimeMs.toString(36)}-${basename(source, extension)}.pdf`)
  try {
    await access(pdfPath, constants.F_OK)
    const pdfInfo = await stat(pdfPath)
    if (pdfInfo.mtimeMs >= info.mtimeMs) return pdfPath
  } catch {
    // Convert below.
  }
  await new Promise<void>((resolvePromise, rejectPromise) => {
    const child = spawn(tools.powershell, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', scriptPath, source, pdfPath], { windowsHide: true })
    let stderr = ''
    child.stderr.setEncoding('utf8')
    child.stderr.on('data', (chunk: string) => { stderr += chunk })
    const timer = setTimeout(() => { child.kill() }, OFFICE_TIMEOUT_MS)
    child.on('error', (error) => { clearTimeout(timer); rejectPromise(error) })
    child.on('close', (code) => {
      clearTimeout(timer)
      if (code === 0) resolvePromise()
      else rejectPromise(new Error(stderr.trim() === '' ? `Office conversion exited with code ${code}` : stderr.trim()))
    })
  })
  return pdfPath
}

/**
 * Register the explorer routes behind the connection trust fence.
 * @param ctx - Host context carrying the route carrier and the trust fence.
 * @param config - plugin row config; `root` overrides the default directory.
 */
export function apply(ctx: any, config: unknown): void {
  const root = rootOf(config)
  const powershell = 'powershell.exe'
  const driveCache = { at: 0, value: [] as DriveInfo[] }
  const toolCache: { at: number; value: Tools | null } = { at: 0, value: null }

  /**
   * One exact route: method check, then the handler's own outcome. The web
   * server's default `auth: 'required'` policy is the trust fence, so an
   * unauthenticated request never reaches here. A handler may send a binary
   * response itself and return undefined.
   */
  const route = (method: string, path: string, handle: (req: IncomingMessage, res: ServerResponse) => unknown) => {
    ctx.effect(() => (ctx.webServer as any).register({
      kind: 'exact',
      auth: 'required',
      path,
      handler: async (req: IncomingMessage, res: ServerResponse) => {
        if (req.method !== method) {
          sendMethodNotAllowed(res, method)
          return
        }
        try {
          const payload = await handle(req, res)
          if (payload !== undefined && !res.writableEnded && !res.headersSent) {
            sendJson(res, 200, { ok: true, ...(payload as object) })
          }
        } catch (error) {
          const failure = error instanceof HttpError
            ? { status: error.status, code: error.code, message: error.message }
            : failureOf(error)
          if (res.headersSent) {
            res.destroy()
            return
          }
          sendJson(res, failure.status, { ok: false, code: failure.code, error: failure.message })
        }
      },
    }), `win11-explorer: ${method} ${path}`)
  }

  /** Query helper: one required string parameter, or a 400. */
  const queryPath = (req: IncomingMessage, name: string): string => {
    const url = new URL(String(req.url), 'http://localhost')
    const value = url.searchParams.get(name)
    if (value === null || value.trim() === '') throw new HttpError(400, 'bad-request', `"${name}" query parameter is required`)
    return value
  }

  /** Body helper: one required string field, or a 400. */
  const bodyString = (body: Record<string, unknown>, name: string): string => {
    const value = body[name]
    if (typeof value !== 'string' || value.trim() === '') throw new HttpError(400, 'bad-request', `"${name}" must be a non-empty string`)
    return value
  }

  /** Body helper: a required array of non-empty strings, or a 400. */
  const bodyPaths = (body: Record<string, unknown>, name: string): string[] => {
    const value = body[name]
    if (!Array.isArray(value) || value.length === 0 || value.some((item) => typeof item !== 'string' || item.trim() === '')) {
      throw new HttpError(400, 'bad-request', `"${name}" must be a non-empty array of paths`)
    }
    return value as string[]
  }

  /** The configured root plus machine facts for the sidebar. */
  route('GET', `${API_BASE}/root`, async () => {
    const tools = await detectTools(powershell, toolCache)
    const drives = await detectDrives(powershell, driveCache)
    return { root, defaultRoot: defaultRoot(), userFolders: userFoldersOf(), drives, rar: tools.rar, powershell: tools.powershell, office: tools.office }
  })

  /** Folders and files of one directory, folders first, with full metadata. */
  route('GET', `${API_BASE}/list`, async (req) => {
    const target = resolveWirePath(root, queryPath(req, 'path'))
    const info = await stat(target)
    if (!info.isDirectory()) throw new HttpError(400, 'not-a-directory', `not a directory: ${target}`)
    const dirents = await readdir(target, { withFileTypes: true })
    const names = dirents.map((dirent) => dirent.name)
    const all = (await Promise.all(names.map((childName) => entryOf(target, childName)))).filter((entry): entry is Entry => entry !== null)
    all.sort(compareEntries)
    return {
      path: target,
      parent: parentOf(target),
      entries: all.slice(0, MAX_ENTRIES),
      truncated: all.length > MAX_ENTRIES,
    }
  })

  /** Full metadata of one entry (the properties panel). */
  route('GET', `${API_BASE}/stat`, async (req) => {
    const target = resolveWirePath(root, queryPath(req, 'path'))
    const entry = await entryOf(dirname(target), basename(target))
    if (entry === null) throw new HttpError(404, 'not-found', `no such file or directory: ${target}`)
    return { ...entry }
  })

  /** One UTF-8 text file, refusing binary and oversized files instead of cutting them. */
  route('GET', `${API_BASE}/read`, async (req) => {
    const target = resolveWirePath(root, queryPath(req, 'path'))
    const info = await stat(target)
    if (info.isDirectory()) throw new HttpError(400, 'is-a-directory', `is a directory: ${target}`)
    if (info.size > MAX_TEXT_BYTES) throw new HttpError(413, 'file-too-large', `file is ${info.size} bytes; the editor reads at most ${MAX_TEXT_BYTES}`)
    const buffer = await readFile(target)
    if (buffer.includes(0)) throw new HttpError(415, 'not-text', `file is not UTF-8 text: ${target}`)
    return { path: target, content: buffer.toString('utf8'), size: info.size, mtime: info.mtime.toISOString() }
  })

  /** Overwrite one file, or create it (and its parent directories) when absent. */
  route('POST', `${API_BASE}/write`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const { path: rawPath, content, createOnly } = parsed.body
    if (typeof rawPath !== 'string' || rawPath.trim() === '') throw new HttpError(400, 'bad-request', '"path" must be a non-empty string')
    if (typeof content !== 'string') throw new HttpError(400, 'bad-request', '"content" must be a string')
    const target = resolveWirePath(root, rawPath)
    const existing = await stat(target).catch(() => undefined)
    if (existing?.isDirectory() === true) throw new HttpError(400, 'is-a-directory', `is a directory: ${target}`)
    await mkdir(dirname(target), { recursive: true })
    if (createOnly === true) {
      // Exclusive create: a stale browser listing can never truncate an existing file.
      await writeFile(target, content, { encoding: 'utf8', flag: 'wx' })
    } else {
      await writeFile(target, content, 'utf8')
    }
    const info = await stat(target)
    return { path: target, size: info.size, mtime: info.mtime.toISOString() }
  })

  /** Create one directory, including missing parents. */
  route('POST', `${API_BASE}/mkdir`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const target = resolveWirePath(root, bodyString(parsed.body, 'path'))
    await mkdir(target, { recursive: true })
    return { path: target }
  })

  /** Upload one file: raw body bytes, target folder and file name in the query. */
  route('POST', `${API_BASE}/upload`, async (req, res) => {
    const url = new URL(String(req.url), 'http://localhost')
    const dir = resolveWirePath(root, url.searchParams.get('dir') ?? '')
    const rawName = url.searchParams.get('name') ?? ''
    const nameOnly = basename(rawName.replace(/[/\\]/g, '_')).trim()
    if (nameOnly === '' || nameOnly === '.' || nameOnly === '..' || /[*?"<>|]/.test(nameOnly)) {
      throw new HttpError(400, 'bad-request', '"name" must be a plain file name')
    }
    const dirInfo = await stat(dir).catch(() => undefined)
    if (dirInfo === undefined || !dirInfo.isDirectory()) throw new HttpError(404, 'not-found', `folder not found: ${dir}`)
    const target = join(dir, nameOnly)
    await new Promise<void>((resolvePromise, rejectPromise) => {
      const stream = createWriteStream(target)
      let settled = false
      const done = (error?: unknown) => {
        if (settled) return
        settled = true
        if (error instanceof Error) rejectPromise(error)
        else resolvePromise()
      }
      stream.on('error', (error) => done(error))
      stream.on('finish', () => done())
      // The write stream's own close fires after finish (success) or after a
      // destroy (client abort); only an unfinished close is a failure.
      stream.on('close', () => {
        if (!stream.writableFinished) done(new Error('upload aborted before completion'))
      })
      req.on('error', (error) => { stream.destroy(); done(error) })
      req.pipe(stream)
    })
    const info = await stat(target)
    return { path: target, size: info.size }
  })

  /** Download one file as an attachment stream (Range-aware). */
  route('GET', `${API_BASE}/download`, (req, res) => {
    const target = resolveWirePath(root, queryPath(req, 'path'))
    streamFile(req, res, target, { disposition: 'attachment' })
  })

  /** Stream one file inline with its exact content type and Range support. */
  route('GET', `${API_BASE}/preview`, (req, res) => {
    const target = resolveWirePath(root, queryPath(req, 'path'))
    streamFile(req, res, target, { disposition: 'inline' })
  })

  /** Move (cut) or rename: fs.rename, falling back to copy+delete across volumes. */
  route('POST', `${API_BASE}/move`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const from = resolveWirePath(root, bodyString(parsed.body, 'from'))
    const to = resolveWirePath(root, bodyString(parsed.body, 'to'))
    await stat(from)
    try {
      await rename(from, to)
    } catch (error) {
      const code = (error as { code?: string }).code
      if (code !== 'EXDEV' && code !== 'EPERM' && code !== 'EACCES') throw error
      await cp(from, to, { recursive: true })
      await rm(from, { recursive: true, force: true, maxRetries: 3 })
    }
    return { to }
  })

  /** Copy one file or folder (recursive) to a new location. */
  route('POST', `${API_BASE}/copy`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const from = resolveWirePath(root, bodyString(parsed.body, 'from'))
    const to = resolveWirePath(root, bodyString(parsed.body, 'to'))
    await stat(from)
    await cp(from, to, { recursive: true })
    return { to }
  })

  /** Delete one entry recursively, refusing drive roots and system directories. */
  route('POST', `${API_BASE}/delete`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const target = resolveWirePath(root, bodyString(parsed.body, 'path'))
    if (isDriveRoot(target)) throw new HttpError(403, 'protected-path', `refusing to delete a drive root: ${target}`)
    const normalized = target.toLowerCase().replace(/[\\/]+$/, '')
    for (const prefix of PROTECTED_PREFIXES) {
      const lowered = prefix.toLowerCase()
      if (normalized === lowered || normalized.startsWith(lowered + '\\')) {
        throw new HttpError(403, 'protected-path', `refusing to delete protected system location: ${target}`)
      }
    }
    if (resolve(root).toLowerCase() === normalized) throw new HttpError(403, 'protected-path', 'refusing to delete the configured workspace root')
    const info = await stat(target)
    if (info.isDirectory() && (normalized === 'c:\\users' || normalized === 'c:\\program files' || normalized === 'c:\\program files (x86)')) {
      throw new HttpError(403, 'protected-path', `refusing to delete: ${target}`)
    }
    await rm(target, { recursive: true, force: true, maxRetries: 3 })
    return { path: target }
  })

  /** Run one .bat/.cmd script through cmd.exe and return its output. */
  route('POST', `${API_BASE}/run`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const target = resolveWirePath(root, bodyString(parsed.body, 'path'))
    const extension = extname(target).toLowerCase()
    if (extension !== '.bat' && extension !== '.cmd') {
      throw new HttpError(415, 'not-script', 'only .bat and .cmd scripts can be executed')
    }
    const info = await stat(target)
    if (info.isDirectory()) throw new HttpError(400, 'is-a-directory', `is a directory: ${target}`)
    const requested = typeof parsed.body.timeoutMs === 'number' && Number.isFinite(parsed.body.timeoutMs) ? parsed.body.timeoutMs : RUN_TIMEOUT_MS
    const timeoutMs = Math.min(Math.max(requested, 1_000), RUN_TIMEOUT_MAX_MS)
    const result = await new Promise<{ exitCode: number | null; stdout: string; stderr: string; timedOut: boolean }>((resolvePromise) => {
      // The spec's shape: cmd.exe /c <script>, running inside the script's folder.
      // windowsVerbatimArguments keeps the command line exactly `cmd.exe /s /c "path"`,
      // so node's own quoting cannot double-quote the path the way it did with
      // plain ['/c', `"${target}"`]; /s then makes cmd strip the outer quotes.
      const child = spawn('cmd.exe', ['/s', '/c', `"${target}"`], { cwd: dirname(target), windowsHide: true, windowsVerbatimArguments: true })
      let stdout = ''
      let stderr = ''
      let timedOut = false
      const timer = setTimeout(() => { timedOut = true; child.kill() }, timeoutMs)
      child.stdout.setEncoding('utf8')
      child.stderr.setEncoding('utf8')
      child.stdout.on('data', (chunk: string) => { if (stdout.length < RUN_OUTPUT_LIMIT) stdout += chunk })
      child.stderr.on('data', (chunk: string) => { if (stderr.length < RUN_OUTPUT_LIMIT) stderr += chunk })
      child.on('error', (error) => {
        clearTimeout(timer)
        resolvePromise({ exitCode: null, stdout, stderr: stderr === '' ? String(error.message) : stderr, timedOut })
      })
      child.on('close', (code) => {
        clearTimeout(timer)
        resolvePromise({ exitCode: code, stdout, stderr, timedOut })
      })
    })
    return result
  })

  /** Compress the selection into a .rar or .zip next to the first item. */
  route('POST', `${API_BASE}/archive`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const rawPaths = bodyPaths(parsed.body, 'paths')
    const format = parsed.body.format === 'rar' ? 'rar' : 'zip'
    const targets = rawPaths.map((raw) => resolveWirePath(root, raw))
    for (const target of targets) await stat(target)
    const tools = await detectTools(powershell, toolCache)
    const first = targets[0]
    const directory = dirname(first)
    const baseName = targets.length === 1 ? basename(first, extname(first)) : `Archivo ${new Date().toISOString().slice(0, 10)}`
    const archive = await uniqueArchivePath(directory, baseName, '.' + format)
    const layout = archiveLayout(targets)
    if (format === 'rar') {
      if (tools.rar === null) throw new HttpError(501, 'no-rar', 'WinRAR (Rar.exe) was not found on this machine')
      await rarCreate(tools.rar, archive, layout.cwd, layout.items)
    } else {
      // Current Rar.exe builds refuse ZIP containers, so PowerShell's
      // Compress-Archive creates every .zip this plugin produces.
      const list = layout.items.map((item) => `'${item.replace(/'/g, "''")}'`).join(',')
      await runPowerShell(powershell, [
        `Compress-Archive -LiteralPath ${list} -DestinationPath '${archive.replace(/'/g, "''")}' -Force`,
      ], OFFICE_TIMEOUT_MS, layout.cwd)
    }
    return { archive }
  })

  /** Extract one archive; by default into a folder named after the archive. */
  route('POST', `${API_BASE}/extract`, async (req) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const archive = resolveWirePath(root, bodyString(parsed.body, 'archive'))
    const archiveInfo = await stat(archive)
    if (archiveInfo.isDirectory()) throw new HttpError(400, 'is-a-directory', `is a directory: ${archive}`)
    const extension = extname(archive).toLowerCase()
    if (!ARCHIVE_EXTENSIONS.has(extension)) throw new HttpError(415, 'unsupported-archive', `${extension || 'unknown'} archives cannot be extracted here`)
    let dest: string
    if (typeof parsed.body.dest === 'string' && parsed.body.dest.trim() !== '') {
      dest = resolveWirePath(root, parsed.body.dest)
    } else {
      dest = join(dirname(archive), basename(archive, extname(archive)))
    }
    const tools = await detectTools(powershell, toolCache)
    await extractArchive(tools, archive, dest)
    return { dest }
  })

  /** Package the selection into a fresh .zip in the temp directory and stream it. */
  route('POST', `${API_BASE}/download-zip`, async (req, res) => {
    const parsed = await readJsonObject(req)
    if ('failure' in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message)
    const targets = bodyPaths(parsed.body, 'paths').map((raw) => resolveWirePath(root, raw))
    for (const target of targets) await stat(target)
    const tools = await detectTools(powershell, toolCache)
    const zipPath = await createTempZip(tools, targets)
    const filename = `dsh-descarga-${new Date().toISOString().replace(/[:.]/g, '-')}.zip`
    res.setHeader('content-type', 'application/zip')
    res.setHeader('content-disposition', `attachment; filename="${filename}"; filename*=UTF-8''${encodeURIComponent(filename)}`)
    res.setHeader('cache-control', 'no-store')
    const size = (await stat(zipPath)).size
    res.statusCode = 200
    res.setHeader('content-length', size)
    const stream = createReadStream(zipPath)
    stream.on('error', () => { res.destroy() })
    res.on('close', () => {
      stream.destroy()
      // The temp zip is served; remove it once the response settles.
      rm(zipPath, { force: true }).catch(() => undefined)
    })
    stream.pipe(res)
  })

  /** Convert one Office document to PDF on demand and stream it (cached by mtime). */
  route('GET', `${API_BASE}/office-pdf`, (req, res) => {
    const target = resolveWirePath(root, queryPath(req, 'path'))
    detectTools(powershell, toolCache).then(async (tools) => {
      const pdfPath = await officeToPdf(tools, target)
      res.setHeader('content-type', 'application/pdf')
      res.setHeader('accept-ranges', 'bytes')
      res.setHeader('cache-control', 'no-store')
      const info = await stat(pdfPath)
      const range = parseRange(req.headers.range, info.size)
      let start = 0
      let end = info.size - 1
      if (range === 'invalid') {
        res.statusCode = 416
        res.setHeader('content-range', `bytes */${info.size}`)
        res.end()
        return
      }
      if (range !== null) {
        start = range.start
        end = range.end
        res.statusCode = 206
        res.setHeader('content-range', `bytes ${start}-${end}/${info.size}`)
      }
      res.setHeader('content-length', end - start + 1)
      const stream = createReadStream(pdfPath, { start, end })
      stream.on('error', () => { res.destroy() })
      res.on('close', () => { stream.destroy() })
      stream.pipe(res)
    }).catch((error) => {
      const failure = error instanceof HttpError
        ? { status: error.status, code: error.code, message: error.message }
        : failureOf(error)
      if (res.headersSent) {
        res.destroy()
        return
      }
      sendJson(res, failure.status, { ok: false, code: failure.code, error: failure.message })
    })
  })
}
