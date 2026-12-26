// src/host.ts
import { spawn } from "node:child_process";
import { createReadStream, createWriteStream, existsSync } from "node:fs";
import { access, constants, cp, mkdir, readFile, readdir, rename, rm, stat, writeFile } from "node:fs/promises";
import { homedir, tmpdir } from "node:os";
import { basename, dirname, extname, isAbsolute, join, resolve } from "node:path";
var name = "win11-explorer";
var inject = ["webServer"];
var API_BASE = "/win11-explorer";
function defaultRoot() {
  const workspace = join(homedir(), "Documents", "deepseek-harness", "default-workspace");
  return existsSync(workspace) ? workspace : homedir();
}
var MAX_TEXT_BYTES = 2 * 1024 * 1024;
var MAX_ENTRIES = 5e3;
var RUN_TIMEOUT_MS = 6e4;
var RUN_TIMEOUT_MAX_MS = 6e5;
var RUN_OUTPUT_LIMIT = 1024 * 1024;
var OFFICE_TIMEOUT_MS = 18e4;
var TOOLS_CACHE_MS = 5 * 6e4;
var DRIVES_CACHE_MS = 6e4;
var MIME_TYPES = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".webp": "image/webp",
  ".gif": "image/gif",
  ".svg": "image/svg+xml",
  ".pdf": "application/pdf",
  ".mp4": "video/mp4",
  ".webm": "video/webm",
  ".mov": "video/quicktime",
  ".txt": "text/plain; charset=utf-8",
  ".md": "text/markdown; charset=utf-8",
  ".html": "text/html; charset=utf-8",
  ".htm": "text/html; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".bat": "text/plain; charset=utf-8",
  ".cmd": "text/plain; charset=utf-8"
};
var ARCHIVE_EXTENSIONS = /* @__PURE__ */ new Set([".zip", ".rar", ".7z"]);
var OFFICE_EXTENSIONS = /* @__PURE__ */ new Set([".docx", ".xlsx", ".pptx"]);
var PROTECTED_PREFIXES = [
  "C:\\Windows",
  "C:\\Program Files",
  "C:\\Program Files (x86)",
  "C:\\ProgramData",
  "C:\\boot",
  "C:\\bootmgr",
  "C:\\Recovery",
  "C:\\System Volume Information",
  "C:\\$Recycle.Bin"
];
function sendJson(res, status, payload) {
  res.statusCode = status;
  res.setHeader("content-type", "application/json; charset=utf-8");
  res.setHeader("cache-control", "no-store");
  res.end(JSON.stringify(payload));
}
function sendMethodNotAllowed(res, allow) {
  res.statusCode = 405;
  res.setHeader("allow", allow);
  res.end();
}
async function readBoundedBody(req) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.byteLength;
    if (size > MAX_TEXT_BYTES) {
      req.resume();
      return null;
    }
    chunks.push(chunk);
  }
  return Buffer.concat(chunks).toString("utf8");
}
async function readJsonObject(req) {
  const essence = String(req.headers?.["content-type"] ?? "");
  const media = essence.split(";", 1)[0]?.trim().toLowerCase() ?? "";
  if (media !== "application/json") {
    return { failure: { status: 415, code: "unsupported-media-type", message: "content-type must be application/json" } };
  }
  let text;
  try {
    text = await readBoundedBody(req);
  } catch {
    return { failure: { status: 400, code: "bad-request", message: "request body unreadable" } };
  }
  if (text === null) return { failure: { status: 413, code: "payload-too-large", message: `request body exceeds ${MAX_TEXT_BYTES} bytes` } };
  try {
    const body = JSON.parse(text);
    if (typeof body !== "object" || body === null || Array.isArray(body)) {
      return { failure: { status: 400, code: "bad-request", message: "request body must be a JSON object" } };
    }
    return { body };
  } catch {
    return { failure: { status: 400, code: "bad-request", message: "request body must be valid JSON" } };
  }
}
function failureOf(error) {
  const record = error;
  const code = typeof record?.code === "string" ? record.code : "unknown";
  const message = error instanceof Error ? error.message : String(error);
  if (typeof record?.status === "number") return { status: record.status, code, message };
  if (code === "ENOENT") return { status: 404, code: "not-found", message };
  if (code === "EACCES" || code === "EPERM") return { status: 403, code: "permission-denied", message };
  if (code === "ENOTDIR") return { status: 400, code: "not-a-directory", message };
  if (code === "EISDIR") return { status: 400, code: "is-a-directory", message };
  if (code === "EEXIST") return { status: 409, code: "already-exists", message };
  if (code === "EXDEV") return { status: 400, code: "cross-device", message };
  if (code === "EBADPATH" || code === "EBADCONTENT") return { status: 400, code: "bad-request", message };
  if (code === "EFBIG") return { status: 413, code: "file-too-large", message };
  if (code === "ENOTEXT") return { status: 415, code: "not-text", message };
  if (code === "ENOSPC") return { status: 507, code: "insufficient-storage", message };
  return { status: 500, code, message };
}
var HttpError = class extends Error {
  status;
  code;
  constructor(status, code, message) {
    super(message);
    this.status = status;
    this.code = code;
  }
};
function resolveWirePath(root, raw) {
  const base = resolve(root);
  const value = typeof raw === "string" ? raw.trim().replace(/\0/g, "") : "";
  if (value === "") return base;
  if (isAbsolute(value) || /^[A-Za-z]:[\\/]/.test(value) || value.startsWith("\\\\")) return resolve(value);
  return resolve(base, value);
}
function parentOf(target) {
  const parent = dirname(target);
  return parent === target ? null : parent;
}
function isDriveRoot(target) {
  return /^([A-Za-z]:\\+|\\\\[^\\]+\\[^\\]+\\?)$/.test(target);
}
function rootOf(config) {
  const record = typeof config === "object" && config !== null ? config : {};
  const configured = record.root;
  if (typeof configured === "string" && configured.trim() !== "") return resolve(configured.trim());
  return defaultRoot();
}
async function entryOf(directory, childName) {
  const entryPath = resolve(directory, childName);
  let info;
  try {
    info = await stat(entryPath);
  } catch {
    return null;
  }
  const directoryEntry = info.isDirectory();
  const extension = directoryEntry ? "" : extname(childName).slice(1).toLowerCase();
  return {
    name: childName,
    type: directoryEntry ? "dir" : "file",
    path: entryPath,
    size: directoryEntry ? 0 : info.size,
    birthtime: info.birthtime.toISOString(),
    mtime: info.mtime.toISOString(),
    ext: extension
  };
}
function compareEntries(left, right) {
  if (left.type !== right.type) return left.type === "dir" ? -1 : 1;
  return left.name.localeCompare(right.name, void 0, { numeric: true, sensitivity: "base" });
}
function mimeOf(target) {
  return MIME_TYPES[extname(target).toLowerCase()] ?? "application/octet-stream";
}
function parseRange(header, size) {
  if (typeof header !== "string" || !header.startsWith("bytes=")) return null;
  const spec = header.slice(6).split(",")[0]?.trim() ?? "";
  const match = /^(\d*)-(\d*)$/.exec(spec);
  if (match === null || match[1] === "" && match[2] === "") return "invalid";
  if (match[1] === "") {
    const length = Number(match[2]);
    if (!Number.isFinite(length) || length <= 0) return "invalid";
    const start2 = Math.max(0, size - length);
    return { start: start2, end: size - 1 };
  }
  const start = Number(match[1]);
  const end = match[2] === "" ? size - 1 : Math.min(Number(match[2]), size - 1);
  if (!Number.isFinite(start) || start < 0 || start >= size || end < start) return "invalid";
  return { start, end };
}
function streamFile(req, res, target, options = {}) {
  stat(target).then((info) => {
    if (info.isDirectory()) throw new HttpError(400, "is-a-directory", `is a directory: ${target}`);
    const size = info.size;
    res.setHeader("content-type", mimeOf(target));
    res.setHeader("accept-ranges", "bytes");
    res.setHeader("cache-control", "no-store");
    if (options.disposition === "attachment") {
      const filename = options.filename ?? basename(target);
      res.setHeader("content-disposition", `attachment; filename="${filename.replace(/["\\\r\n]/g, "_")}"; filename*=UTF-8''${encodeURIComponent(filename)}`);
    }
    const range = parseRange(req.headers.range, size);
    let start = 0;
    let end = size - 1;
    if (range === "invalid") {
      res.statusCode = 416;
      res.setHeader("content-range", `bytes */${size}`);
      res.end();
      return;
    }
    if (range !== null) {
      start = range.start;
      end = range.end;
      res.statusCode = 206;
      res.setHeader("content-range", `bytes ${start}-${end}/${size}`);
    } else {
      res.statusCode = 200;
    }
    res.setHeader("content-length", end - start + 1);
    const stream = createReadStream(target, { start, end });
    stream.on("error", () => {
      res.destroy();
    });
    res.on("close", () => {
      stream.destroy();
    });
    stream.pipe(res);
  }).catch((error) => {
    const failure = failureOf(error);
    if (res.headersSent) {
      res.destroy();
      return;
    }
    sendJson(res, failure.status, { ok: false, code: failure.code, error: failure.message });
  });
}
function runPowerShell(powershell, script, timeoutMs, cwd) {
  return new Promise((resolvePromise, rejectPromise) => {
    const command = "$ErrorActionPreference = 'Stop'; " + script.join(" ");
    const child = spawn(powershell, ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", command], { windowsHide: true, cwd });
    let stdout = "";
    let stderr = "";
    const timer = setTimeout(() => {
      child.kill();
    }, timeoutMs);
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => {
      stdout += chunk;
    });
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    child.on("error", (error) => {
      clearTimeout(timer);
      rejectPromise(error);
    });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (code === 0) resolvePromise(stdout);
      else rejectPromise(new Error(stderr.trim() === "" ? `powershell exited with code ${code}` : stderr.trim()));
    });
  });
}
async function detectDrives(powershell, cache) {
  if (Date.now() - cache.at < DRIVES_CACHE_MS) return cache.value;
  try {
    const output = await runPowerShell(powershell, [
      "Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' | ForEach-Object { [pscustomobject]@{ path = $_.DeviceID; label = [string]$_.VolumeName; size = [int64]$_.Size; free = [int64]$_.FreeSpace } } | ConvertTo-Json -Compress"
    ], 2e4);
    const text = output.trim();
    if (text === "") {
      cache.value = [];
    } else {
      const parsed = JSON.parse(text);
      const rows = Array.isArray(parsed) ? parsed : [parsed];
      cache.value = rows.map((row) => row).filter((row) => typeof row.path === "string").map((row) => {
        const raw = String(row.path);
        const path = /^[A-Za-z]:$/.test(raw) ? raw + "\\" : raw;
        return {
          path,
          label: typeof row.label === "string" ? row.label : "",
          size: typeof row.size === "number" ? row.size : 0,
          free: typeof row.free === "number" ? row.free : 0
        };
      });
    }
  } catch {
    cache.value = cache.at === 0 ? [] : cache.value;
  }
  cache.at = Date.now();
  return cache.value;
}
async function detectTools(powershell, cache) {
  if (cache.value !== null && Date.now() - cache.at < TOOLS_CACHE_MS) return cache.value;
  const rarCandidates = ["C:\\Program Files\\WinRAR\\Rar.exe", "C:\\Program Files (x86)\\WinRAR\\Rar.exe"];
  let rar = null;
  for (const candidate of rarCandidates) {
    try {
      await access(candidate, constants.F_OK);
      rar = candidate;
      break;
    } catch {
    }
  }
  if (rar === null) {
    try {
      const output = await runPowerShell(powershell, ["(Get-Command Rar.exe -ErrorAction SilentlyContinue).Source"], 15e3);
      const found = output.trim();
      if (found !== "" && found !== "Source") rar = found;
    } catch {
    }
  }
  let sevenZip = null;
  for (const candidate of ["C:\\Program Files\\7-Zip\\7z.exe", "C:\\Program Files (x86)\\7-Zip\\7z.exe"]) {
    try {
      await access(candidate, constants.F_OK);
      sevenZip = candidate;
      break;
    } catch {
    }
  }
  let office = { word: false, excel: false, powerpoint: false };
  try {
    const output = await runPowerShell(powershell, [
      "$w = $null -ne [type]::GetTypeFromProgID('Word.Application'); $x = $null -ne [type]::GetTypeFromProgID('Excel.Application'); $p = $null -ne [type]::GetTypeFromProgID('PowerPoint.Application'); Write-Output ($w.ToString() + ' ' + $x.ToString() + ' ' + $p.ToString())"
    ], 2e4);
    const parts = output.trim().split(/\s+/);
    office = { word: parts[0] === "True", excel: parts[1] === "True", powerpoint: parts[2] === "True" };
  } catch {
  }
  cache.value = { rar, sevenZip, powershell, office };
  cache.at = Date.now();
  return cache.value;
}
function userFoldersOf() {
  const home = homedir();
  return {
    desktop: join(home, "Desktop"),
    downloads: join(home, "Downloads"),
    documents: join(home, "Documents"),
    pictures: join(home, "Pictures")
  };
}
async function uniqueArchivePath(directory, baseName, extension) {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const candidate = join(directory, baseName + (attempt === 0 ? "" : ` (${attempt})`) + extension);
    try {
      await access(candidate, constants.F_OK);
    } catch {
      return candidate;
    }
  }
  throw new HttpError(409, "already-exists", "could not find a free archive name");
}
function commonAncestorOf(paths) {
  let parts = null;
  for (const path of paths) {
    const split = path.split("\\");
    if (parts === null) {
      parts = split;
      continue;
    }
    let index = 0;
    while (index < parts.length && index < split.length && parts[index].toLowerCase() === split[index].toLowerCase()) index += 1;
    parts = parts.slice(0, index);
  }
  const joined = parts === null ? "" : parts.join("\\");
  return joined === "" ? dirname(paths[0] ?? process.cwd()) : joined;
}
function archiveLayout(targets) {
  const parents = targets.map((target) => dirname(target));
  const items = targets.map((target) => basename(target));
  const cwd = commonAncestorOf(parents);
  const covered = parents.every((parent) => parent.toLowerCase().startsWith(cwd.toLowerCase() + "\\") || parent.toLowerCase() === cwd.toLowerCase());
  if (!covered) return { cwd: parents[0] ?? process.cwd(), items: targets };
  return { cwd, items };
}
function rarCreate(rar, archive, cwd, items) {
  return new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(rar, ["a", "-idq", "-ed", archive, ...items], { cwd, windowsHide: true });
    let stderr = "";
    child.stderr.setEncoding("utf8");
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    child.on("error", rejectPromise);
    child.on("close", (code) => {
      if (code === 0) resolvePromise();
      else rejectPromise(new Error(stderr.trim() === "" ? `Rar.exe exited with code ${code}` : stderr.trim()));
    });
  });
}
async function extractArchive(tools, archive, dest) {
  const extension = extname(archive).toLowerCase();
  if (!ARCHIVE_EXTENSIONS.has(extension)) {
    throw new HttpError(415, "unsupported-archive", `cannot extract ${extension || "unknown"} archives`);
  }
  await mkdir(dest, { recursive: true });
  if (extension === ".zip") {
    const esc = (value) => value.replace(/'/g, "''");
    const destFull = resolve(dest);
    const script = [
      "Add-Type -AssemblyName System.IO.Compression.FileSystem",
      `$zip = [System.IO.Compression.ZipFile]::OpenRead('${esc(archive)}')`,
      "try {",
      "  foreach ($entry in $zip.Entries) {",
      `    $target = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine('${esc(destFull)}', $entry.FullName))`,
      `    if (-not ($target -ieq '${esc(destFull)}' -or $target.StartsWith('${esc(destFull)}\\', [System.StringComparison]::OrdinalIgnoreCase))) { throw 'zip-slip entry refused' }`,
      `    if ($entry.FullName.EndsWith('\\') -or $entry.FullName.EndsWith('/')) {`,
      "      New-Item -ItemType Directory -Force -Path $target | Out-Null",
      "    } else {",
      "      $parent = [System.IO.Path]::GetDirectoryName($target)",
      "      if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Force -Path $parent | Out-Null }",
      "      [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target, $true)",
      "    }",
      "  }",
      "} finally {",
      "  $zip.Dispose()",
      "}"
    ].join("\n");
    await runPowerShell(tools.powershell, [script], OFFICE_TIMEOUT_MS);
    return;
  }
  if (extension === ".7z" && tools.rar === null && tools.sevenZip !== null) {
    await runSpawn(tools.sevenZip, ["x", "-y", "-o" + dest, archive], OFFICE_TIMEOUT_MS);
    return;
  }
  if (tools.rar === null) {
    throw new HttpError(501, "no-extractor", "WinRAR (Rar.exe) was not found and no 7-Zip fallback is available for this format");
  }
  const rar = tools.rar;
  await new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(rar, ["x", "-idq", "-y", "-o+", archive, dest + "\\"], { windowsHide: true });
    let stderr = "";
    child.stderr.setEncoding("utf8");
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    child.on("error", rejectPromise);
    child.on("close", (code) => {
      if (code === 0) resolvePromise();
      else rejectPromise(new Error(stderr.trim() === "" ? `Rar.exe exited with code ${code}` : stderr.trim()));
    });
  });
}
function runSpawn(program, args, timeoutMs) {
  return new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(program, args, { windowsHide: true });
    let stderr = "";
    child.stderr.setEncoding("utf8");
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    const timer = setTimeout(() => {
      child.kill();
    }, timeoutMs);
    child.on("error", (error) => {
      clearTimeout(timer);
      rejectPromise(error);
    });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (code === 0) resolvePromise();
      else rejectPromise(new Error(stderr.trim() === "" ? `${program} exited with code ${code}` : stderr.trim()));
    });
  });
}
async function createTempZip(tools, paths) {
  const target = join(tmpdir(), `dsh-win11-explorer-${Date.now()}-${Math.floor(Math.random() * 1e6)}.zip`);
  const layout = archiveLayout(paths);
  const list = layout.items.map((item) => `'${item.replace(/'/g, "''")}'`).join(",");
  await runPowerShell(tools.powershell, [
    `Compress-Archive -LiteralPath ${list} -DestinationPath '${target.replace(/'/g, "''")}' -Force`
  ], OFFICE_TIMEOUT_MS, layout.cwd);
  return target;
}
var OFFICE_PS1 = [
  "$ErrorActionPreference = 'Stop'",
  "$src = $args[0]",
  "$dst = $args[1]",
  "$ext = [System.IO.Path]::GetExtension($src).ToLowerInvariant()",
  "$app = $null",
  "$doc = $null",
  "$wb = $null",
  "$pres = $null",
  "function Release($value) {",
  "  if ($null -ne $value) {",
  "    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($value) } catch { }",
  "  }",
  "}",
  "try {",
  "  switch ($ext) {",
  "    '.docx' {",
  "      $app = New-Object -ComObject Word.Application",
  "      $app.Visible = $false",
  "      $app.DisplayAlerts = 0",
  "      $doc = $app.Documents.Open($src, $false, $true)",
  "      $doc.ExportAsFixedFormat($dst, 17)",
  "    }",
  "    '.xlsx' {",
  "      $app = New-Object -ComObject Excel.Application",
  "      $app.Visible = $false",
  "      $app.DisplayAlerts = $false",
  "      $wb = $app.Workbooks.Open($src, $false, $true)",
  "      $wb.ExportAsFixedFormat(0, $dst)",
  "    }",
  "    '.pptx' {",
  "      $app = New-Object -ComObject PowerPoint.Application",
  "      $pres = $app.Presentations.Open($src, $true, $false, $false)",
  "      $pres.SaveAs($dst, 32)",
  "    }",
  '    default { throw "unsupported office extension: $ext" }',
  "  }",
  // No catch block: $ErrorActionPreference = 'Stop' makes any failure
  // propagate through the finally cleanup and exit non-zero, so the Host
  // reports the PowerShell stderr instead of parsing hand-built JSON.
  "} finally {",
  "  if ($null -ne $doc) { try { $doc.Close($false) } catch { } }",
  "  if ($null -ne $wb) { try { $wb.Close($false) } catch { } }",
  "  if ($null -ne $pres) { try { $pres.Close() } catch { } }",
  "  Release $doc",
  "  Release $wb",
  "  Release $pres",
  "  if ($null -ne $app) { try { $app.Quit() } catch { } }",
  "  Release $app",
  "  [GC]::Collect()",
  "  [GC]::WaitForPendingFinalizers()",
  "}"
].join("\r\n");
async function officeToPdf(tools, source) {
  const extension = extname(source).toLowerCase();
  if (!OFFICE_EXTENSIONS.has(extension)) {
    throw new HttpError(415, "not-office", `${extension || "this file"} is not a .docx, .xlsx, or .pptx document`);
  }
  const info = await stat(source);
  const scriptPath = join(tmpdir(), "dsh-win11-explorer-office.ps1");
  await writeFile(scriptPath, OFFICE_PS1, "utf8");
  const pdfPath = join(tmpdir(), `dsh-win11-explorer-${info.mtimeMs.toString(36)}-${basename(source, extension)}.pdf`);
  try {
    await access(pdfPath, constants.F_OK);
    const pdfInfo = await stat(pdfPath);
    if (pdfInfo.mtimeMs >= info.mtimeMs) return pdfPath;
  } catch {
  }
  await new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(tools.powershell, ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", scriptPath, source, pdfPath], { windowsHide: true });
    let stderr = "";
    child.stderr.setEncoding("utf8");
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    const timer = setTimeout(() => {
      child.kill();
    }, OFFICE_TIMEOUT_MS);
    child.on("error", (error) => {
      clearTimeout(timer);
      rejectPromise(error);
    });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (code === 0) resolvePromise();
      else rejectPromise(new Error(stderr.trim() === "" ? `Office conversion exited with code ${code}` : stderr.trim()));
    });
  });
  return pdfPath;
}
function apply(ctx, config) {
  const root = rootOf(config);
  const powershell = "powershell.exe";
  const driveCache = { at: 0, value: [] };
  const toolCache = { at: 0, value: null };
  const route = (method, path, handle) => {
    ctx.effect(() => ctx.webServer.register({
      kind: "exact",
      auth: "required",
      path,
      handler: async (req, res) => {
        if (req.method !== method) {
          sendMethodNotAllowed(res, method);
          return;
        }
        try {
          const payload = await handle(req, res);
          if (payload !== void 0 && !res.writableEnded && !res.headersSent) {
            sendJson(res, 200, { ok: true, ...payload });
          }
        } catch (error) {
          const failure = error instanceof HttpError ? { status: error.status, code: error.code, message: error.message } : failureOf(error);
          if (res.headersSent) {
            res.destroy();
            return;
          }
          sendJson(res, failure.status, { ok: false, code: failure.code, error: failure.message });
        }
      }
    }), `win11-explorer: ${method} ${path}`);
  };
  const queryPath = (req, name2) => {
    const url = new URL(String(req.url), "http://localhost");
    const value = url.searchParams.get(name2);
    if (value === null || value.trim() === "") throw new HttpError(400, "bad-request", `"${name2}" query parameter is required`);
    return value;
  };
  const bodyString = (body, name2) => {
    const value = body[name2];
    if (typeof value !== "string" || value.trim() === "") throw new HttpError(400, "bad-request", `"${name2}" must be a non-empty string`);
    return value;
  };
  const bodyPaths = (body, name2) => {
    const value = body[name2];
    if (!Array.isArray(value) || value.length === 0 || value.some((item) => typeof item !== "string" || item.trim() === "")) {
      throw new HttpError(400, "bad-request", `"${name2}" must be a non-empty array of paths`);
    }
    return value;
  };
  route("GET", `${API_BASE}/root`, async () => {
    const tools = await detectTools(powershell, toolCache);
    const drives = await detectDrives(powershell, driveCache);
    return { root, defaultRoot: defaultRoot(), userFolders: userFoldersOf(), drives, rar: tools.rar, powershell: tools.powershell, office: tools.office };
  });
  route("GET", `${API_BASE}/list`, async (req) => {
    const target = resolveWirePath(root, queryPath(req, "path"));
    const info = await stat(target);
    if (!info.isDirectory()) throw new HttpError(400, "not-a-directory", `not a directory: ${target}`);
    const dirents = await readdir(target, { withFileTypes: true });
    const names = dirents.map((dirent) => dirent.name);
    const all = (await Promise.all(names.map((childName) => entryOf(target, childName)))).filter((entry) => entry !== null);
    all.sort(compareEntries);
    return {
      path: target,
      parent: parentOf(target),
      entries: all.slice(0, MAX_ENTRIES),
      truncated: all.length > MAX_ENTRIES
    };
  });
  route("GET", `${API_BASE}/stat`, async (req) => {
    const target = resolveWirePath(root, queryPath(req, "path"));
    const entry = await entryOf(dirname(target), basename(target));
    if (entry === null) throw new HttpError(404, "not-found", `no such file or directory: ${target}`);
    return { ...entry };
  });
  route("GET", `${API_BASE}/read`, async (req) => {
    const target = resolveWirePath(root, queryPath(req, "path"));
    const info = await stat(target);
    if (info.isDirectory()) throw new HttpError(400, "is-a-directory", `is a directory: ${target}`);
    if (info.size > MAX_TEXT_BYTES) throw new HttpError(413, "file-too-large", `file is ${info.size} bytes; the editor reads at most ${MAX_TEXT_BYTES}`);
    const buffer = await readFile(target);
    if (buffer.includes(0)) throw new HttpError(415, "not-text", `file is not UTF-8 text: ${target}`);
    return { path: target, content: buffer.toString("utf8"), size: info.size, mtime: info.mtime.toISOString() };
  });
  route("POST", `${API_BASE}/write`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const { path: rawPath, content, createOnly } = parsed.body;
    if (typeof rawPath !== "string" || rawPath.trim() === "") throw new HttpError(400, "bad-request", '"path" must be a non-empty string');
    if (typeof content !== "string") throw new HttpError(400, "bad-request", '"content" must be a string');
    const target = resolveWirePath(root, rawPath);
    const existing = await stat(target).catch(() => void 0);
    if (existing?.isDirectory() === true) throw new HttpError(400, "is-a-directory", `is a directory: ${target}`);
    await mkdir(dirname(target), { recursive: true });
    if (createOnly === true) {
      await writeFile(target, content, { encoding: "utf8", flag: "wx" });
    } else {
      await writeFile(target, content, "utf8");
    }
    const info = await stat(target);
    return { path: target, size: info.size, mtime: info.mtime.toISOString() };
  });
  route("POST", `${API_BASE}/mkdir`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const target = resolveWirePath(root, bodyString(parsed.body, "path"));
    await mkdir(target, { recursive: true });
    return { path: target };
  });
  route("POST", `${API_BASE}/upload`, async (req, res) => {
    const url = new URL(String(req.url), "http://localhost");
    const dir = resolveWirePath(root, url.searchParams.get("dir") ?? "");
    const rawName = url.searchParams.get("name") ?? "";
    const nameOnly = basename(rawName.replace(/[/\\]/g, "_")).trim();
    if (nameOnly === "" || nameOnly === "." || nameOnly === ".." || /[*?"<>|]/.test(nameOnly)) {
      throw new HttpError(400, "bad-request", '"name" must be a plain file name');
    }
    const dirInfo = await stat(dir).catch(() => void 0);
    if (dirInfo === void 0 || !dirInfo.isDirectory()) throw new HttpError(404, "not-found", `folder not found: ${dir}`);
    const target = join(dir, nameOnly);
    await new Promise((resolvePromise, rejectPromise) => {
      const stream = createWriteStream(target);
      let settled = false;
      const done = (error) => {
        if (settled) return;
        settled = true;
        if (error instanceof Error) rejectPromise(error);
        else resolvePromise();
      };
      stream.on("error", (error) => done(error));
      stream.on("finish", () => done());
      stream.on("close", () => {
        if (!stream.writableFinished) done(new Error("upload aborted before completion"));
      });
      req.on("error", (error) => {
        stream.destroy();
        done(error);
      });
      req.pipe(stream);
    });
    const info = await stat(target);
    return { path: target, size: info.size };
  });
  route("GET", `${API_BASE}/download`, (req, res) => {
    const target = resolveWirePath(root, queryPath(req, "path"));
    streamFile(req, res, target, { disposition: "attachment" });
  });
  route("GET", `${API_BASE}/preview`, (req, res) => {
    const target = resolveWirePath(root, queryPath(req, "path"));
    streamFile(req, res, target, { disposition: "inline" });
  });
  route("POST", `${API_BASE}/move`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const from = resolveWirePath(root, bodyString(parsed.body, "from"));
    const to = resolveWirePath(root, bodyString(parsed.body, "to"));
    await stat(from);
    try {
      await rename(from, to);
    } catch (error) {
      const code = error.code;
      if (code !== "EXDEV" && code !== "EPERM" && code !== "EACCES") throw error;
      await cp(from, to, { recursive: true });
      await rm(from, { recursive: true, force: true, maxRetries: 3 });
    }
    return { to };
  });
  route("POST", `${API_BASE}/copy`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const from = resolveWirePath(root, bodyString(parsed.body, "from"));
    const to = resolveWirePath(root, bodyString(parsed.body, "to"));
    await stat(from);
    await cp(from, to, { recursive: true });
    return { to };
  });
  route("POST", `${API_BASE}/delete`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const target = resolveWirePath(root, bodyString(parsed.body, "path"));
    if (isDriveRoot(target)) throw new HttpError(403, "protected-path", `refusing to delete a drive root: ${target}`);
    const normalized = target.toLowerCase().replace(/[\\/]+$/, "");
    for (const prefix of PROTECTED_PREFIXES) {
      const lowered = prefix.toLowerCase();
      if (normalized === lowered || normalized.startsWith(lowered + "\\")) {
        throw new HttpError(403, "protected-path", `refusing to delete protected system location: ${target}`);
      }
    }
    if (resolve(root).toLowerCase() === normalized) throw new HttpError(403, "protected-path", "refusing to delete the configured workspace root");
    const info = await stat(target);
    if (info.isDirectory() && (normalized === "c:\\users" || normalized === "c:\\program files" || normalized === "c:\\program files (x86)")) {
      throw new HttpError(403, "protected-path", `refusing to delete: ${target}`);
    }
    await rm(target, { recursive: true, force: true, maxRetries: 3 });
    return { path: target };
  });
  route("POST", `${API_BASE}/run`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const target = resolveWirePath(root, bodyString(parsed.body, "path"));
    const extension = extname(target).toLowerCase();
    if (extension !== ".bat" && extension !== ".cmd") {
      throw new HttpError(415, "not-script", "only .bat and .cmd scripts can be executed");
    }
    const info = await stat(target);
    if (info.isDirectory()) throw new HttpError(400, "is-a-directory", `is a directory: ${target}`);
    const requested = typeof parsed.body.timeoutMs === "number" && Number.isFinite(parsed.body.timeoutMs) ? parsed.body.timeoutMs : RUN_TIMEOUT_MS;
    const timeoutMs = Math.min(Math.max(requested, 1e3), RUN_TIMEOUT_MAX_MS);
    const result = await new Promise((resolvePromise) => {
      const child = spawn("cmd.exe", ["/s", "/c", `"${target}"`], { cwd: dirname(target), windowsHide: true, windowsVerbatimArguments: true });
      let stdout = "";
      let stderr = "";
      let timedOut = false;
      const timer = setTimeout(() => {
        timedOut = true;
        child.kill();
      }, timeoutMs);
      child.stdout.setEncoding("utf8");
      child.stderr.setEncoding("utf8");
      child.stdout.on("data", (chunk) => {
        if (stdout.length < RUN_OUTPUT_LIMIT) stdout += chunk;
      });
      child.stderr.on("data", (chunk) => {
        if (stderr.length < RUN_OUTPUT_LIMIT) stderr += chunk;
      });
      child.on("error", (error) => {
        clearTimeout(timer);
        resolvePromise({ exitCode: null, stdout, stderr: stderr === "" ? String(error.message) : stderr, timedOut });
      });
      child.on("close", (code) => {
        clearTimeout(timer);
        resolvePromise({ exitCode: code, stdout, stderr, timedOut });
      });
    });
    return result;
  });
  route("POST", `${API_BASE}/archive`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const rawPaths = bodyPaths(parsed.body, "paths");
    const format = parsed.body.format === "rar" ? "rar" : "zip";
    const targets = rawPaths.map((raw) => resolveWirePath(root, raw));
    for (const target of targets) await stat(target);
    const tools = await detectTools(powershell, toolCache);
    const first = targets[0];
    const directory = dirname(first);
    const baseName = targets.length === 1 ? basename(first, extname(first)) : `Archivo ${(/* @__PURE__ */ new Date()).toISOString().slice(0, 10)}`;
    const archive = await uniqueArchivePath(directory, baseName, "." + format);
    const layout = archiveLayout(targets);
    if (format === "rar") {
      if (tools.rar === null) throw new HttpError(501, "no-rar", "WinRAR (Rar.exe) was not found on this machine");
      await rarCreate(tools.rar, archive, layout.cwd, layout.items);
    } else {
      const list = layout.items.map((item) => `'${item.replace(/'/g, "''")}'`).join(",");
      await runPowerShell(powershell, [
        `Compress-Archive -LiteralPath ${list} -DestinationPath '${archive.replace(/'/g, "''")}' -Force`
      ], OFFICE_TIMEOUT_MS, layout.cwd);
    }
    return { archive };
  });
  route("POST", `${API_BASE}/extract`, async (req) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const archive = resolveWirePath(root, bodyString(parsed.body, "archive"));
    const archiveInfo = await stat(archive);
    if (archiveInfo.isDirectory()) throw new HttpError(400, "is-a-directory", `is a directory: ${archive}`);
    const extension = extname(archive).toLowerCase();
    if (!ARCHIVE_EXTENSIONS.has(extension)) throw new HttpError(415, "unsupported-archive", `${extension || "unknown"} archives cannot be extracted here`);
    let dest;
    if (typeof parsed.body.dest === "string" && parsed.body.dest.trim() !== "") {
      dest = resolveWirePath(root, parsed.body.dest);
    } else {
      dest = join(dirname(archive), basename(archive, extname(archive)));
    }
    const tools = await detectTools(powershell, toolCache);
    await extractArchive(tools, archive, dest);
    return { dest };
  });
  route("POST", `${API_BASE}/download-zip`, async (req, res) => {
    const parsed = await readJsonObject(req);
    if ("failure" in parsed) throw new HttpError(parsed.failure.status, parsed.failure.code, parsed.failure.message);
    const targets = bodyPaths(parsed.body, "paths").map((raw) => resolveWirePath(root, raw));
    for (const target of targets) await stat(target);
    const tools = await detectTools(powershell, toolCache);
    const zipPath = await createTempZip(tools, targets);
    const filename = `dsh-descarga-${(/* @__PURE__ */ new Date()).toISOString().replace(/[:.]/g, "-")}.zip`;
    res.setHeader("content-type", "application/zip");
    res.setHeader("content-disposition", `attachment; filename="${filename}"; filename*=UTF-8''${encodeURIComponent(filename)}`);
    res.setHeader("cache-control", "no-store");
    const size = (await stat(zipPath)).size;
    res.statusCode = 200;
    res.setHeader("content-length", size);
    const stream = createReadStream(zipPath);
    stream.on("error", () => {
      res.destroy();
    });
    res.on("close", () => {
      stream.destroy();
      rm(zipPath, { force: true }).catch(() => void 0);
    });
    stream.pipe(res);
  });
  route("GET", `${API_BASE}/office-pdf`, (req, res) => {
    const target = resolveWirePath(root, queryPath(req, "path"));
    detectTools(powershell, toolCache).then(async (tools) => {
      const pdfPath = await officeToPdf(tools, target);
      res.setHeader("content-type", "application/pdf");
      res.setHeader("accept-ranges", "bytes");
      res.setHeader("cache-control", "no-store");
      const info = await stat(pdfPath);
      const range = parseRange(req.headers.range, info.size);
      let start = 0;
      let end = info.size - 1;
      if (range === "invalid") {
        res.statusCode = 416;
        res.setHeader("content-range", `bytes */${info.size}`);
        res.end();
        return;
      }
      if (range !== null) {
        start = range.start;
        end = range.end;
        res.statusCode = 206;
        res.setHeader("content-range", `bytes ${start}-${end}/${info.size}`);
      }
      res.setHeader("content-length", end - start + 1);
      const stream = createReadStream(pdfPath, { start, end });
      stream.on("error", () => {
        res.destroy();
      });
      res.on("close", () => {
        stream.destroy();
      });
      stream.pipe(res);
    }).catch((error) => {
      const failure = error instanceof HttpError ? { status: error.status, code: error.code, message: error.message } : failureOf(error);
      if (res.headersSent) {
        res.destroy();
        return;
      }
      sendJson(res, failure.status, { ok: false, code: failure.code, error: failure.message });
    });
  });
}
export {
  apply,
  inject,
  name
};
