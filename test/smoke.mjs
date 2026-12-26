/**
 * Standalone smoke test for the compiled host bundle (index.js).
 *
 * Serves the registered routes on an ephemeral localhost port with a mock
 * cordis context, then exercises every endpoint the plugin exposes. Run with
 * `node test/smoke.mjs` from the plugin directory after `npm run build`.
 */
import http from 'node:http'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import * as plugin from '../index.js'

// Everything the test touches lives in a throwaway temp folder, so the suite
// never depends on one machine's workspace.
const root = await mkdtemp(join(tmpdir(), 'dsh-win11-smoke-'))
const sandbox = join(root, 'sandbox')

const routes = []
const ctx = {
  webServer: { register: (def) => { routes.push(def); return () => {} } },
  effect: (fn) => { fn(); return () => {} },
}
plugin.apply(ctx, { root })

const server = http.createServer(async (req, res) => {
  const path = String(req.url).split('?')[0]
  const route = routes.find((candidate) => candidate.path === path)
  if (route === undefined) {
    res.statusCode = 404
    res.end('{}')
    return
  }
  try {
    await route.handler(req, res)
  } catch (error) {
    if (!res.headersSent) {
      res.statusCode = 500
      res.end(JSON.stringify({ ok: false, error: String(error) }))
    }
  }
})
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
const base = `http://127.0.0.1:${server.address().port}`

let passed = 0
let failed = 0
async function step(name, fn) {
  try {
    await fn()
    passed += 1
    console.log(`PASS  ${name}`)
  } catch (error) {
    failed += 1
    console.log(`FAIL  ${name}: ${error instanceof Error ? error.message : String(error)}`)
  }
}
function assert(condition, message) {
  if (!condition) throw new Error(message)
}

const api = '/win11-explorer'

async function getJson(path) {
  const response = await fetch(base + path)
  const body = await response.json()
  assert(response.ok && body.ok === true, `GET ${path} -> ${response.status} ${JSON.stringify(body).slice(0, 200)}`)
  return body
}
async function postJson(path, payload) {
  const response = await fetch(base + path, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(payload),
  })
  const body = await response.json()
  assert(response.ok && body.ok === true, `POST ${path} -> ${response.status} ${JSON.stringify(body).slice(0, 200)}`)
  return body
}

try {
  await rm(sandbox, { recursive: true, force: true })

  // Optional desktop tools vary per machine; their absence only skips the
  // steps that need them instead of failing the whole suite.
  let rarAvailable = true
  await step('GET /root', async () => {
    const body = await getJson(api + '/root')
    assert(typeof body.root === 'string' && body.root !== '', 'root missing')
    assert(Array.isArray(body.drives), 'drives missing')
    assert(body.drives.some((drive) => drive.path.toUpperCase() === 'C:\\'), 'C: drive missing')
    rarAvailable = body.rar !== null
    if (!rarAvailable) console.log('NOTE  WinRAR (Rar.exe) not found; the .rar step will be skipped')
    if (!body.office.word || !body.office.excel || !body.office.powerpoint) console.log('NOTE  Office COM is not fully installed on this machine')
    assert(typeof body.userFolders.desktop === 'string', 'user folders missing')
  })

  await step('GET /list (folders first, metadata)', async () => {
    await postJson(api + '/mkdir', { path: sandbox })
    await postJson(api + '/write', { path: join(sandbox, 'uno.txt'), content: 'uno' })
    await postJson(api + '/mkdir', { path: join(sandbox, 'subcarpeta') })
    const body = await getJson(api + '/list?path=' + encodeURIComponent(sandbox))
    assert(Array.isArray(body.entries) && body.entries.length === 2, 'expected exactly two entries, got ' + body.entries?.length)
    const dirs = body.entries.filter((entry) => entry.type === 'dir')
    const files = body.entries.filter((entry) => entry.type === 'file')
    assert(dirs.length === 1 && files.length === 1, 'entry mix wrong')
    assert(body.entries[0].type === 'dir', 'folders must come first')
    const any = body.entries[0]
    assert(any !== undefined && typeof any.birthtime === 'string' && typeof any.mtime === 'string' && typeof any.size === 'number', 'entry metadata missing')
  })

  await step('POST /write + GET /read + GET /stat', async () => {
    const target = join(sandbox, 'hello.txt')
    await postJson(api + '/mkdir', { path: sandbox })
    const written = await postJson(api + '/write', { path: target, content: 'hola win11' })
    assert(written.size === Buffer.byteLength('hola win11'), 'wrong size after write')
    const read = await getJson(api + '/read?path=' + encodeURIComponent(target))
    assert(read.content === 'hola win11', 'read mismatch')
    const stat = await getJson(api + '/stat?path=' + encodeURIComponent(target))
    assert(stat.name === 'hello.txt' && stat.ext === 'txt', 'stat mismatch')
  })

  await step('POST /upload (raw binary)', async () => {
    const response = await fetch(base + api + '/upload?dir=' + encodeURIComponent(sandbox) + '&name=' + encodeURIComponent('subido.bin'), {
      method: 'POST',
      body: Buffer.from([0, 1, 2, 3, 250, 251]),
    })
    const body = await response.json()
    assert(response.ok && body.ok === true, 'upload failed')
    const onDisk = await readFile(join(sandbox, 'subido.bin'))
    assert(onDisk.equals(Buffer.from([0, 1, 2, 3, 250, 251])), 'uploaded bytes differ')
  })

  await step('GET /preview + Range 206', async () => {
    const target = join(sandbox, 'hello.txt')
    const plain = await fetch(base + api + '/preview?path=' + encodeURIComponent(target))
    assert(plain.status === 200, 'preview status ' + plain.status)
    assert((plain.headers.get('content-type') ?? '').startsWith('text/plain'), 'preview content-type wrong')
    const ranged = await fetch(base + api + '/preview?path=' + encodeURIComponent(target), { headers: { range: 'bytes=0-3' } })
    assert(ranged.status === 206, 'range status ' + ranged.status)
    assert(ranged.headers.get('content-range') === 'bytes 0-3/10', 'content-range wrong: ' + ranged.headers.get('content-range'))
    const text = await ranged.text()
    assert(text === 'hola', 'range body wrong: ' + text)
    const bad = await fetch(base + api + '/preview?path=' + encodeURIComponent(target), { headers: { range: 'bytes=9999-12000' } })
    assert(bad.status === 416, 'unsatisfiable range should be 416, got ' + bad.status)
  })

  await step('POST /move (rename) + POST /copy', async () => {
    const moved = await postJson(api + '/move', { from: join(sandbox, 'hello.txt'), to: join(sandbox, 'hola.txt') })
    assert(moved.to.endsWith('hola.txt'), 'move target wrong')
    const copied = await postJson(api + '/copy', { from: join(sandbox, 'hola.txt'), to: join(sandbox, 'copia.txt') })
    assert(copied.to.endsWith('copia.txt'), 'copy target wrong')
    assert((await readFile(join(sandbox, 'copia.txt'), 'utf8')) === 'hola win11', 'copy content wrong')
  })

  await step('POST /run (.bat with stdout/stderr/exitCode)', async () => {
    const script = join(sandbox, 'saludo.bat')
    await writeFile(script, '@echo off\r\necho hola desde bat\r\necho aviso de error 1>&2\r\nexit 3\r\n')
    const body = await postJson(api + '/run', { path: script, timeoutMs: 30000 })
    assert(body.exitCode === 3, 'exitCode wrong: ' + body.exitCode)
    assert(body.stdout.includes('hola desde bat'), 'stdout missing: ' + body.stdout)
    assert(body.stderr.includes('aviso de error'), 'stderr missing: ' + body.stderr)
    assert(body.timedOut === false, 'timedOut should be false')
  })

  await step('POST /archive (.zip) + POST /extract', async () => {
    const archive = await postJson(api + '/archive', { paths: [join(sandbox, 'hola.txt'), join(sandbox, 'copia.txt')], format: 'zip' })
    assert(archive.archive.endsWith('.zip'), 'archive name wrong')
    const dest = join(sandbox, 'extraido')
    const extracted = await postJson(api + '/extract', { archive: archive.archive, dest })
    assert(extracted.dest === dest, 'extract dest wrong')
    assert((await readFile(join(dest, 'hola.txt'), 'utf8')) === 'hola win11', 'extracted content wrong')
  })

  await step('POST /download-zip (streams a PK zip)', async () => {
    const response = await fetch(base + api + '/download-zip', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ paths: [join(sandbox, 'hola.txt')] }),
    })
    assert(response.ok, 'download-zip status ' + response.status)
    assert((response.headers.get('content-type') ?? '') === 'application/zip', 'content-type wrong')
    const bytes = Buffer.from(await response.arrayBuffer())
    assert(bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b, 'not a zip (no PK header)')
  })

  await step('GET /download (attachment header)', async () => {
    const response = await fetch(base + api + '/download?path=' + encodeURIComponent(join(sandbox, 'hola.txt')))
    assert(response.ok, 'download status ' + response.status)
    assert((response.headers.get('content-disposition') ?? '').startsWith('attachment'), 'disposition wrong')
  })

  await step('GET /office-pdf refuses non-Office files', async () => {
    const response = await fetch(base + api + '/office-pdf?path=' + encodeURIComponent(join(sandbox, 'hola.txt')))
    assert(response.status === 415, 'expected 415 for non-office, got ' + response.status)
  })

  if (rarAvailable) await step('POST /archive (.rar keeps folder name) + extract', async () => {
    const { mkdir: mk, writeFile: wf } = await import('node:fs/promises')
    await mk(join(sandbox, 'carpeta-rar'), { recursive: true })
    await wf(join(sandbox, 'carpeta-rar', 'inner.txt'), 'inner')
    const archive = await postJson(api + '/archive', { paths: [join(sandbox, 'carpeta-rar')], format: 'rar' })
    assert(archive.archive.endsWith('.rar'), 'rar archive name wrong')
    const dest = join(sandbox, 'rar-dest')
    await postJson(api + '/extract', { archive: archive.archive, dest })
    assert((await readFile(join(dest, 'carpeta-rar', 'inner.txt'), 'utf8')) === 'inner', 'rar folder structure lost')
  })

  await step('POST /delete (recursive + protected-path validation)', async () => {
    await postJson(api + '/delete', { path: join(sandbox, 'extraido') })
    const rejected = await fetch(base + api + '/delete', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ path: 'C:\\Windows' }),
    })
    assert(rejected.status === 403, 'deleting C:\\Windows should be refused, got ' + rejected.status)
    const driveRoot = await fetch(base + api + '/delete', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ path: 'C:\\' }),
    })
    assert(driveRoot.status === 403, 'deleting a drive root should be refused, got ' + driveRoot.status)
    await postJson(api + '/delete', { path: sandbox })
  })
} finally {
  await rm(root, { recursive: true, force: true }).catch(() => undefined)
  server.close()
}

console.log(`\n${passed} passed, ${failed} failed`)
process.exit(failed === 0 ? 0 : 1)
