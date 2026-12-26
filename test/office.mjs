/** Verify the on-demand Office→PDF COM conversion with a minimal .docx. */
import http from 'node:http'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import * as plugin from '../index.js'

const routes = []
const ctx = {
  webServer: { register: (def) => { routes.push(def); return () => {} } },
  effect: (fn) => { fn(); return () => {} },
}
plugin.apply(ctx, {})

const server = http.createServer(async (req, res) => {
  const route = routes.find((candidate) => candidate.path === String(req.url).split('?')[0])
  if (route === undefined) { res.statusCode = 404; res.end('{}'); return }
  await route.handler(req, res)
})
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
const base = `http://127.0.0.1:${server.address().port}`

const sandbox = await mkdtemp(join(tmpdir(), 'dsh-win11-office-'))

const zip = new JSZip()
zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`)
zip.folder('_rels').file('.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`)
zip.folder('word').file('document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body><w:p><w:r><w:t>Hola desde el explorador win11</w:t></w:r></w:p></w:body>
</w:document>`)
const docxPath = join(sandbox, 'prueba.docx')
await writeFile(docxPath, await zip.generateAsync({ type: 'nodebuffer' }))

const started = Date.now()
const response = await fetch(base + '/win11-explorer/office-pdf?path=' + encodeURIComponent(docxPath))
const bytes = Buffer.from(await response.arrayBuffer())
console.log('status', response.status, 'type', response.headers.get('content-type'), 'bytes', bytes.length, 'ms', Date.now() - started)
console.log('header', JSON.stringify(bytes.subarray(0, 8).toString('latin1')))
if (response.status === 200 && bytes.subarray(0, 5).toString('latin1') === '%PDF-') {
  console.log('PASS: docx converted to PDF via Word COM')
} else {
  console.log('FAIL: conversion did not return a PDF')
  console.log('body:', bytes.subarray(0, 400).toString('utf8'))
}

await rm(sandbox, { recursive: true, force: true }).catch(() => undefined)
server.close()
