// Installs the packed tarball into an empty project with Bun, the way a Bun user gets it, and
// renders, imports and reads a deck back with Bun. Run with Bun after `bun run build`:
//   bun run test:bun
import { execFileSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'

const packageDir = resolve(import.meta.dirname, '..')
const dir = mkdtempSync(join(tmpdir(), 'vue-pptx-document-bun-'))
const run = (command, args, cwd) => execFileSync(command, args, { cwd, encoding: 'utf8', stdio: 'pipe' })

try {
  const [packed] = JSON.parse(run('npm', ['pack', '--json', '--pack-destination', dir], packageDir))
  writeFileSync(join(dir, 'package.json'), JSON.stringify({ name: 'consumer', private: true, type: 'module' }))
  run(process.execPath, ['add', `./${packed.filename}`, 'vue@^3.5.0'], dir)

  writeFileSync(
    join(dir, 'consumer.mjs'),
    `import { writeFileSync } from 'node:fs'
import { h } from 'vue'
import { Presentation, Slide, Text, renderToBuffer } from 'vue-pptx-document'
import { pptxToVue } from 'vue-pptx-document/import'
import { findText, readPptx } from 'vue-pptx-document/testing'

const Hello = { render: () => h(Presentation, { title: 'Bun smoke' }, () => h(Slide, () => h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'Hello'))) }
const bytes = await renderToBuffer(Hello)
if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error('Not a zip file')
writeFileSync('deck.pptx', bytes)
console.log('Bun ' + Bun.version + ': rendered ' + bytes.length + ' bytes')
const { code } = await pptxToVue(bytes)
if (!code.includes('Hello')) throw new Error('The importer lost the text')
const readout = await readPptx(bytes)
if (findText(readout, 'Hello').join() !== '1') throw new Error('The testing helpers lost the text')
console.log('imported it back and read it with vue-pptx-document/testing')
`,
  )
  console.log(run(process.execPath, ['consumer.mjs'], dir).trim())
} finally {
  rmSync(dir, { recursive: true, force: true })
}
