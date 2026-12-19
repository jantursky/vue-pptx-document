// Installs the packed tarball into an empty project, the way a consumer gets it from
// npm, and writes a presentation from it in plain Node. Run after `bun run build`.
import { execFileSync } from 'node:child_process'
import { createRequire } from 'node:module'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'

const packageDir = resolve(import.meta.dirname, '..')
// Measured at 205.7 kB packed and 669.9 kB unpacked when the budget was set: about 12% and 16% of headroom.
const tsc = createRequire(import.meta.url).resolve('typescript/bin/tsc')
const PACKED_BUDGET = 230 * 1024
const UNPACKED_BUDGET = 780 * 1024
const dir = mkdtempSync(join(tmpdir(), 'vue-pptx-document-pack-'))
// npm and npx are .cmd files on Windows, which only a shell can start.
const run = (command, args, cwd) =>
  execFileSync(command, args, { cwd, encoding: 'utf8', stdio: 'pipe', shell: process.platform === 'win32' })

try {
  const [packed] = JSON.parse(run('npm', ['pack', '--json', '--pack-destination', dir], packageDir))
  const files = packed.files.map((file) => file.path).sort()
  const allowed =
    /^(dist\/(index|import|testing|cli)\.(js|js\.map|d\.ts)|dist\/chunks\/[\w.-]+\.(js|js\.map)|dist\/[\w/.-]+\.d\.ts|README\.md|CHANGELOG\.md|LICENSE|package\.json)$/
  const unexpected = files.filter((file) => !allowed.test(file))
  if (unexpected.length > 0) throw new Error(`Unexpected files in the tarball: ${unexpected.join(', ')}`)
  // Budgets on the tarball, so a stray file that the allowlist accepts still fails. Both sizes are printed.
  const kb = (bytes) => `${(bytes / 1024).toFixed(1)} kB`
  console.log(
    `tarball: ${packed.filename}, ${files.length} files, packed ${kb(packed.size)}, unpacked ${kb(packed.unpackedSize)}`,
  )
  if (packed.size > PACKED_BUDGET || packed.unpackedSize > UNPACKED_BUDGET)
    throw new Error(
      `Tarball over budget: packed ${kb(packed.size)} (limit ${kb(PACKED_BUDGET)}), unpacked ${kb(packed.unpackedSize)} (limit ${kb(UNPACKED_BUDGET)})`,
    )

  writeFileSync(join(dir, 'package.json'), JSON.stringify({ name: 'consumer', private: true, type: 'module' }))
  run('npm', ['install', '--no-audit', '--no-fund', '--loglevel=error', `./${packed.filename}`, 'vue@^3.5.0'], dir)

  // Types under the old `moduleResolution: node`, which ignores `exports` and reads `typesVersions`.
  writeFileSync(
    join(dir, 'types.ts'),
    `import { pptxToVue } from 'vue-pptx-document/import'
import { findText } from 'vue-pptx-document/testing'
import { renderToBuffer } from 'vue-pptx-document'

export const importer: typeof pptxToVue = pptxToVue
export const readout: typeof findText = findText
export const render: typeof renderToBuffer = renderToBuffer
`,
  )
  try {
    run(
      process.execPath,
      [
        tsc,
        '--noEmit',
        '--strict',
        '--moduleResolution',
        'node',
        '--module',
        'commonjs',
        '--target',
        'es2020',
        'types.ts',
      ],
      dir,
    )
  } catch (error) {
    // tsc reports its errors on stdout, which execFileSync leaves out of the message.
    throw new Error(`The types don't resolve:\n${error.stdout}${error.stderr}`, { cause: error })
  }
  console.log('types resolve under moduleResolution node')

  writeFileSync(
    join(dir, 'consumer.js'),
    `import { writeFileSync } from 'node:fs'
import { h } from 'vue'
import { Presentation, Slide, Text, renderToBuffer } from 'vue-pptx-document'
import { pptxToVue } from 'vue-pptx-document/import'
import { findText, readPptx } from 'vue-pptx-document/testing'

const Hello = { render: () => h(Presentation, { title: 'Pack test' }, () => h(Slide, () => h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'Hello'))) }
const bytes = await renderToBuffer(Hello)
if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error('Not a zip file')
writeFileSync('deck.pptx', bytes)
console.log('rendered ' + bytes.length + ' bytes from the installed package')
const { code } = await pptxToVue(bytes)
if (!code.includes('Hello')) throw new Error('The importer lost the text')
console.log('imported it back as ' + code.split('\\n').length + ' lines of Vue')
const readout = await readPptx(bytes)
if (findText(readout, 'Hello').join() !== '1') throw new Error('The testing helpers lost the text')
console.log('read it back with vue-pptx-document/testing')
`,
  )
  console.log(run('node', ['consumer.js'], dir).trim())

  // The bin the package installs.
  run('npx', ['--no-install', 'vue-pptx-document', 'import', 'deck.pptx', '-o', 'Deck.vue'], dir)
  if (!readFileSync(join(dir, 'Deck.vue'), 'utf8').includes('<Presentation'))
    throw new Error('The CLI wrote no component')
  console.log('the CLI works')

  // CommonJS consumers load the ESM build through Node's require(esm).
  writeFileSync(
    join(dir, 'consumer.cjs'),
    `const { renderToBuffer, Presentation } = require('vue-pptx-document')
if (typeof renderToBuffer !== 'function' || !Presentation) throw new Error('require() returned no exports')
console.log('require() works')
`,
  )
  console.log(run('node', ['consumer.cjs'], dir).trim())
} finally {
  rmSync(dir, { recursive: true, force: true })
}
