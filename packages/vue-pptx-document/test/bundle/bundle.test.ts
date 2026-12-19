// @vitest-environment node
// Builds small consumer entries with Vite and checks what they load before they run.
import { resolve } from 'node:path'

import vue from '@vitejs/plugin-vue'
import { build, type Rolldown } from 'vite'
import { describe, expect, it } from 'vitest'

const ROOT = resolve(import.meta.dirname, '../..')

type Chunk = Rolldown.OutputChunk

/** Bundles one fixture entry as an ES library and returns its chunks. */
const bundle = async (entry: string): Promise<Chunk[]> => {
  const result = await build({
    configFile: false,
    logLevel: 'silent',
    root: ROOT,
    plugins: [vue()],
    build: {
      write: false,
      minify: false,
      lib: { entry: resolve(ROOT, entry), formats: ['es'], fileName: 'entry' },
    },
  })
  const outputs = (Array.isArray(result) ? result : [result]).filter(
    (output): output is Rolldown.RolldownOutput => 'output' in output,
  )
  return outputs.flatMap((output) => output.output.filter((item): item is Chunk => item.type === 'chunk'))
}

/** Module ids the entry loads before it runs: its chunk and the static imports of it, transitively. */
const loadedBeforeRun = (chunks: Chunk[]): string[] => {
  const byFile = new Map(chunks.map((chunk) => [chunk.fileName, chunk]))
  const entry = chunks.find((chunk) => chunk.isEntry)
  if (!entry) throw new Error('the fixture has no entry chunk')
  const seen = new Set<string>()
  const visit = (chunk: Chunk): void => {
    if (seen.has(chunk.fileName)) return
    seen.add(chunk.fileName)
    for (const file of chunk.imports) {
      const next = byFile.get(file)
      if (next) visit(next)
    }
  }
  visit(entry)
  return [...seen].flatMap((file) => Object.keys(byFile.get(file)?.modules ?? {}))
}

/** The engines a preview or the model needs only when a deck is written or read back. */
const ENGINES = ['/pptxgenjs/', '/yoga-layout/', '/jszip/']

describe('consumer bundles', () => {
  it('leaves the write engines out of a preview-only import', async () => {
    const loaded = loadedBeforeRun(await bundle('test/bundle/fixtures/preview.ts'))
    for (const engine of ENGINES) expect(loaded.some((id) => id.includes(engine))).toBe(false)
  })

  it('leaves the write engines out of a renderToModel-only import', async () => {
    const loaded = loadedBeforeRun(await bundle('test/bundle/fixtures/model.ts'))
    for (const engine of ENGINES) expect(loaded.some((id) => id.includes(engine))).toBe(false)
  })

  it('loads the chart drawing code only on demand', async () => {
    const chunks = await bundle('test/bundle/fixtures/preview.ts')
    const loaded = loadedBeforeRun(chunks)
    expect(loaded.some((id) => id.endsWith('/src/preview/chart.ts'))).toBe(false)
    // The code still ships, in a chunk the preview asks for when a slide has a chart.
    const chartChunk = chunks.find((chunk) =>
      Object.keys(chunk.modules).some((id) => id.endsWith('/src/preview/chart.ts')),
    )
    expect(chartChunk).toBeDefined()
    expect(chartChunk?.isEntry).toBe(false)
  })
})
