// @vitest-environment node
import { spawnSync } from 'node:child_process'
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

import { readPptx } from '../../src/testing'

const CLI = join(import.meta.dirname, '../../src/cli.ts')
const DECK = join(import.meta.dirname, 'deck.ts')
const run = (...args: string[]) => spawnSync('bun', [CLI, ...args], { encoding: 'utf8' })

describe('render command', () => {
  it('writes the .pptx of a deck module that reads back with its text', async () => {
    const out = join(mkdtempSync(join(tmpdir(), 'vue-pptx-cli-')), 'deck.pptx')
    const result = run('render', DECK, out)
    expect(result.status).toBe(0)
    const deck = await readPptx(readFileSync(out))
    expect(deck.slides[0]?.texts).toEqual(['Rendered by the CLI'])
  })

  it('fails with the path when the deck module is missing', () => {
    const result = run('render', 'nope/missing.ts', 'out.pptx')
    expect(result.status).toBe(1)
    expect(result.stderr).toContain('nope/missing.ts')
  })

  it('asks for a compiled module when given a .vue file', () => {
    const dir = mkdtempSync(join(tmpdir(), 'vue-pptx-cli-'))
    const file = join(dir, 'Deck.vue')
    writeFileSync(file, '<template><div /></template>')
    const result = run('render', file, join(dir, 'out.pptx'))
    expect(result.status).toBe(1)
    expect(result.stderr).toContain('Compile it first')
  })
})
