// @vitest-environment node
// Builds the fixture app, starts its Nitro server and checks the server-rendered page and the route.
import { spawn, spawnSync, type ChildProcess } from 'node:child_process'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

const FIXTURE = join(import.meta.dirname, 'fixture')
const PORT = 4117
const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'

let server: ChildProcess | undefined

beforeAll(async () => {
  const build = spawnSync('bunx', ['nuxt', 'build', '--cwd', FIXTURE], { encoding: 'utf8', timeout: 240_000 })
  if (build.status !== 0) throw new Error(`nuxt build failed:\n${build.stdout}\n${build.stderr}`)
  server = spawn('node', [join(FIXTURE, '.output/server/index.mjs')], {
    env: { ...process.env, PORT: String(PORT), HOST: '127.0.0.1' },
    stdio: 'ignore',
  })
  for (let attempt = 0; attempt < 100; attempt++) {
    try {
      await fetch(`http://127.0.0.1:${PORT}/`)
      return
    } catch {
      await new Promise((resolve) => setTimeout(resolve, 100))
    }
  }
  throw new Error('the fixture server did not start')
}, 300_000)

afterAll(() => {
  server?.kill()
})

describe('nuxt-vue-pptx', () => {
  it('server-renders the page with the preview as a client-only placeholder', async () => {
    const html = await (await fetch(`http://127.0.0.1:${PORT}/`)).text()
    expect(html).toContain('<h1>Fixture</h1>')
    expect(html).toContain('label="Fixture deck"')
    expect(html).not.toContain('data-pptx-slide')
    expect(html).not.toContain('Server text')
  })

  it('serves a deck from a Nitro route', async () => {
    const response = await fetch(`http://127.0.0.1:${PORT}/api/deck`)
    expect(response.headers.get('content-type')).toBe(PPTX)
    const bytes = new Uint8Array(await response.arrayBuffer())
    // A .pptx is a zip: it starts with the "PK" signature.
    expect(Array.from(bytes.slice(0, 2), (byte) => String.fromCharCode(byte)).join('')).toBe('PK')
    expect(bytes.length).toBeGreaterThan(1000)
  })
})
