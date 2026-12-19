import { mount } from '@vue/test-utils'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { defineComponent, h, nextTick, watch } from 'vue'

import {
  Image,
  Presentation,
  Slide,
  Text,
  renderToBlob,
  renderToBuffer,
  usePptx,
  type PptxWarning,
  type RenderProgress,
} from '../../src'
import { singleSlide } from '../fixtures'

// A 1 × 1 PNG, as bytes, for a fetch that answers with an image.
const PNG_BASE64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=='
const PNG = Uint8Array.from(atob(PNG_BASE64), (char) => char.charCodeAt(0))

const asError = (reason: unknown): Error => (reason instanceof Error ? reason : new Error(String(reason)))

const picture = (src: string) => singleSlide(() => h(Image, { src, x: 0, y: 0, w: 1, h: 1 }))

/** Resolves on the first try, then never again: a load that only ends when it is aborted. */
const waitForAbort = (_src: string, { signal }: { signal?: AbortSignal } = {}) =>
  new Promise<string>((_, reject) => {
    signal?.addEventListener('abort', () => reject(asError(signal.reason)))
  })

afterEach(() => {
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

describe('image fetch options', () => {
  it('sends the configured headers with each image request', async () => {
    const fetch = vi.fn((_url: string, _init?: RequestInit) =>
      Promise.resolve(new Response(PNG, { headers: { 'content-type': 'image/png' } })),
    )
    vi.stubGlobal('fetch', fetch)
    await renderToBuffer(picture('https://cdn.example/photo.png'), undefined, {
      imageFetch: { headers: { Authorization: 'Bearer test-token' } },
    })
    expect(fetch).toHaveBeenCalledOnce()
    const [call] = fetch.mock.calls
    expect(new Headers(call?.[1]?.headers).get('Authorization')).toBe('Bearer test-token')
  })

  it('warns and skips an image over maxBytes', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn((_url: string, _init?: RequestInit) =>
        Promise.resolve(new Response(PNG, { headers: { 'content-type': 'image/png' } })),
      ),
    )
    const warnings: PptxWarning[] = []
    await renderToBuffer(picture('https://cdn.example/big.png'), undefined, {
      imageFetch: { maxBytes: 4 },
      onWarn: (warning) => warnings.push(warning),
    })
    expect(warnings.map((warning) => warning.code)).toContain('load-failed')
  })

  it('warns and skips an image that takes longer than the timeout', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(
        (_url: string, init: RequestInit) =>
          new Promise<Response>((_, reject) => {
            init.signal?.addEventListener('abort', () => reject(asError(init.signal?.reason)))
          }),
      ),
    )
    const warnings: PptxWarning[] = []
    await renderToBuffer(picture('https://cdn.example/slow.png'), undefined, {
      imageFetch: { timeout: 20 },
      onWarn: (warning) => warnings.push(warning),
    })
    expect(warnings.map((warning) => warning.code)).toContain('load-failed')
  })
})

describe('render controls', () => {
  it('cancels a render waiting on an image, rejecting with the abort reason', async () => {
    const controller = new AbortController()
    const render = renderToBuffer(picture('https://cdn.example/slow.png'), undefined, {
      loadImage: waitForAbort,
      signal: controller.signal,
    })
    setTimeout(() => controller.abort(new Error('user cancelled')), 10)
    await expect(render).rejects.toThrow('user cancelled')
  })

  it('returns no file when the signal is already aborted', async () => {
    const controller = new AbortController()
    controller.abort()
    await expect(
      renderToBlob(picture('https://cdn.example/a.png'), undefined, { signal: controller.signal }),
    ).rejects.toBeDefined()
  })

  it('reports progress once per slide, with the count written so far', async () => {
    const Deck = defineComponent(
      () => () =>
        h(Presentation, null, () => [
          h(Slide, null, () => h(Text, { x: 0, y: 0, w: 3, h: 1 }, () => 'One')),
          h(Slide, null, () => h(Text, { x: 0, y: 0, w: 3, h: 1 }, () => 'Two')),
        ]),
    )
    const steps: RenderProgress[] = []
    await renderToBuffer(Deck, undefined, { onProgress: (step) => steps.push(step) })
    expect(steps).toEqual([
      { done: 1, total: 2 },
      { done: 2, total: 2 },
    ])
  })
})

describe('usePptx render controls', () => {
  it('reports progress over a render, ending at 1', async () => {
    const Deck = defineComponent(
      () => () =>
        h(Presentation, null, () => [
          h(Slide, null, () => h(Text, { x: 0, y: 0, w: 3, h: 1 }, () => 'One')),
          h(Slide, null, () => h(Text, { x: 0, y: 0, w: 3, h: 1 }, () => 'Two')),
        ]),
    )
    const seen: number[] = []
    let state: ReturnType<typeof usePptx> | undefined
    const Host = defineComponent(() => {
      state = usePptx(Deck, undefined, { debounce: 0 })
      watch(state.progress, (value) => seen.push(value))
      return () => h('span')
    })
    const wrapper = mount(Host)
    await vi.waitFor(() => expect(state?.blob.value).not.toBeNull())
    expect(state?.progress.value).toBe(1)
    // Slides are added in one synchronous pass, so a watcher sees the last value only.
    expect(seen.at(-1)).toBe(1)
    wrapper.unmount()
  })

  it('cancels the render in flight when the component unmounts', async () => {
    const seen: AbortSignal[] = []
    const loader = (src: string, options?: { signal?: AbortSignal }) => {
      if (options?.signal) seen.push(options.signal)
      return waitForAbort(src, options)
    }
    const Host = defineComponent(() => {
      usePptx(picture('https://cdn.example/slow.png'), undefined, { auto: true, debounce: 0, loadImage: loader })
      return () => h('span')
    })
    const wrapper = mount(Host)
    await vi.waitFor(() => expect(seen.length).toBeGreaterThan(0))
    wrapper.unmount()
    await nextTick()
    expect(seen[0]?.aborted).toBe(true)
  })
})
