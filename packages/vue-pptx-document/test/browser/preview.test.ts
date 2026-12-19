import { mount } from '@vue/test-utils'
import axe from 'axe-core'
import { describe, expect, it } from 'vitest'
import { defineComponent, effectScope, h } from 'vue'

import { Image, Preview, Presentation, Slide, Text, useSlides } from '../../src'
import { clearMeasureCache, measureCacheSize } from '../../src/core/measure'

const Many = defineComponent(
  () => () =>
    h(Presentation, null, () =>
      Array.from({ length: 30 }, (_, index) =>
        h(Slide, { key: index }, () => h(Text, { x: 0.5, y: 0.5, w: 6, h: 1 }, () => `Slide number ${index + 1}`)),
      ),
    ),
)

const drawn = (root: Element) => root.querySelectorAll('[data-pptx-slide]').length

const PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=='

const Described = defineComponent(
  () => () =>
    h(Presentation, { lang: 'en-US' }, () =>
      h(Slide, null, () => [
        h(Text, { x: 0.5, y: 0.5, w: 6, h: 1 }, () => 'Quarterly review'),
        h(Image, { src: PNG, x: 7, y: 0.5, w: 2, h: 1, altText: 'Company logo' }),
        h(Image, { src: PNG, x: 7, y: 2, w: 2, h: 1, href: 'https://example.com/', altText: '' }),
      ]),
    ),
)

// WCAG 2.2 A and AA. Slide content is the deck author's colors, so contrast is checked outside the slides only.
const TAGS = ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'wcag22aa']

describe('the preview in a real browser', () => {
  it('draws only the slides near the viewport, each figure with its final height', async () => {
    const host = document.createElement('div')
    host.style.cssText = 'width: 480px; height: 300px; overflow: auto'
    document.body.append(host)
    const wrapper = mount(Preview, { props: { document: Many, debounce: 0 }, attachTo: host })
    await expect.poll(() => host.querySelectorAll('figure').length).toBe(30)
    await expect.poll(() => drawn(host)).toBeGreaterThan(0)
    expect(drawn(host)).toBeLessThan(30)
    const heights = [...host.querySelectorAll('figure')].map((figure) => figure.getBoundingClientRect().height)
    expect(new Set(heights.map(Math.round)).size).toBe(1)
    wrapper.unmount()
    host.remove()
  })

  it('draws every slide with lazy off', async () => {
    const host = document.createElement('div')
    document.body.append(host)
    const wrapper = mount(Preview, { props: { document: Many, debounce: 0, lazy: false }, attachTo: host })
    await expect.poll(() => drawn(host)).toBe(30)
    wrapper.unmount()
    host.remove()
  })

  it('measures again after web fonts finish loading', async () => {
    const scope = effectScope()
    const result = scope.run(() => useSlides(Many, undefined, { debounce: 0 }))!
    await expect.poll(() => result.model.value).not.toBeNull()
    const first = result.model.value
    expect(measureCacheSize()).toBeGreaterThanOrEqual(0)
    clearMeasureCache()
    document.fonts.dispatchEvent(new Event('loadingdone'))
    await expect.poll(() => result.model.value).not.toBe(first)
    expect(result.model.value!.slides[0]).toBe(first!.slides[0])
    scope.stop()
  })

  it('draws a slide that a key press moves focus to, though it was an empty box', async () => {
    const host = document.createElement('div')
    host.style.cssText = 'width: 480px; height: 300px; overflow: auto'
    document.body.append(host)
    const wrapper = mount(Preview, { props: { document: Many, debounce: 0, navigable: true }, attachTo: host })
    await expect.poll(() => host.querySelectorAll('figure').length).toBe(30)
    const figures = [...host.querySelectorAll<HTMLElement>('[data-pptx-preview-slide]')]
    const last = figures[29]
    expect(last?.querySelector('[data-pptx-slide]')).toBeNull()
    figures[0]?.focus()
    figures[0]?.dispatchEvent(new KeyboardEvent('keydown', { key: 'End', bubbles: true }))
    expect(document.activeElement).toBe(last)
    await expect.poll(() => last?.querySelector('[data-pptx-slide]') !== null).toBe(true)
    wrapper.unmount()
    host.remove()
  })
})

describe('the preview under axe', () => {
  it('has no accessibility violations, with contrast checked outside the slides only', async () => {
    const host = document.createElement('div')
    document.body.append(host)
    const wrapper = mount(Preview, {
      props: { document: Described, debounce: 0, lazy: false, notes: true },
      attachTo: host,
    })
    await expect.poll(() => drawn(host)).toBe(1)
    const chrome = await axe.run(
      { include: [host], exclude: [['[data-pptx-slide]']] },
      { runOnly: { type: 'tag', values: TAGS } },
    )
    const slide = await axe.run(
      { include: [['[data-pptx-slide]']] },
      { runOnly: { type: 'tag', values: TAGS }, rules: { 'color-contrast': { enabled: false } } },
    )
    const problems = [...chrome.violations, ...slide.violations].map((violation) => violation.id)
    expect(problems).toEqual([])
    wrapper.unmount()
    host.remove()
  })
})
