import { mount } from '@vue/test-utils'
import { afterEach, describe, expect, it } from 'vitest'
import { defineComponent, h } from 'vue'

import { Preview, Presentation, Slide, Text } from '../../src'

const Three = defineComponent(
  () => () =>
    h(Presentation, null, () =>
      [1, 2, 3].map((n) => h(Slide, { key: n }, () => h(Text, { x: 1, y: 1, w: 6, h: 1 }, () => `Slide ${n}`))),
    ),
)

const wrappers: { unmount: () => void }[] = []
afterEach(() => {
  for (const wrapper of wrappers.splice(0)) wrapper.unmount()
  document.body.innerHTML = ''
})

const mountPreview = async (navigable: boolean) => {
  const host = document.createElement('div')
  document.body.append(host)
  const wrapper = mount(Preview, {
    props: { document: Three, debounce: 0, navigable, lazy: false },
    attachTo: host,
  })
  wrappers.push(wrapper)
  await expect.poll(() => host.querySelectorAll('[data-pptx-preview-slide]').length).toBe(3)
  return { host, wrapper }
}

describe('preview status and keys', () => {
  it('announces the slide count and clears aria-busy once ready', async () => {
    const { host } = await mountPreview(false)
    await expect.poll(() => host.querySelector('[data-pptx-preview-status]')?.textContent.trim()).toBe('3 slides ready')
    const status = host.querySelector('[data-pptx-preview-status]')
    expect(status?.getAttribute('role')).toBe('status')
    expect(status?.getAttribute('aria-live')).toBe('polite')
    expect(host.querySelector('section')?.hasAttribute('aria-busy')).toBe(false)
  })

  it('moves focus between slides with the arrow keys when navigable', async () => {
    const { host } = await mountPreview(true)
    const figures = [...host.querySelectorAll<HTMLElement>('[data-pptx-preview-slide]')]
    expect(figures.every((figure) => figure.getAttribute('tabindex') === '0')).toBe(true)
    figures[0]?.focus()
    figures[0]?.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }))
    expect(document.activeElement).toBe(figures[1])
    figures[1]?.dispatchEvent(new KeyboardEvent('keydown', { key: 'End', bubbles: true }))
    expect(document.activeElement).toBe(figures[2])
    figures[2]?.dispatchEvent(new KeyboardEvent('keydown', { key: 'Home', bubbles: true }))
    expect(document.activeElement).toBe(figures[0])
  })

  it('adds no tab stops without navigable', async () => {
    const { host } = await mountPreview(false)
    const figures = [...host.querySelectorAll('[data-pptx-preview-slide]')]
    expect(figures.some((figure) => figure.hasAttribute('tabindex'))).toBe(false)
  })
})
