import JSZip from 'jszip'
import { vi } from 'vitest'
import { defineComponent, h, type VNodeChild } from 'vue'

import { Presentation, Slide } from '../src'

/** A presentation whose single slide renders `children`. */
export const singleSlide = (children: () => VNodeChild, slideProps: Record<string, unknown> = {}) =>
  defineComponent(() => () => h(Presentation, null, () => h(Slide, slideProps, children)))

/** The parts of a written .pptx, by path. */
export const unzip = async (bytes: Uint8Array): Promise<Record<string, string>> => {
  const zip = await JSZip.loadAsync(bytes)
  const out: Record<string, string> = {}
  for (const [name, file] of Object.entries(zip.files)) {
    if (!file.dir && /\.(xml|rels)$/.test(name)) out[name] = await file.async('string')
  }
  return out
}

/** Waits until the chart code has drawn every chart in the wrapper: charts are empty boxes until it loads. */
export const chartsDrawn = (wrapper: { find: (selector: string) => { exists: () => boolean } }) =>
  vi.waitFor(
    () => {
      if (wrapper.find('[data-pptx-chart-pending]').exists()) throw new Error('charts still loading')
    },
    { timeout: 5000 },
  )
