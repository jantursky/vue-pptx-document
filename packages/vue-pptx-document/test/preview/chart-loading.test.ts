import { mount } from '@vue/test-utils'
import { describe, expect, it, vi } from 'vitest'
import { h, nextTick } from 'vue'

import { Chart, SlidePreview, Text, renderToModel } from '../../src'
import { chartsDrawn, singleSlide } from '../fixtures'

// Counts how often the chart module is loaded. Its factory runs on the first dynamic import only.
const loads = vi.hoisted(() => ({ count: 0 }))
vi.mock('../../src/preview/chart', async (importOriginal) => {
  loads.count += 1
  return importOriginal()
})

describe('chart loading', () => {
  it('does not load the chart code for a slide without charts', async () => {
    const model = await renderToModel(singleSlide(() => h(Text, { x: 0, y: 0, w: 5, h: 1 }, () => 'Only text here')))
    const wrapper = mount(SlidePreview, { props: { model, index: 0 } })
    await nextTick()
    await new Promise((resolve) => setTimeout(resolve, 50))
    expect(wrapper.text()).toContain('Only text here')
    expect(loads.count).toBe(0)
    wrapper.unmount()
  })

  it('loads the chart code once a slide has a chart, and draws it', async () => {
    const model = await renderToModel(
      singleSlide(() =>
        h(Chart, {
          type: 'bar',
          x: 0,
          y: 0,
          w: 6,
          h: 3,
          title: 'Sales',
          data: [{ name: 'North', labels: ['Q1'], values: [3] }],
        }),
      ),
    )
    const wrapper = mount(SlidePreview, { props: { model, index: 0 } })
    expect(wrapper.find('[data-pptx-chart-pending]').exists()).toBe(true)
    await chartsDrawn(wrapper)
    expect(wrapper.find('svg[data-chart]').exists()).toBe(true)
    expect(loads.count).toBe(1)
    wrapper.unmount()
  })
})
