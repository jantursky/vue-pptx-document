import type { ChartRenderers } from './render'

let loading: Promise<ChartRenderers> | undefined

/**
 * Loads the chart drawing code, once per page. Only previews of slides with charts call it, so the
 * chart chunk is left out of every other preview.
 */
export const loadChartRenderers = (): Promise<ChartRenderers> => {
  loading ??= import('./chart').then((module) => ({
    renderChart: module.renderChart,
    renderChartTable: module.renderChartTable,
  }))
  return loading
}
