// Times resolving, laying out and previewing a 100-slide report deck. Run after `bun run build`.
// Without flags it prints the timings. With `--ci` it also writes a table to the job summary and
// exits 1 when a phase is over its coarse ceiling, which only a large slowdown reaches.
import { appendFileSync } from 'node:fs'
import { performance } from 'node:perf_hooks'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

import { createSSRApp, defineComponent, h } from 'vue'
import { renderToString } from 'vue/server-renderer'

const lib = await import(pathToFileURL(resolve(import.meta.dirname, '../dist/index.js')).href)
const { Chart, Presentation, Slide, SlidePreview, Table, Text, View, renderToModel } = lib

const CI = process.argv.includes('--ci')
const SLIDES = 100

// Coarse ceilings in ms: about three times the median of five local runs on a development machine.
// Re-measure on the GitHub runner (five runs, median) before relying on them, and update them there.
const CEILINGS = {
  'resolve, absolute layout (cold)': 90,
  'resolve, absolute layout (warm cache)': 60,
  'layout, flex with Yoga (cold)': 150,
  'layout, flex with Yoga (warm cache)': 65,
  'preview, 100 slides as HTML (server-rendered)': 85,
}
const phases = []
const rows = Array.from({ length: 6 }, (_, row) => [
  `Team ${row + 1}`,
  `Owner ${row + 1}`,
  row % 2 ? 'At risk' : 'On track',
])
const series = [{ name: 'Revenue', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [4, 7, 6, 9] }]

/** Slides placed by x/y: a title, a paragraph, a table and a chart. */
const Absolute = defineComponent(
  () => () =>
    h(Presentation, { title: 'Bench' }, () =>
      Array.from({ length: SLIDES }, (_, index) =>
        h(Slide, { key: index }, () => [
          h(Text, { x: 0.5, y: 0.3, w: 9, fontSize: 28, bold: true }, () => `Quarterly report, part ${index + 1}`),
          h(
            Text,
            { x: 0.5, y: 1.1, w: 4.2, fontSize: 14 },
            () =>
              'Revenue grew in every region while costs stayed flat, so the margin widened for the third quarter in a row.',
          ),
          h(Table, { x: 5, y: 1.1, w: 4.5, rows }),
          h(Chart, { type: 'bar', x: 0.5, y: 3, w: 9, h: 2.4, data: series }),
        ]),
      ),
    ),
)

/** The same content laid out with Yoga, where text is measured several times per node. */
const Flex = defineComponent(
  () => () =>
    h(Presentation, { title: 'Bench' }, () =>
      Array.from({ length: SLIDES }, (_, index) =>
        h(Slide, { key: index, layout: 'flex', style: { padding: 0.5, gap: 0.2 } }, () => [
          h(Text, { fontSize: 28, bold: true }, () => `Quarterly report, part ${index + 1}`),
          h(View, { style: { flexDirection: 'row', gap: 0.3, flexGrow: 1 } }, () => [
            h(
              Text,
              { fontSize: 14, style: { flex: 1 } },
              () =>
                'Revenue grew in every region while costs stayed flat, so the margin widened for the third quarter in a row.',
            ),
            h(Table, { rows, style: { flex: 1 } }),
          ]),
        ]),
      ),
    ),
)

const time = async (label, run) => {
  const start = performance.now()
  const result = await run()
  const ms = performance.now() - start
  phases.push({ label, ms })
  console.log(`${label.padEnd(44)} ${ms.toFixed(1).padStart(8)} ms`)
  return result
}

const report = () => {
  const rows = phases.map(({ label, ms }) => {
    const ceiling = CEILINGS[label]
    return `| ${label} | ${ms.toFixed(1)} | ${ceiling} | ${ms > ceiling ? 'over' : 'ok'} |`
  })
  const table = ['| Phase | ms | Ceiling (ms) | |', '| --- | ---: | ---: | --- |', ...rows].join('\n')
  console.log(table)
  if (process.env.GITHUB_STEP_SUMMARY) appendFileSync(process.env.GITHUB_STEP_SUMMARY, `## Bench\n\n${table}\n`)
  const over = phases.filter(({ label, ms }) => ms > CEILINGS[label])
  for (const { label, ms } of over)
    console.error(`bench: "${label}" took ${ms.toFixed(1)} ms, over its ${CEILINGS[label]} ms ceiling`)
  if (over.length > 0) process.exit(1)
}

console.log(`${SLIDES}-slide deck, Node ${process.version}`)
await time('resolve, absolute layout (cold)', () => renderToModel(Absolute))
await time('resolve, absolute layout (warm cache)', () => renderToModel(Absolute))
await time('layout, flex with Yoga (cold)', () => renderToModel(Flex))
await time('layout, flex with Yoga (warm cache)', () => renderToModel(Flex))
const model = await renderToModel(Absolute)
await time('preview, 100 slides as HTML (server-rendered)', async () => {
  for (let index = 0; index < SLIDES; index++) {
    await renderToString(createSSRApp({ render: () => h(SlidePreview, { model, index }) }))
  }
})

if (CI) report()
