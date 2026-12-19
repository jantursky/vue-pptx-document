// @vitest-environment node
import { describe, expect, it } from 'vitest'
import { defineComponent, h } from 'vue'

import { Chart, Image, Notes, Paragraph, Presentation, Shape, Slide, Table, Text, renderToBuffer } from '../../src'
import {
  type PptxReadout,
  altTexts,
  documentLanguage,
  findObjects,
  findText,
  notesBySlide,
  readPptx,
  slideTitles,
  toOutline,
  type FoundKind,
} from '../../src/testing'

const PIXEL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

const Deck = defineComponent(
  () => () =>
    h(Presentation, { title: 'Deck' }, () => [
      h(Slide, { title: 'First' }, () => [
        h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'Hello'),
        h(Image, { src: PIXEL, x: 1, y: 2, w: 1, h: 1 }),
      ]),
      h(Slide, null, () => [
        h(Text, { x: 1, y: 1, w: 8, h: 2 }, () => [
          h(Paragraph, null, () => 'Revenue'),
          h(Paragraph, null, () => 'Costs'),
        ]),
        h(Table, { x: 1, y: 4, w: 4, rows: [['Cell A', 'Cell B']] }),
        h(Notes, null, () => 'Say hi'),
      ]),
    ]),
)

describe('readPptx', () => {
  it('lists the texts of a slide in order and its XML part', async () => {
    const deck = await readPptx(await renderToBuffer(Deck))
    expect(deck.slides).toHaveLength(2)
    expect(deck.slides[0]!.texts).toEqual(['Hello'])
    expect(deck.slides[1]!.texts[0]).toBe('Revenue\nCosts')
    expect(deck.slides[1]!.xml).toContain('<p:sld')
    expect(deck.slides[1]!.xml).toContain('Revenue')
    expect(deck.slides[1]!.notes).toBe('Say hi')
    expect(deck.model.slides).toHaveLength(2)
  })

  it('accepts a Blob and an ArrayBuffer', async () => {
    const bytes = await renderToBuffer(Deck)
    const copy = new Uint8Array(bytes)
    const fromBlob = await readPptx(new Blob([copy]))
    const fromBuffer = await readPptx(copy.buffer)
    expect(fromBlob.slides[0]!.texts).toEqual(['Hello'])
    expect(fromBuffer.slides[1]!.notes).toBe('Say hi')
  })
})

describe('findText', () => {
  it('returns the 1-based slide numbers for a string or a RegExp', async () => {
    const deck = await readPptx(await renderToBuffer(Deck))
    expect(findText(deck, 'Revenue')).toEqual([2])
    expect(findText(deck, /^Hel+o$/g)).toEqual([1])
    expect(findText(deck, 'nothing')).toEqual([])
  })
})

describe('toOutline', () => {
  it('is identical for two renders of the same deck, without image data', async () => {
    const first = toOutline(await readPptx(await renderToBuffer(Deck)))
    const second = toOutline(await readPptx(await renderToBuffer(Deck)))
    expect(first).toBe(second)
    expect(first).toContain('Slide 1 "First"\n  text')
    expect(first).toContain('text @ 1,1 8×1: Hello')
    expect(first).toMatch(/image @ 1,2 1×1: \d+ bytes/)
    expect(first).not.toContain('base64')
    expect(first).toContain('notes: Say hi')
  })
})

describe('toOutline of other objects', () => {
  const Mixed = defineComponent(
    () => () =>
      h(Presentation, null, () => [
        h(Slide, { hidden: true }, () => [
          h(Shape, { type: 'rect', x: 1, y: 1, w: 2, h: 1, fill: '#000000' }),
          h(Chart, {
            type: 'bar',
            x: 1,
            y: 3,
            w: 4,
            h: 2,
            data: [{ name: 'North', labels: ['Q1', 'Q2'], values: [1, 2] }],
          }),
          h(Table, { x: 5, y: 1, w: 3, rows: [['A', 'B']] }),
        ]),
        h(Slide),
      ]),
  )

  it('names each kind and marks a hidden slide', async () => {
    const outline = toOutline(await readPptx(await renderToBuffer(Mixed)))
    expect(outline).toContain('Slide 1 (hidden)')
    expect(outline).toMatch(/shape @ 1,1 2×1: rect/)
    expect(outline).toMatch(/chart @ 1,3 4×2: bar/)
    expect(outline).toMatch(/table @ 5,1 3×[\d.]+: A \| B/)
    expect(outline).toContain('Slide 2')
  })

  it('does not match a sticky RegExp from a previous search', async () => {
    const deck = await readPptx(await renderToBuffer(Deck))
    const pattern = /Hello/y
    expect(findText(deck, pattern)).toEqual([1])
    expect(findText(deck, pattern)).toEqual([1])
  })
})

const Rich = defineComponent(
  () => () =>
    h(Presentation, { title: 'Rich', lang: 'ar-SA' }, () => [
      h(Slide, { title: 'Sales' }, () => [
        h(Chart, {
          type: 'bar',
          x: 1,
          y: 1,
          w: 4,
          h: 3,
          title: 'Sales by quarter',
          showTitle: true,
          data: [{ name: 'North', labels: ['Q1', 'Q2'], values: [3, 5] }],
        }),
        h(Image, { src: PIXEL, x: 5, y: 1, w: 1, h: 1, altText: 'Logo' }),
        h(Text, { x: 1, y: 5, w: 8, h: 0.5, href: 'https://example.com' }, () => 'Visit us'),
      ]),
      h(Slide, null, () => [
        h(Table, { x: 1, y: 1, w: 4, rows: [['Cell A', 'Cell B']] }),
        h(Notes, null, () => 'Pause here'),
      ]),
    ]),
)

describe('findObjects', () => {
  it.each<[FoundKind, number, string]>([
    ['chart', 1, 'bar'],
    ['image', 1, PIXEL.slice(0, 0) + 'data:image/png'],
    ['table', 2, 'Cell A'],
  ])('finds the %s objects with their slide and content', async (kind, slide, expected) => {
    const deck = await readPptx(await renderToBuffer(Rich))
    const found = findObjects(deck, kind)
    expect(found.length).toBeGreaterThan(0)
    expect(found.every((object) => object.slide === slide)).toBe(true)
    expect(JSON.stringify(found)).toContain(expected)
  })

  it('reads the chart title and series', async () => {
    const deck = await readPptx(await renderToBuffer(Rich))
    const [chart] = findObjects(deck, 'chart')
    expect(chart).toMatchObject({ kind: 'chart', slide: 1, title: 'Sales by quarter', type: 'bar' })
    expect(chart?.kind === 'chart' && chart.series.map((item) => item.name)).toEqual(['North'])
  })

  it('finds the links in a text box and a table cell from the model', () => {
    // The writer doesn't write external links that resolve yet, so this builds the model by hand.
    const frame = { x: 1, y: 1, w: 4, h: 1 }
    const deck = {
      model: {
        slides: [
          {
            objects: [
              {
                kind: 'text',
                frame,
                options: {},
                runs: [{ text: 'Visit', options: { hyperlink: { url: 'https://example.com' } } }, { text: ' plain' }],
              },
              {
                kind: 'table',
                frame,
                options: {},
                rows: [[{ text: [{ text: 'Docs', options: { hyperlink: { url: 'https://example.org' } } }] }]],
              },
            ],
          },
        ],
      },
    } as unknown as Pick<PptxReadout, 'model'>
    expect(findObjects(deck, 'hyperlink')).toEqual([
      { slide: 1, kind: 'hyperlink', text: 'Visit', url: 'https://example.com' },
      { slide: 1, kind: 'hyperlink', text: 'Docs', url: 'https://example.org' },
    ])
  })

  it('finds an unknown kind as nothing, without throwing', async () => {
    const deck = await readPptx(await renderToBuffer(Rich))
    expect(findObjects(deck, 'video' as FoundKind)).toEqual([])
  })
})

describe('metadata readers', () => {
  it('reads alt text, slide titles, notes and the document language back from a file', async () => {
    const deck = await readPptx(await renderToBuffer(Rich))
    expect(altTexts(deck)).toEqual([{ slide: 1, text: 'Logo' }])
    expect(notesBySlide(deck)).toEqual([{ slide: 2, text: 'Pause here' }])
    expect(documentLanguage(deck)).toMatch(/^ar/)
  })

  it('reports nothing for a deck without those parts', async () => {
    const Plain = defineComponent(
      () => () => h(Presentation, null, () => h(Slide, null, () => h(Text, { x: 1, y: 1, w: 3, h: 1 }, () => 'Plain'))),
    )
    const deck = await readPptx(await renderToBuffer(Plain))
    expect(altTexts(deck)).toEqual([])
    expect(notesBySlide(deck)).toEqual([])
    expect(documentLanguage(deck)).toBe('en-US')
  })
})

describe('slide titles', () => {
  it('writes each title to its slide and reads it back', async () => {
    const Titled = defineComponent(
      () => () =>
        h(Presentation, null, () => [
          h(Slide, { title: 'Agenda & goals' }, () => h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'One')),
          h(Slide, null, () => h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'Two')),
          h(Slide, { title: 'Close' }, () => h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'Three')),
        ]),
    )
    const deck = await readPptx(await renderToBuffer(Titled))
    expect(slideTitles(deck)).toEqual([
      { slide: 1, title: 'Agenda & goals' },
      { slide: 2, title: '' },
      { slide: 3, title: 'Close' },
    ])
    const xml = deck.slides[0]!.xml
    expect(xml).toContain('<p:cSld name="Agenda &amp; goals">')
  })

  it('writes no title attribute for an untitled deck', async () => {
    const Untitled = defineComponent(
      () => () => h(Presentation, null, () => h(Slide, null, () => h(Text, { x: 1, y: 1, w: 8, h: 1 }, () => 'Only'))),
    )
    const deck = await readPptx(await renderToBuffer(Untitled))
    expect(slideTitles(deck)).toEqual([{ slide: 1, title: '' }])
    expect(deck.slides[0]!.xml).not.toContain('<p:cSld name=')
  })
})
