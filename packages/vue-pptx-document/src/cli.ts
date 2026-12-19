import { existsSync } from 'node:fs'
import { readFile, writeFile } from 'node:fs/promises'
import { basename, resolve } from 'node:path'
import { parseArgs } from 'node:util'
import { pathToFileURL } from 'node:url'

import { renderToBuffer } from './core/pptx'
import { pptxToVue } from './import'

const HELP = `Usage: vue-pptx-document import <file.pptx> [options]
       vue-pptx-document render <deck.js|deck.ts> <out.pptx>

import   Writes a Vue component that renders the slides of a PowerPoint file.
render   Writes the .pptx of a deck. The module's default export is the presentation
         component. A .vue file must be compiled first, for example by your build.

Options:
  -o, --out <file>      Write the component here (default: print it)
      --no-images       Refer to pictures as media/<name> instead of embedding them
      --no-master       Skip the shapes slides inherit from their layout and master
      --from <module>   Import the components from this module (default: vue-pptx-document)
  -h, --help            Show this help
`

/** Loads a deck module and renders its default export to a .pptx file. */
const render = async (file: string, out: string): Promise<void> => {
  const path = resolve(file)
  if (!existsSync(path)) throw new Error(`The deck module "${file}" doesn't exist.`)
  if (path.endsWith('.vue')) throw new Error(`"${file}" is a .vue file. Compile it first, then render the module.`)
  const module = (await import(pathToFileURL(path).href)) as { default?: unknown }
  if (!module.default) throw new Error(`"${file}" has no default export. Export the presentation component.`)
  const bytes = await renderToBuffer(module.default as Parameters<typeof renderToBuffer>[0])
  await writeFile(out, bytes)
  process.stderr.write(`${basename(file)}: written to ${out}\n`)
}

const main = async (): Promise<number> => {
  const { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      out: { type: 'string', short: 'o' },
      'no-images': { type: 'boolean', default: false },
      'no-master': { type: 'boolean', default: false },
      from: { type: 'string' },
      help: { type: 'boolean', short: 'h', default: false },
    },
  })
  const [command, file, out] = positionals
  if (values.help) {
    process.stdout.write(HELP)
    return 0
  }
  if (command === 'render' && file && out) {
    await render(file, out)
    return 0
  }
  if (command !== 'import' || !file) {
    process.stdout.write(HELP)
    return 1
  }
  const { code, issues, model } = await pptxToVue(await readFile(file), {
    embedImages: !values['no-images'],
    masterShapes: !values['no-master'],
    ...(values.from ? { importFrom: values.from } : {}),
  })
  for (const issue of issues) {
    const where = issue.slide === undefined ? '' : `slide ${issue.slide}: `
    process.stderr.write(`warning: ${where}${issue.message}\n`)
  }
  if (values.out) {
    await writeFile(values.out, code)
    process.stderr.write(`${basename(file)}: ${model.slides.length} slides written to ${values.out}\n`)
  } else process.stdout.write(code)
  return 0
}

main().then(
  (code) => {
    process.exitCode = code
  },
  (error: unknown) => {
    process.stderr.write(`${error instanceof Error ? error.message : String(error)}\n`)
    process.exitCode = 1
  },
)
