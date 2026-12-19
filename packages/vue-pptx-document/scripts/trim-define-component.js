// vue-tsc writes `DefineComponent<…>` with the element type argument (20 type arguments, the last `any`)
// that Vue 3.5.0 doesn't have, so consumers on 3.5.0 get "requires between 0 and 19 type arguments".
// Vue's own default for that argument is `any`, so dropping a trailing `any` changes nothing on newer Vue.
// Run after the build: node scripts/trim-define-component.js [dist dir]
import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

/** Splits the top-level type arguments that start at `open` (the index of `<`). Returns their ranges. */
const typeArguments = (text, open) => {
  const ranges = []
  let depth = 0
  let start = open + 1
  for (let i = open; i < text.length; i++) {
    const c = text[i]
    if (c === '=' && text[i + 1] === '>') {
      i++
      continue
    }
    if ('<({['.includes(c)) depth++
    else if ('>)}]'.includes(c)) {
      depth--
      if (depth === 0) {
        ranges.push([start, i])
        return ranges
      }
    } else if (c === ',' && depth === 1) {
      ranges.push([start, i])
      start = i + 1
    }
  }
  return undefined
}

/** Removes a trailing `any` from every DefineComponent<…> that has exactly 20 type arguments. */
export const trimDefineComponent = (text) => {
  let out = text
  let from = 0
  for (;;) {
    const at = out.indexOf('DefineComponent<', from)
    if (at === -1) return out
    const open = at + 'DefineComponent'.length
    const ranges = typeArguments(out, open)
    if (ranges && ranges.length === 20) {
      const [last, end] = ranges[19]
      if (out.slice(last, end).trim() === 'any') {
        const comma = out.lastIndexOf(',', last - 1)
        out = out.slice(0, comma) + out.slice(end)
      }
    }
    from = at + 1
  }
}

const walk = (dir) =>
  readdirSync(dir).flatMap((name) => {
    const path = join(dir, name)
    return statSync(path).isDirectory() ? walk(path) : path.endsWith('.d.ts') ? [path] : []
  })

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const dist = resolve(process.argv[2] ?? join(import.meta.dirname, '../dist'))
  for (const file of walk(dist)) {
    const text = readFileSync(file, 'utf8')
    const next = trimDefineComponent(text)
    if (next !== text) writeFileSync(file, next)
  }
}
