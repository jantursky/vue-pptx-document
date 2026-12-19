// Checks packages/vue-pptx-document/CHANGELOG.md for a release tag or a pull request. No dependencies.
//   node scripts/changelog-check.js --release 1.6.0
//   node scripts/changelog-check.js --pull-request <base sha>   (labels in the LABELS env, comma separated)
// A pull request that changes the library's source needs an entry under [Unreleased], or the skip-changelog label.
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { resolve } from 'node:path'

const CHANGELOG = resolve(import.meta.dirname, '../packages/vue-pptx-document/CHANGELOG.md')
const SOURCE = 'packages/vue-pptx-document/src'

/** The sections (`## [x]`, with their entry lines) and the link definitions (`[x]: url`) of a changelog. */
export const parse = (text) => {
  const sections = new Map()
  const links = new Map()
  let current
  for (const line of text.split('\n')) {
    const heading = /^## \[([^\]]+)\]/.exec(line)
    const link = /^\[([^\]]+)\]: (\S+)/.exec(line)
    if (heading) {
      current = heading[1]
      sections.set(current, [])
    } else if (link) {
      links.set(link[1], link[2])
      current = undefined
    } else if (current !== undefined && /^- /.test(line)) {
      sections.get(current).push(line)
    }
  }
  return { sections, links }
}

/** Problems with the changelog for a release tag. Empty when it is ready to publish. */
export const releaseProblems = (text, version) => {
  const { sections, links } = parse(text)
  const problems = []
  if (!sections.has(version)) problems.push(`CHANGELOG.md has no section for ${version}`)
  else if (sections.get(version).length === 0) problems.push(`The ${version} section of CHANGELOG.md has no entries`)
  if (!sections.has('Unreleased')) problems.push('CHANGELOG.md has no [Unreleased] section')
  else if (sections.get('Unreleased').length > 0)
    problems.push('[Unreleased] still has entries: move them into the release section')
  if (!links.has(version)) problems.push(`CHANGELOG.md has no compare link for [${version}]`)
  const unreleased = links.get('Unreleased')
  if (!unreleased?.endsWith(`/compare/${version}...HEAD`))
    problems.push(`The [Unreleased] link must compare ${version}...HEAD, found ${unreleased ?? 'none'}`)
  return problems
}

/** Problems with a pull request: source changed, no entry under [Unreleased] and no skip label. */
export const pullRequestProblems = ({ text, changedFiles, labels }) => {
  if (!changedFiles.some((file) => file.startsWith(`${SOURCE}/`))) return []
  if (labels.includes('skip-changelog')) return []
  const { sections } = parse(text)
  if ((sections.get('Unreleased') ?? []).length > 0) return []
  return [
    'The library source changed but [Unreleased] in CHANGELOG.md has no entry. Add one, or add the skip-changelog label.',
  ]
}

const main = () => {
  const [mode, value] = process.argv.slice(2)
  const text = readFileSync(CHANGELOG, 'utf8')
  let problems
  if (mode === '--release' && value) {
    problems = releaseProblems(text, value)
  } else if (mode === '--pull-request' && value) {
    const changedFiles = execFileSync('git', ['diff', '--name-only', `${value}...HEAD`], { encoding: 'utf8' })
      .split('\n')
      .filter(Boolean)
    const labels = (process.env.LABELS ?? '').split(',').map((label) => label.trim())
    problems = pullRequestProblems({ text, changedFiles, labels })
  } else {
    console.error('Usage: changelog-check.js --release <version> | --pull-request <base sha>')
    process.exit(2)
  }
  for (const problem of problems) console.error(`changelog: ${problem}`)
  if (problems.length > 0) process.exit(1)
  console.log('changelog: ok')
}

if (process.argv[1] === fileURLToPath(import.meta.url)) main()
