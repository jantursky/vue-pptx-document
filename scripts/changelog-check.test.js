// node --test scripts/changelog-check.test.js
import assert from 'node:assert/strict'
import { describe, it } from 'node:test'

import { pullRequestProblems, releaseProblems } from './changelog-check.js'

const BASE = 'https://github.com/acme/lib'
const ready = `# Changelog

## [Unreleased]

## [1.5.0] - 2026-11-25

### Added

- A feature.

[Unreleased]: ${BASE}/compare/1.5.0...HEAD
[1.5.0]: ${BASE}/compare/1.4.0...1.5.0
[1.4.0]: ${BASE}/releases/tag/1.4.0
`

describe('release checks', () => {
  it('passes a ready changelog', () => {
    assert.deepEqual(releaseProblems(ready, '1.5.0'), [])
  })

  it('fails when the version has no section', () => {
    assert.match(releaseProblems(ready, '1.6.0').join('\n'), /no section for 1\.6\.0/)
  })

  it('fails when the version section is empty', () => {
    const empty = ready.replace('- A feature.\n', '')
    assert.match(releaseProblems(empty, '1.5.0').join('\n'), /no entries/)
  })

  it('fails when [Unreleased] still has entries', () => {
    const pending = ready.replace('## [Unreleased]\n', '## [Unreleased]\n\n- Not moved yet.\n')
    assert.match(releaseProblems(pending, '1.5.0').join('\n'), /still has entries/)
  })

  it('fails on stale links on release', () => {
    const stale = ready.replace('compare/1.5.0...HEAD', 'compare/1.4.0...HEAD')
    assert.match(releaseProblems(stale, '1.5.0').join('\n'), /must compare 1\.5\.0\.\.\.HEAD/)
  })

  it('fails when the version has no compare link', () => {
    const noLink = ready.replace('[1.5.0]: ', '[x]: ')
    assert.match(releaseProblems(noLink, '1.5.0').join('\n'), /no compare link for \[1\.5\.0\]/)
  })
})

describe('pull request checks', () => {
  const withEntry = ready.replace('## [Unreleased]\n', '## [Unreleased]\n\n- Fixed a bug.\n')

  it('ignores changes outside the library source', () => {
    assert.deepEqual(pullRequestProblems({ text: ready, changedFiles: ['README.md'], labels: [] }), [])
  })

  it('fails a source change with an empty [Unreleased]: Entry missing', () => {
    const problems = pullRequestProblems({
      text: ready,
      changedFiles: ['packages/vue-pptx-document/src/core/write.ts'],
      labels: [],
    })
    assert.match(problems.join('\n'), /has no entry.*skip-changelog/)
  })

  it('passes a source change with an entry', () => {
    assert.deepEqual(
      pullRequestProblems({ text: withEntry, changedFiles: ['packages/vue-pptx-document/src/index.ts'], labels: [] }),
      [],
    )
  })

  it('passes a source change with the skip-changelog label', () => {
    assert.deepEqual(
      pullRequestProblems({
        text: ready,
        changedFiles: ['packages/vue-pptx-document/src/index.ts'],
        labels: ['skip-changelog'],
      }),
      [],
    )
  })
})
