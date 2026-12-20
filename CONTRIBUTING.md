# Contributing

Thanks for helping. Bug reports, docs fixes and pull requests are all welcome.

## Before you start

- For anything bigger than a small fix, open an issue first so we can agree on the approach.
- If a file opens wrong in PowerPoint, try the same options with PptxGenJS directly (`pptx(Deck).toPptxGenJS()` gives you its presentation object). If it fails there too, the bug belongs [upstream](https://github.com/gitbrent/PptxGenJS/issues).
- If only the preview looks wrong, compare with the file in PowerPoint or Keynote: the file is the reference, the preview approximates it.

## Setup

You need [Bun](https://bun.sh) 1.3+ and Node.js 22.19+ (the version is in `.node-version`).

```sh
bun install
bunx playwright install chromium firefox webkit   # once, for the browser and e2e tests
bun run dev                                       # demo app, reading the library's source
```

## Where things live

| path                                                  |                                                                                                     |
| ----------------------------------------------------- | --------------------------------------------------------------------------------------------------- |
| `packages/vue-pptx-document/src/core`                 | The Vue renderer, the snapshot, layout (absolute and Yoga flex), the model, the PptxGenJS writer.   |
| `packages/vue-pptx-document/src/components`           | Primitives, `Preview`, `SlidePreview`, `PptxDownloadButton`.                                        |
| `packages/vue-pptx-document/src/preview`              | The HTML and SVG renderer behind the preview: text, preset shapes, tables, charts.                  |
| `packages/vue-pptx-document/src/import`, `src/cli.ts` | The .pptx reader, the Vue code writer and the command line.                                         |
| `packages/vue-pptx-document/src/testing`              | `readPptx`, `findText` and `toOutline`, the `vue-pptx-document/testing` helpers.                    |
| `packages/vue-pptx-document/test`                     | Unit tests (Node + happy-dom) and `test/browser` (real engines).                                    |
| `apps/example`                                        | The demo, its Playwright e2e tests in `e2e/`, and `src/typecheck` with the README and docs samples. |
| `apps/docs`                                           | The Blume docs site. Live examples come from `apps/example/src/examples/*Example.vue`.              |

## Checks

```sh
bun run check          # samples in sync, format, lint, typecheck, unit tests with coverage
bun run test:browser   # writing and measuring in Chromium, Firefox and WebKit
bun run test:e2e       # builds the demo and drives it with Playwright
bun run build          # fails over the size budgets in .size-limit.json
bun run lint:package && bun run test:pack   # after build: publint, types, install the tarball, run the CLI
bun run --filter vue-pptx-document api:check # after build: the public API matches etc/*.api.md
bun run bench          # after build: times resolve, layout and preview of a 100-slide deck
node --test scripts/changelog-check.test.js  # the changelog check's own tests
```

CI runs all of them on every pull request, and also:

- the unit tests, the typecheck and the pack test on Node 20.19 (the oldest `engines.node`), 22 and 24, with Vue 3.5.0 and, on Node 22, the latest Vue,
- the pack test, including the CLI, on Linux, Windows and macOS,
- the unit tests on Windows and macOS, and the pack test's type check, which reads the types under `moduleResolution: node`,
- the Bun smoke test: the packed library installed and run with Bun,
- the browser tests in Chromium, Firefox and WebKit, retried once for a timing race,
- the changelog check on a pull request that changes `packages/vue-pptx-document/src`,
- the bench job, which fails only when a phase is over its coarse ceiling,
- `dependency-review` on pull requests and CodeQL weekly, on pull requests and on `main`.

## Public API

`packages/vue-pptx-document/etc/index.api.md` and `etc/import.api.md` are the reports of the public API: every export and its types, generated from the built declarations. CI fails until they match. When you add, remove or change an export or a prop type on purpose:

```sh
bun run build && bun run --filter vue-pptx-document api:update   # regenerates both reports
```

Commit the report with the change. Its diff in the pull request is the review of the API change. `api:check` prints that diff when it fails.

The round-trip test (`packages/vue-pptx-document/test/roundtrip.test.ts`) renders each demo and docs example deck, reads it back with the importer and compares it to the model it came from. When you add an example deck, add it to the list there.

## Performance

`bun run bench` prints timings for a 100-slide report deck (a title, a paragraph, a table and a chart on each slide). The bench job in CI runs `bench --ci`: it writes the timings to the job summary and fails only when a phase is over its ceiling in `scripts/bench.js`. The ceilings are coarse, so normal runner variation passes and a several-times slowdown fails. On an Apple-silicon laptop with Node 24, the medians of five runs are:

| step                                          | time (ms) | ceiling (ms) |
| --------------------------------------------- | --------- | ------------ |
| resolve, absolute layout, cold cache          | 30        | 200          |
| resolve, absolute layout, warm cache          | 20        | 150          |
| layout, flex with Yoga, cold cache            | 50        | 350          |
| layout, flex with Yoga, warm cache            | 21        | 200          |
| preview, 100 slides as HTML (server-rendered) | 28        | 170          |

Run it before and after a change to `src/core/measure.ts`, `resolve.ts` or the preview components. The ceilings are about twice the first GitHub runner run, which was three to four times slower than the laptop. Re-measure them on the runner (five runs, median) and set them again.

## Releases

1. On `main`, move the `[Unreleased]` entries into a new `## [x.y.z] - date` section of `packages/vue-pptx-document/CHANGELOG.md`, leave `[Unreleased]` empty, and set the links at the bottom: `[Unreleased]` compares `x.y.z...HEAD`, and `[x.y.z]` compares the previous version to `x.y.z`.
2. Set the same version in `packages/vue-pptx-document/package.json`, and merge through a pull request.
3. Wait for CI to pass on that commit, then tag it with `x.y.z` (or `vx.y.z`) and push the tag.

The release workflow refuses to publish a tag whose commit is not on `main` or has no successful CI run, and a tag whose changelog has no section for the version, entries still under `[Unreleased]`, or stale compare links. To release a tag pushed earlier, run the workflow by hand with `workflow_dispatch`. `nuxt-vue-pptx` has its own changelog (`packages/nuxt-vue-pptx/CHANGELOG.md`) and its own tags. Tag the version as `nuxt-x.y.z`; `.github/workflows/release-nuxt.yml` checks the package version and its changelog section, then publishes it. Its peer range on `vue-pptx-document` must name the version it was tested with.

A pull request that changes the library's source needs an entry under `[Unreleased]`, or the `skip-changelog` label when the change is invisible to users, such as CI or tooling only.

## Conventions

- TypeScript strict, `<script setup>` in components, Prettier formatting (`bun run format`).
- Every behavior change comes with a test. Unit tests write real .pptx files; `test/fixtures.ts` has helpers to unzip them and read the slide XML back.
- Code samples in `packages/vue-pptx-document/README.md` and `apps/docs/docs/getting-started.mdx` are type-checked. After editing them, run `bun run sync:samples`.
- Add a line under `## [Unreleased]` in `packages/vue-pptx-document/CHANGELOG.md` for anything users will notice. CI checks this for a pull request that changes the library's source (`scripts/changelog-check.js`).
- Breaking changes need a new major version and an entry under **Changed**.

## License

By contributing you agree that your contributions are licensed under the MIT license.
