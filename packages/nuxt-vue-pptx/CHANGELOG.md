# Changelog

All notable changes to `nuxt-vue-pptx` are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.0.0] - 2026-12-20

### Added

- Nuxt 4 module `nuxt-vue-pptx`. It registers `<Preview>`, `<SlidePreview>` and `<PptxDownloadButton>` as client-only components, and auto-imports `usePptx` and `useSlides`, from `vue-pptx-document`. The `prefix` option adds a prefix to the component names.
- A server-side render route works with `renderToBuffer` from `vue-pptx-document` in a Nitro route. The module's test builds a fixture app and checks the server-rendered page and the route.

[Unreleased]: https://github.com/jantursky/vue-pptx-document/compare/nuxt-1.0.0...HEAD
[1.0.0]: https://github.com/jantursky/vue-pptx-document/releases/tag/nuxt-1.0.0
