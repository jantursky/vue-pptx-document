# Changelog

All notable changes to `vue-pptx-document` are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.12.0] - 2026-12-19

### Added

- `imageFetch` in the write options sets the timeout (10 s by default), the size limit (10 MB) and the request `headers` for pictures that are loaded from a URL.
- `signal` and `onProgress` in the write options. `signal` cancels a write: pending image loads are aborted and the write rejects with the signal's reason. `onProgress` reports `{ done, total }` after each slide. `usePptx` returns a `progress` value from 0 to 1 and cancels the previous run when a new one starts or the component unmounts. `<PptxDownloadButton>` cancels its download when it unmounts or on a new click.
- The `title` prop of `<Slide>` is written to the file as the slide's name (`p:cSld name`), the importer reads it back, and the testing helpers have `slideTitles` to read titles.
- The testing helpers `findObjects` (charts, images, tables and hyperlinks, by kind), `altTexts`, `notesBySlide` and `documentLanguage`.
- `vue-pptx-document render <deck> <out.pptx>` in the CLI writes the .pptx of a deck module's default export, for generating files on a server.
- `showError` on `<PptxDownloadButton>` shows a failed download's message next to the button, in the same `role="alert"`. The `error` slot replaces the message. Without either, the failure is still announced to screen readers but visually hidden, as before.
- `navigable` on `<Preview>`: each slide is a tab stop, and the arrow keys, Page Up, Page Down, Home and End move between slides. Focusing a slide draws it when `lazy` is on.
- A visually hidden status line on `<Preview>` (`role="status"`) reads "N slides ready" when the deck is ready.
- `altText` on `<Shape>` and `<Media>`. In the preview, a described shape is an image with that label, an undescribed shape is hidden from assistive technology, and players are labeled "Video" or "Audio" by default. The file doesn't get these descriptions.
- The preview gives each slide the deck's `lang`, and `dir="rtl"` when the deck is `rtl`. A deck with neither has neither attribute.

### Changed

- The chart code loads on the first slide that has a chart, not with the preview. Slides without charts draw while it loads, and the placeholder keeps their layout. The preview's bundle no longer includes the chart code.
- Size budgets: the main entry's budget is 31 kB gzipped (was 30.5 kB; it measures 30.9 kB), and the preview components' budget is 30 kB (was 29.5 kB; it measures 29.6 kB).

### Fixed

- The types work with Vue 3.5.0 as well as newer 3.5 releases: the generated declarations no longer use a type argument that only newer Vue has.
- A linked picture with no `alt-text` takes its name from the link: the tooltip, else the address.
- The types of `vue-pptx-document/import` and `vue-pptx-document/testing` resolve under `moduleResolution: node` too, through `typesVersions`.

## [1.5.0] - 2026-11-25

### Added

- `loadImage` in the write options loads every picture, background and media cover that isn't a data URI yet, once per distinct source, and resolves to a base64 data URI. It works in Node and in the browser.
- `allowFiles` in the write options. On by default; `allowFiles: false` keeps Node from reading images and media files from the file system.
- The warning code `load-failed`, for an image that can't be loaded and for a file that isn't allowed.
- `href` on `<Shape>`, `<Image>`, `<TableRow>` and `<TableCell>`, the shorthand `<Run>` already has. It also takes `{ slide, tooltip? }` to jump to another slide, by its 1-based number or by the `title` or `section` of the slide; a name resolves to the first slide that has it. A link that matches no slide is dropped with an `unresolved-link` warning, and its object is still written.
- The warning codes `invalid-image` (a data URI with no image data), `empty-chart` (a chart without values, which is skipped) and `off-slide` (an object outside the slide, which is still written).
- `keywords`, `category`, `description` and `lastModifiedBy` on `<Presentation>`, written to the file's document properties. Without `lastModifiedBy`, the author stays the last editor.
- `parsePptx` and `pptxToVue` return `issues`: each warning as `{ code, message, slide? }`, one for each distinct code, message and slide. `warnings` is unchanged, a list of the distinct messages. The importer's codes are `import-fill`, `import-shape`, `import-media`, `import-chart`, `import-object` and `import-picture`.
- The importer reads a jump to another slide as `href` with `{ slide }`, and writes it that way in the generated component, so a deck with slide links round-trips. It reads `keywords`, `category`, `description` and the last editor back too.
- The CLI prints the slide number in front of a warning that has one: `warning: slide 2: …`.

### Changed

- The `WarningCode` union grows. It is open: a `switch` over it needs a `default` branch.
- The main entry grows to 29.6 kB gzipped with the slide links, the warning checks and the document properties (budget raised from 29 to 30 kB; the preview components' budget from 28 to 29 kB).
- In Node, images are loaded before PptxGenJS writes the file. An image that fails is left out with a `load-failed` warning instead of rejecting the render; `strict: true` still rejects. A JPEG or GIF background given as a data URI is stored with its own file extension instead of `.png`.
- The main entry grows to 28.7 kB gzipped with the image loading (budget raised from 28 to 29 kB; the preview components' budget from 27 to 28 kB).

### Security

- In Node, http(s) image URLs are fetched with a 10 second timeout, a 10 MB cap, redirects followed and the status and `image/*` content type checked, so an error page is no longer embedded as a picture. Plain `http:` URLs now load too. A deck built from untrusted input should pass `allowFiles: false`, so a `src` such as `/etc/passwd` is never read, and a `loadImage` that only fetches from trusted hosts.

## [1.4.0] - 2026-11-15

### Added

- `vue-pptx-document/testing`: `readPptx()` reads a generated .pptx back into the deck model plus each slide's XML, texts and notes, `findText()` finds the slides that hold a text, and `toOutline()` writes a stable outline for snapshot tests. It works in Node without a DOM.
- A guide, "Testing your decks", and a reference page for the new entry.

### Changed

- CI runs the unit tests and the pack test on Node 20.19, 22 and 24, and the pack test on Windows and macOS as well as Linux. It adds a dependency review for pull requests and a CodeQL scan.
- The branch-coverage gate rises from 78 to 80, and the debounce tests use fake timers.
- The size of the testing entry is 9.6 kB gzipped with the importer chunk it shares (budget 10 kB). The size of the main entry is unchanged.
- The demo's scroll to the tabs respects `prefers-reduced-motion`, and the accessibility guide says the download button's failure message is visually hidden.

## [1.3.0] - 2026-11-06

### Added

- `lang` on `<Presentation>` sets the default language of every text run without its own.
- `headerRows` on `<Table>` flags the header row in the file (`firstRow`) and renders `<th scope="col">` in the preview. The importer reads the flag back.
- `decorative` on `<Image>`, and `altText` on `<Chart>` in the component types. The importer reads an empty image description back as `decorative`.
- `title` on `<Slide>` names the slide for screen readers in the preview: "Slide 4: Revenue".
- Charts in the preview have a label with their title and type and a visually hidden data table.
- `<PptxDownloadButton>` announces "Preparing presentation…" and "Presentation downloaded" through a polite live region (`preparingText`, `doneText`), and shows a failure as a `role="alert"`.
- A guide, "Accessible presentations".

### Changed

- Images without `altText` get an empty description in the file instead of their path or data, and the preview hides them from assistive technology.
- `<Preview>` captions read "Slide 4 of 12" instead of "4 / 12".
- `<PptxDownloadButton>` renders its button followed by two hidden status elements; attributes still land on the button.
- The library's own size is 27.3 kB gzipped (budget 28 kB).

## [1.2.0] - 2026-11-06

### Added

- `<Preview>` draws only the slides near the viewport by default; the others are empty boxes with the slide's aspect ratio. Pass `:lazy="false"` to draw every slide at once. The browser's `beforeprint` event draws the rest.
- `<SlidePreview>` also takes `slide`, `masters`, `layout` and `theme` in place of `model`, and is not drawn again while those objects stay the same.
- `bun run bench` times resolving, laying out and previewing a 100-slide deck.
- A size budget for the preview components (27 kB gzipped). The library's own budget is 28 kB (was 26 kB); it measures 26 kB with this release.

### Changed

- `useSlides()` keeps the previous slide, master and layout objects whenever their content is unchanged, so `model.slides[i] === previous.slides[i]` for slides an update did not touch. `<Preview>` redraws only the slides that changed.
- Text measurement caches widths per font and word, and sets the canvas font only when it changes. The Node estimate uses a lookup table. Web fonts finishing to load clear the cache and measure again.

## [1.1.3] - 2026-10-24

### Changed

- The package README opens with what the library is: a Vue PowerPoint library that creates PowerPoint files from Vue 3 components.

## [1.1.2] - 2026-10-24

### Fixed

- The `vue-pptx-document` command's path in `package.json` no longer triggers npm's "script name was invalid and removed" warning on publish.

## [1.1.1] - 2026-10-24

### Changed

- The README on npm shows the demo screenshots and the new logo.

## [1.1.0] - 2026-10-23

### Added

- Diagnostics: every warning is `{ code, message, slide, object }` and goes to an `onWarn` option, which `pptx()`, the render functions, `usePptx`, `useSlides` and `<Preview @warn>` take. `strict: true` rejects the render on the first warning instead.
- `usePptx` and `useSlides` return the latest render's `warnings`.
- Errors name the slide and component they come from, including images PptxGenJS can't read, such as `ENOENT … (slide 3, <Image>)`.
- In development builds, a prop a component doesn't know warns with code `unknown-prop` and suggests the closest name (`fontsize` → `fontSize`). Bundlers drop the check from production builds.
- `props` is typed from the presentation component in `pptx()`, the render functions, the composables and `<Preview :document-props>`, and is required when the deck has required props.
- `<Chart>` props are typed from PptxGenJS's chart options.

### Changed

- Warnings are logged once per message for each render, instead of once per process, so a server that renders many decks sees them every time.
- Warning messages name components as written (`<Slide>`, `<TableRow>`) instead of their internal node types.
- `<Chart>` props no longer accept keys outside PptxGenJS's chart options. PptxGenJS ignored those keys anyway.
- The library's own size budget is 26 kB gzipped (was 24 kB); it measures 25 kB with this release.

### Fixed

- `transparent` and the alpha of an eight-digit hex color now become `transparency` instead of an opaque color. `transparent` used to write white.
- Every CSS color name is known (`lightgray`, `tomato`, `rebeccapurple`, ...). Unknown color values are dropped with a warning instead of being written into the file, where PowerPoint asked to repair it.
- An `<Image>` without a `src` is skipped with a warning instead of reaching PptxGenJS with an empty path.

## [1.0.0] - 2026-10-23

### Added

- A Vue 3 custom renderer that turns `<Presentation>`, `<Slide>`, `<Master>`, `<Placeholder>`, `<Notes>`, `<Text>`, `<Paragraph>`, `<Run>`, `<Br>`, `<Shape>`, `<Image>`, `<Media>`, `<Chart>`, `<Table>`, `<TableRow>`, `<TableCell>` and `<View>` into a .pptx written by PptxGenJS 4.
- Absolute positions by default: numbers are inches, strings take `%`, `in`, `cm`, `mm`, `pt`, `px` or `emu`. Text and tables without a height get one measured from their content.
- Flexbox through Yoga in `<View>` and `<Slide layout="flex">`, mixed freely with absolute objects; `position: 'absolute'` children inside flex containers.
- Every PptxGenJS chart type, including combo charts with a secondary axis.
- `<Preview>` and `<SlidePreview>`: an HTML and SVG rendering of the resolved slides, with text, preset shapes, pictures, tables, charts, masters, placeholders, backgrounds, slide numbers and notes.
- `<PptxDownloadButton>`, `usePptx()`, `useSlides()`, `pptx()`, `renderToBuffer()`, `renderToBlob()`, `renderToModel()` and `downloadPptx()`, in the browser, in workers and in Node.
- `vue-pptx-document/import`: `pptxToVue()`, `parsePptx()` and `modelToVue()` read a .pptx (runs, bullets, shapes, groups, pictures, tables, charts, theme colors, backgrounds, layouts and masters, sections, notes, slide numbers) and write a Vue component that renders it.
- A `vue-pptx-document import deck.pptx -o Deck.vue` command line.

[Unreleased]: https://github.com/jantursky/vue-pptx-document/compare/1.12.0...HEAD
[1.12.0]: https://github.com/jantursky/vue-pptx-document/compare/1.5.0...1.12.0
[1.5.0]: https://github.com/jantursky/vue-pptx-document/compare/1.4.0...1.5.0
[1.4.0]: https://github.com/jantursky/vue-pptx-document/compare/1.3.0...1.4.0
[1.3.0]: https://github.com/jantursky/vue-pptx-document/compare/1.2.0...1.3.0
[1.2.0]: https://github.com/jantursky/vue-pptx-document/compare/1.1.3...1.2.0
[1.1.3]: https://github.com/jantursky/vue-pptx-document/compare/1.1.2...1.1.3
[1.1.2]: https://github.com/jantursky/vue-pptx-document/compare/1.1.1...1.1.2
[1.1.1]: https://github.com/jantursky/vue-pptx-document/compare/1.1.0...1.1.1
[1.1.0]: https://github.com/jantursky/vue-pptx-document/compare/1.0.0...1.1.0
[1.0.0]: https://github.com/jantursky/vue-pptx-document/releases/tag/1.0.0
