# Vue PowerPoint generation (`vue-pptx-generation`)

**Date:** 2026-10-24 · **Our pages:** https://vue-pptx-document-docs.vercel.app/getting-started, https://vue-pptx-document-docs.vercel.app/ (README on GitHub and npm)
**Indexed for Google:** not checked (no GSC property for `*.vercel.app`) · **Bing AI citations (30 d):** not checked (no Bing access)

## Queries

Run in `docs/GEO_PROMPTS.md`, 2026-10-24. Prompt numbers refer to that file.

| Engine     | Language | Query                                                                          | Result                                                      |
| ---------- | -------- | ------------------------------------------------------------------------------ | ----------------------------------------------------------- |
| Claude     | en       | P5 Which library renders Vue components to a .pptx file with flexbox layout?   | Named us `#1`, cited our GitHub repo                        |
| Mistral    | en       | P3 Is there a Vue component library for building PowerPoint slides?            | Named us `#1`, cited our GitHub repo                        |
| Mistral    | en       | P5 Which library renders Vue components to a .pptx file with flexbox layout?   | Named us `#1`, cited our GitHub repo                        |
| ChatGPT    | en       | P10 How do I generate PowerPoint slides with Vue and PptxGenJS?                | No mention; answer uses PptxGenJS directly                  |
| Perplexity | en       | P27 Which libraries convert HTML or Vue components into PowerPoint slides?     | No mention; cited PptxGenJS docs, dom-to-pptx, html-to-pptx |
| Perplexity | en       | P11 Which client-side PowerPoint export library works with React or Vue?       | No mention; cited PptxGenJS, Syncfusion, dom-to-pptx        |
| Gemini     | en       | P13 Is there an open source tool that converts a PPTX file to a Vue component? | No mention                                                  |

## Pages examined

| #   | Engine(s)                      | URL                                                                           | What it is                                                                                 |
| --- | ------------------------------ | ----------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| 1   | Perplexity (P11, P27), ChatGPT | https://gitbrent.github.io/PptxGenJS/docs/quick-start.html                    | Base library quick start (Node and browser). No Vue, no flex layout, no charts on the page |
| 2   | Perplexity (P27), Claude       | https://github.com/atharva9167j/dom-to-pptx                                   | Client-side HTML/DOM → editable slides, React/Vue/Svelte/vanilla, CDN script and CLI       |
| 3   | Perplexity (P11)               | https://www.syncfusion.com/document-sdk/javascript-powerpoint-library         | Commercial SDK, not Vue-specific                                                           |
| 4   | Perplexity (P13)               | https://apryse.com/blog/webviewer/how-view-pptx-documents-in-vue              | Commercial viewer blog, view not generate                                                  |
| 5   | Claude (P5)                    | https://github.com/jantursky/vue-pptx-document                                | Our repo, cited for the Vue + flexbox query                                                |
| 6   | Mistral (P5)                   | https://github.com/jantursky/vue-pptx-document/releases/tag/1.1.0             | Our release, cited                                                                         |
| 7   | Mistral (P3)                   | https://github.com/ChristopherVR/pptx-viewer/blob/main/packages/vue/README.md | Viewer package. Fetch returned 404 for this URL (could not read; not used as evidence)     |

## Our page today

- **Docs home and getting-started** state the install (`npm install vue-pptx-document`), Vue 3.5+ and Node 20.19+, ESM only, the 16:9 layout (10 × 5.625 in), `<Preview>` as HTML/SVG, and `renderToBuffer()` for Node. A live example is on the page.
- **Missing from the static text that engines look for:** no direct sentence that says "Vue PowerPoint generator/library", no "works in the browser without uploading" statement on the docs home, no mention of HTML/CSS input (we do not claim that; see skip below), no comparison with PptxGenJS (we build on it, but the page does not say so in the first screen).
- **Schema and structure:** not checked in this pass (only the `<title>` and one JSON-LD block on `/getting-started` were seen earlier).
- **npm keywords** (from `packages/vue-pptx-document/package.json`): `vue`, `vue3`, `pptx`, `powerpoint`, `pptxgenjs`, `slides`, `presentation`, `renderer`, `yoga`, `flexbox`. Already cover the query terms. No change needed for keywords.

## Findings

| #   | Class    | Finding                                                                                                                                                                                       | Source page                                                                               | Reason / verification                                                                                                                                                                                                    |
| --- | -------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| 1   | copy     | Put "Vue PowerPoint library: generate .pptx from Vue 3 components in the browser or Node" in the first paragraph of the docs home and the npm README intro, using the same words engines use. | Claude P5, Mistral P3/P5 (they quoted our own intro)                                      | Our current intro ("Create PowerPoint files with Vue 3 components") is the phrase engines repeated; wording change must keep the brand at the start. Verified against our own README text, not against competitor prose. |
| 2   | copy     | State "runs in the browser, no server needed" and "Node too" on the docs home, not only on getting-started.                                                                                   | Perplexity P11 (cited PptxGenJS and dom-to-pptx), P19 (cited ipiii.com and vibeslide.app) | The package README says "in the browser, in workers and in Node" (quoted in Claude's answer). I did not verify the docs home text for that claim.                                                                        |
| 3   | copy     | Add a short "How it differs from PptxGenJS" section to getting-started: we write Vue components, PptxGenJS writes the file.                                                                   | ChatGPT P18, Perplexity P18                                                               | PptxGenJS quick start (`gitbrent.github.io`) is the page engines read for "PptxGenJS vs python-pptx"; our page does not mention PptxGenJS as the base. Our own README says it.                                           |
| 4   | function | Create slides from HTML/DOM (like `dom-to-pptx`).                                                                                                                                             | Perplexity P27, P11; dom-to-pptx README                                                   | **skip.** Conflicts with the product: slides come from Vue components, not from screenshots or DOM. Also large effort (layout mapping from CSS).                                                                         |
| 5   | skip     | Add more PowerPoint competitor comparisons (Aspose, Syncfusion) to the docs.                                                                                                                  | Perplexity P24, P11                                                                       | **skip.** Commercial SDK comparisons are not verifiable from our side without pricing research; would be thin content.                                                                                                   |
| 6   | skip     | Add a disambiguation line about the similar name `vue-pptx` (a different project).                                                                                                            | Claude P5 warned about it in its answer                                                   | **skip for now.** I did not verify whether our pages already have such a line. Check first; revisit if `vue-pptx` gets more traffic.                                                                                     |

## Recommendation

Start with finding 1 and 2 (copy on the docs home and npm README intro). Both are S effort, cover the prompts where Claude and Mistral already name us, and cannot break anything. Finding 3 is also S and targets the PptxGenJS comparison queries where we are absent. Do not build finding 4.

Caveat: this is one run: 30 prompts each on ChatGPT, Perplexity, Gemini and Claude, plus 9 on Mistral. Hits: Claude 1/30, Mistral 2/9. The copy changes are a hypothesis to re-measure with the same prompt set after shipping, not a proven fix.
