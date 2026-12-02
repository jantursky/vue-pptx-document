# GEO research: ranked findings

Summary of `docs/geo-research/*.md`. Newest run first. Effort: S = copy or config edit, M = small feature plus tests, L = new data set or mode needing outside verification.

| Rank | Page                                                | Finding                                                                                                                   | Class       | Effort | Why now                                                                                                                                                   |
| ---- | --------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------- | ----------- | ------ | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 1    | docs home, npm README intro (`vue-pptx-generation`) | Lead with "Vue PowerPoint library: generate .pptx from Vue 3 components in the browser or Node", in the words engines use | copy        | S      | Claude and Mistral named us `#1` on the Vue + PPTX queries, quoting our current intro; the rest of the prompts had no mention                             |
| 2    | docs home (`vue-pptx-generation`)                   | Repeat "runs in the browser, no server needed" and "Node too" on the home page, not only on getting-started               | copy        | S      | Client-side queries (Perplexity P11, P19) cited PptxGenJS, dom-to-pptx and other tools; our claim is in the package README, not verified on the docs home |
| 3    | getting-started (`vue-pptx-generation`)             | One paragraph: we write Vue components, PptxGenJS writes the file                                                         | copy        | S      | Engines read the PptxGenJS quick start for "PptxGenJS vs python-pptx" answers; we are absent there                                                        |
| 4    | demo host (not indexed)                             | `robots.txt`, `sitemap.xml`, `llms.txt` return 404 on `vue-pptx-document.vercel.app`                                      | config      | S      | Left unchanged per user (answer 6, "Ok"); revisit only if the demo should be indexed                                                                      |
| 5    | Mistral prompts 10–30                               | 21 prompts still unrun (free-plan limit, ~3 h window)                                                                     | measurement | —      | Needed before judging any copy change; optional                                                                                                           |

Skipped with reason:

- **HTML/DOM → slides (like `dom-to-pptx`)**: conflicts with the product (slides come from Vue components); large effort.
- **Commercial SDK comparisons (Aspose, Syncfusion)**: not verifiable from our side; thin content.
- **`vue-pptx` (similar name) disambiguation**: not verified on our pages; check first, revisit if the other package gains traffic.

Re-run: after copy changes ship, repeat the affected prompts (1, 3, 5, 10, 11, 18, 19, 26, 27 in `docs/GEO_PROMPTS.md`) on the same engines and accounts. One answer is a sample, not a ranking.
