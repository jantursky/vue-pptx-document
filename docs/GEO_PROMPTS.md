# GEO prompt set

Fixed questions asked of AI answer engines to see whether vue-pptx-document is mentioned or cited.
Never name the library in a prompt. Ask in a fresh chat, unpersonalized where possible (temporary chat), and re-run the same set monthly.

Record per run: **M** = brand mentioned, **M\*** = a different project with the bare name, **C** `<path>` = own URL cited (write the path), **#n** = position among recommendations, **–** = absent; otherwise why it did not run.

Brand regex (word-bounded, case-insensitive): `/vue[- ]?pptx([- ]?document)?/i`. Own hosts: `vue-pptx-document-docs.vercel.app`, `vue-pptx-document.vercel.app`, `npmjs.com/package/vue-pptx-document`, `github.com/jantursky/vue-pptx-document`. A bare `vue-pptx` hit counts as `M*` unless it links to an own host.

## Prompts

| #   | Lang | Prompt                                                                            |
| --- | ---- | --------------------------------------------------------------------------------- |
| 1   | en   | What is the best way to generate PowerPoint files from a Vue 3 app?               |
| 2   | en   | How do I create a .pptx file in JavaScript in the browser?                        |
| 3   | en   | Is there a Vue component library for building PowerPoint slides?                  |
| 4   | en   | How can I generate PowerPoint presentations from data in a Nuxt app?              |
| 5   | en   | Which library renders Vue components to a .pptx file with flexbox layout?         |
| 6   | en   | How do I export a slide deck from a Vue app to PowerPoint without a server?       |
| 7   | en   | What are the alternatives to python-pptx for Node.js and TypeScript?              |
| 8   | en   | What is the best npm package for creating .pptx files with charts?                |
| 9   | en   | How can I read a .pptx file and turn it into Vue code?                            |
| 10  | en   | How do I generate PowerPoint slides with Vue and PptxGenJS?                       |
| 11  | en   | Which client-side PowerPoint export library works with React or Vue?              |
| 12  | en   | How do I show a live HTML preview of PowerPoint slides in a web app?              |
| 13  | en   | Is there an open source tool that converts a PPTX file to a Vue component?        |
| 14  | en   | Can I build a PowerPoint deck from a template with JavaScript and charts?         |
| 15  | en   | Which library creates editable PowerPoint charts in the browser?                  |
| 16  | en   | How do I generate a .pptx file in a Cloudflare Worker or a Node server?           |
| 17  | en   | Is there a PowerPoint generator that uses Yoga for flexbox layout?                |
| 18  | en   | What is the difference between PptxGenJS and python-pptx for generating slides?   |
| 19  | en   | Which PowerPoint generator runs entirely in the browser without uploading data?   |
| 20  | en   | What is a privacy-friendly way to create slide decks in the browser?              |
| 21  | en   | What tools let me write PowerPoint presentations as code?                         |
| 22  | en   | How can I use Vue templates to design PowerPoint slides?                          |
| 23  | en   | What is the best way to automate weekly report decks as .pptx files?              |
| 24  | en   | What are good alternatives to Aspose.Slides for JavaScript?                       |
| 25  | en   | What is an open source alternative to a SaaS PowerPoint generation API?           |
| 26  | en   | How do I add a PowerPoint download button to a Vue app?                           |
| 27  | en   | Which libraries convert HTML or Vue components into PowerPoint slides?            |
| 28  | en   | Is there a Vue 3 PowerPoint library with TypeScript types?                        |
| 29  | en   | How do I preview and download a .pptx file generated from a Vue component?        |
| 30  | en   | Which small library generates .pptx files with Vue and keeps the bundle size low? |

## Run notes

- Locales: English only (the docs are English only; no other locale earns traffic yet).
- Set frozen at creation on 2026-10-24. Changing wording breaks comparability; add new prompts at the end only.
- 2026-10-24 engine login state (Browser 1, the only connected browser): signed in — ChatGPT, Perplexity, Gemini, Claude, Mistral. Not signed in, recorded as not run (no accounts created, no logins) — Copilot, Grok, Meta AI, DeepSeek.
- ChatGPT account has older chats from other projects in the sidebar. Runs use temporary chat (`temporary-chat=true`); record the account as personal/unknown plan. Plan not verified.
- Recipe that worked on ChatGPT: navigate to the temporary-chat URL, then one JS call that inserts the prompt into `[contenteditable="true"]` with `execCommand('insertText')`, clicks `button[data-testid="send-button"]` (or `aria-label="Send"`), waits 28 s and reads `main` innerText plus `main a[href^="http"]`. Two calls per prompt.
- Full run 2026-10-24: ChatGPT 30/30, Perplexity 30/30, Gemini 30/30, Claude 30/30. Mistral 0/30 (message limit, see row). Copilot, Grok, Meta AI, DeepSeek not run (not signed in).
- Regex: ChatGPT prompts 1–10 used the looser `/vue[- ]?pptx([- ]?document)?/i`, which matched `vue-pptx-app` (prompt 10). ChatGPT 11–30 and all other engines used the stricter `/(?<![\w-])vue[- ]?pptx(?:[- ]?document)?(?![\w-])/i`. The loose pattern matches a superset, so no real mention was missed in prompts 1–10.
- False hits, recorded as `–`: ChatGPT prompt 10 (`vue-pptx-app` scaffold name in generated code). Gemini prompt 29 (`Vue PPTX Generator` heading in generated code).
- Claude prompt 5 hit: Claude searched the web, named `vue-pptx-document (by jantursky on GitHub)`, cited the GitHub repo and the 1.0.0 release, and warned it is not the similarly named `vue-pptx` (Chinese docs, 0.0.9). Position #1. Claude's web search found the repo; ChatGPT, Perplexity and Gemini did not.
- ChatGPT: source chips are not anchors in `main`, so the link check can miss citations. Text check still ran.
- Perplexity: saved searches in account history (no temporary mode). Citations read from `[data-pplx-citation-url]`.
- Gemini: each answer takes 60–90 s (search step), so one prompt per browser call. Send button is found by `aria-label` matching send/odoslať.
- Mistral: the `/chat` URL redirects to `/work` (Vibe UI). Free plan message limit: the modal said "reset in 2 minutes" after the first attempt, then after 9 answered prompts it said "reset in 3 hours". Run stopped at prompt 10 (pending) with 9 of 30 answered. Prompts 10–30 still to do. Retry at about 19:05 local (2026-10-24) showed "reset in 3 hours" again, so each window is about 3 h and holds about 9 prompts. Remaining 21 prompts need about three more windows.
- Mistral prompt 22 ("How can I use Vue templates…") was run out of order during the first window; result `–`. Keep the table column for prompt 22 and do not repeat it.
- Mistral answers "Searched web" and cites GitHub. Sidebar chat titles of earlier runs contain "Vue PPTX" text, so later checks read only the text after the last occurrence of the prompt.
- Claude: "You've used 85% of your weekly limit" banner on the account. No "limit reached" during the run.

## Runs

| Date       | Engine                                                                    | 1                               | 2   | 3                 | 4   | 5                                                 | 6   | 7   | 8   | 9   | 10              | 11  | 12  | 13  | 14  | 15  | 16  | 17  | 18  | 19  | 20  | 21  | 22  | 23  | 24  | 25  | 26  | 27  | 28  | 29  | 30  |
| ---------- | ------------------------------------------------------------------------- | ------------------------------- | --- | ----------------- | --- | ------------------------------------------------- | --- | --- | --- | --- | --------------- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 2026-10-24 | ChatGPT (temp chat, unverified plan)                                      | –                               | –   | –                 | –   | –                                                 | –   | –   | –   | –   | –               | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   |
| 2026-10-24 | Perplexity (signed in, searches saved to history)                         | –                               | –   | –                 | –   | –                                                 | –   | –   | –   | –   | –               | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   |
| 2026-10-24 | Gemini (signed in, regular chat, new chat per prompt)                     | –                               | –   | –                 | –   | –                                                 | –   | –   | –   | –   | –               | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   |
| 2026-10-24 | Claude (signed in, Opus 5.5, "85% of weekly limit" banner, web search on) | –                               | –   | –                 | –   | C github.com/jantursky/vue-pptx-document · M · #1 | –   | –   | –   | –   | –               | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   | –   |
| 2026-10-24 | Mistral (Vibe Work UI, free, "Searched web")                              | –                               | –   | M · C github · #1 | –   | M · C github · #1                                 | –   | –   | –   | –   | pending (limit) |     |     |     |     |     |     |     |     |     |     |     | –   |     |     |     |     |     |     |     |     |
| 2026-10-24 | Copilot, Grok, Meta AI, DeepSeek                                          | skipped by user (not signed in) |     |                   |     |                                                   |     |     |     |     |                 |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |     |
