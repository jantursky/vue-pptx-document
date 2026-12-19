# nuxt-vue-pptx

Nuxt module for [vue-pptx-document](https://www.npmjs.com/package/vue-pptx-document). It registers `<Preview>`, `<SlidePreview>` and `<PptxDownloadButton>` as client-only components, and auto-imports `usePptx` and `useSlides`.

```ts
// nuxt.config.ts
export default defineNuxtConfig({
  modules: ['nuxt-vue-pptx'],
})
```

Server-side generation works with `renderToBuffer` from `vue-pptx-document` in a Nitro route. See the server guide in the vue-pptx documentation.

Requires Nuxt 4 and `vue-pptx-document`.
