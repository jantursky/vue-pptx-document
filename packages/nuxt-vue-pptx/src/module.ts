import { addComponent, addImports, defineNuxtModule } from '@nuxt/kit'
import type { NuxtModule } from '@nuxt/schema'

export interface ModuleOptions {
  /** Prefix for the registered component names. Set to '' for `<Preview>` and the like. Default: none. */
  prefix?: string
}

const COMPONENTS = ['Preview', 'SlidePreview', 'PptxDownloadButton'] as const
const COMPOSABLES = ['usePptx', 'useSlides'] as const

const module: NuxtModule<ModuleOptions> = defineNuxtModule<ModuleOptions>({
  meta: { name: 'nuxt-vue-pptx', configKey: 'vuePptx', compatibility: { nuxt: '>=4.0.0' } },
  defaults: { prefix: '' },
  setup(options) {
    // Client-only: Nuxt renders a placeholder on the server, so PptxGenJS and the preview never run there.
    for (const name of COMPONENTS) {
      addComponent({
        name: `${options.prefix ?? ''}${name}`,
        export: name,
        filePath: 'vue-pptx-document',
        mode: 'client',
      })
    }
    addImports(COMPOSABLES.map((name) => ({ name, from: 'vue-pptx-document' })))
  },
})

export default module
