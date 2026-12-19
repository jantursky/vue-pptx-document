export {
  Br,
  Chart,
  Image,
  Master,
  Media,
  Notes,
  Paragraph,
  Placeholder,
  Presentation,
  Run,
  Shape,
  Slide,
  Table,
  TableCell,
  TableRow,
  Text,
  View,
} from './components/primitives'
export { default as Preview } from './components/Preview.vue'
export { default as SlidePreview } from './components/SlidePreview.vue'
export { default as PptxDownloadButton } from './components/PptxDownloadButton.vue'
export { usePptx, type UsePptxOptions, type UsePptxReturn } from './composables/usePptx'
export { useSlides, type UseSlidesOptions, type UseSlidesReturn } from './composables/useSlides'
export {
  downloadPptx,
  pptx,
  PPTX_MIME,
  renderToBlob,
  renderToBuffer,
  renderToModel,
  saveBlob,
  type PptxInstance,
} from './core/pptx'
export { LAYOUTS, resolve, type LayoutName } from './core/resolve'
export { toPptxGenJS, writeModel, type OutputType, type RenderProgress, type WriteOptions } from './core/write'
export type { SourceOptions } from './core/sources'
export type { ImageLoader, LoadOptions } from './core/load-image'
export { toInches, type Length } from './core/units'
export { toHex } from './core/colors'
export type { DiagnosticOptions, PptxWarning, WarningCode } from './core/diagnostics'
export type * from './core/model'
export type { TreeNode } from './core/snapshot'
export type * from './components/types'
