import type PptxGenJS from 'pptxgenjs'

import type { FlexStyle } from '../core/flex'
import type { ChartName, ChartSeries, ComboChart } from '../core/model'
import type { LayoutName } from '../core/resolve'
import type { Length } from '../core/units'

export type { FlexStyle, Length }

/** A color as CSS writes it (`#f35815`, `#fff`, `white`) or a theme slot (`accent1`). */
export type Color = string

/** Where an object sits. Numbers are inches; strings take a unit or a percentage of the parent. */
export interface PositionProps {
  x?: Length
  y?: Length
  w?: Length
  h?: Length
  /** Flexbox style, read when the object is inside a `<View>` or a `<Slide layout="flex">`. */
  style?: FlexStyle
}

/** A link to another slide: its 1-based number, or the `title` or `section` of the slide. */
export interface SlideLink {
  slide: string | number
  tooltip?: string
}

/** A `hyperlink` object. `slide` may also be a slide's title or section, resolved when the deck is built. */
export type HyperlinkProp = Omit<PptxGenJS.HyperlinkProps, 'slide'> & { slide?: string | number }

/** A URL, or a link to a slide of the same deck. */
export type HrefProp = string | SlideLink

export interface RunProps {
  bold?: boolean
  italic?: boolean
  underline?: boolean | PptxGenJS.TextBaseProps['underline']
  strike?: boolean | 'dblStrike' | 'sngStrike'
  subscript?: boolean
  superscript?: boolean
  color?: Color
  highlight?: Color
  fontFace?: string
  /** Points. */
  fontSize?: number
  charSpacing?: number
  transparency?: number
  /** A shorthand for `hyperlink`: a URL, or `{ slide, tooltip? }` for another slide. */
  href?: HrefProp
  hyperlink?: HyperlinkProp
  lang?: string
}

export interface ParagraphProps extends RunProps {
  align?: PptxGenJS.HAlign
  bullet?: PptxGenJS.TextBaseProps['bullet']
  indentLevel?: number
  /** Points. */
  paraSpaceBefore?: number
  /** Points. */
  paraSpaceAfter?: number
  /** Points. */
  lineSpacing?: number
  lineSpacingMultiple?: number
  rtlMode?: boolean
}

export type FillProp = Color | PptxGenJS.ShapeFillProps
export type LineProp = Color | PptxGenJS.ShapeLineProps

export interface TextProps extends PositionProps, ParagraphProps {
  valign?: PptxGenJS.VAlign
  fill?: FillProp
  line?: LineProp
  /** Inset in points: one number, or `[top, right, bottom, left]` as in CSS. */
  margin?: number | [number, number, number, number]
  fit?: 'none' | 'shrink' | 'resize'
  wrap?: boolean
  rotate?: number
  shadow?: PptxGenJS.ShadowProps
  glow?: PptxGenJS.TextGlowProps
  outline?: { color: Color; size: number }
  shape?: PptxGenJS.SHAPE_NAME
  rectRadius?: number
  vert?: PptxGenJS.TextPropsOptions['vert']
  /** Fills a master's placeholder by name. */
  placeholder?: string
  /** Any other PptxGenJS text option. */
  [option: string]: unknown
}

export interface ShapeProps extends PositionProps {
  /**
   * Describes the shape to assistive technology, as `role="img"` with this label. Shapes without it
   * are hidden. Preview only: the .pptx file doesn't get the description.
   */
  altText?: string
  /** A PptxGenJS shape name: `rect`, `roundRect`, `ellipse`, `line`, `triangle`, `rightArrow`, ... */
  type?: PptxGenJS.SHAPE_NAME | (string & {})
  fill?: FillProp
  line?: LineProp
  rectRadius?: number
  rotate?: number
  flipH?: boolean
  flipV?: boolean
  shadow?: PptxGenJS.ShadowProps
  /** A URL or `{ slide, tooltip? }`; the same as `hyperlink`. */
  href?: HrefProp
  hyperlink?: HyperlinkProp
  [option: string]: unknown
}

export interface ImageProps extends PositionProps {
  /** A URL, a path (in Node) or a data URI. */
  src: string
  /** What the image shows, for screen readers. */
  altText?: string
  /** Marks the image as decoration, with an empty description. Images without `altText` are too. */
  decorative?: boolean
  sizing?: PptxGenJS.ImageProps['sizing']
  rounding?: boolean
  rotate?: number
  flipH?: boolean
  flipV?: boolean
  transparency?: number
  /** A URL or `{ slide, tooltip? }`; the same as `hyperlink`. */
  href?: HrefProp
  hyperlink?: HyperlinkProp
  [option: string]: unknown
}

export type TableCellValue = string | number | boolean | null | undefined | PptxGenJS.TableCell

export interface TableProps extends PositionProps {
  rows?: TableCellValue[][]
  /** Column widths: one for all, or one per column. */
  colW?: Length | Length[]
  rowH?: Length | Length[]
  fontSize?: number
  fontFace?: string
  color?: Color
  fill?: FillProp
  border?:
    PptxGenJS.BorderProps | [PptxGenJS.BorderProps, PptxGenJS.BorderProps, PptxGenJS.BorderProps, PptxGenJS.BorderProps]
  align?: PptxGenJS.HAlign
  valign?: PptxGenJS.VAlign
  /** Cell margin in inches, as PptxGenJS reads it for tables. */
  margin?: number | [number, number, number, number]
  /** How many rows from the top are headers, flagged as such in the file and in the preview. */
  headerRows?: number
  autoPage?: boolean
  autoPageRepeatHeader?: boolean
  autoPageHeaderRows?: number
  [option: string]: unknown
}

export interface TableCellProps extends ParagraphProps {
  colspan?: number
  rowspan?: number
  fill?: FillProp
  border?: TableProps['border']
  valign?: PptxGenJS.VAlign
  margin?: number | [number, number, number, number]
  [option: string]: unknown
}

/** A `<TableRow>`: the cell props it passes on to every cell that doesn't set its own. */
export type TableRowProps = TableCellProps

export type ChartType = ChartName | Lowercase<ChartName>

/**
 * Every PptxGenJS chart option, typed. There is no catch-all key, so a misspelled option is a
 * type error in templates checked with `strictTemplates` and in objects typed as `ChartProps`.
 */
export interface ChartProps
  extends PositionProps, Omit<PptxGenJS.IChartOpts, keyof PositionProps | 'chartColors' | 'style'> {
  /** A chart type, or several `{ type, data, options }` for a combo chart. */
  type: ChartType | ComboChart[]
  data?: ChartSeries[]
  chartColors?: Color[]
  /** The chart's description for screen readers; the preview also labels it with its title. */
  altText?: string
}

export interface MediaProps extends PositionProps {
  /** Labels the player for assistive technology. Default: "Video" or "Audio". Preview only. */
  altText?: string
  type?: PptxGenJS.MediaType
  /** A URL or data URI; for `online`, the video link (YouTube embed URL). */
  src?: string
  /** A poster image as a data URI. */
  cover?: string
  extn?: string
  [option: string]: unknown
}

export interface ViewProps extends PositionProps {
  /** Draws a rectangle behind the children. */
  fill?: FillProp
  line?: LineProp
  rectRadius?: number
  shadow?: PptxGenJS.ShadowProps
  /** Rotation of the background rectangle, in degrees. */
  rotate?: number
}

export type BackgroundProp = Color | { color?: Color; transparency?: number; src?: string }

export interface SlideNumberOptions extends PositionProps, RunProps {
  align?: PptxGenJS.HAlign
}

export interface SlideProps {
  background?: BackgroundProp
  /** Default text color. */
  color?: Color
  hidden?: boolean
  /** Names the slide for screen readers in the preview: "Slide 4: Revenue". */
  title?: string
  /** The `name` of a `<Master>`. */
  master?: string
  /** Starts or continues a section with this title. */
  section?: string
  /** Speaker notes. `<Notes>` children work too. */
  notes?: string
  slideNumber?: boolean | SlideNumberOptions
  /** `flex` lays the slide's children out with Yoga, as a column by default. */
  layout?: 'absolute' | 'flex'
  style?: FlexStyle
}

export interface MasterProps {
  name: string
  background?: BackgroundProp
  margin?: PptxGenJS.Margin
  slideNumber?: boolean | SlideNumberOptions
  layout?: 'absolute' | 'flex'
  style?: FlexStyle
}

export interface PlaceholderProps extends TextProps {
  name: string
  type?: PptxGenJS.PLACEHOLDER_TYPE
}

export interface PresentationProps {
  /** `16x9` (10 x 5.625 in, the default), `16x10`, `4x3`, `wide`, or a custom size. */
  layout?: LayoutName | { width: Length; height: Length }
  title?: string
  /** The default language of the text, as a BCP 47 tag such as `en-US`. A run's own `lang` wins. */
  lang?: string
  author?: string
  company?: string
  subject?: string
  /** Words that describe the deck, for file search. Written as `cp:keywords`. */
  keywords?: string
  /** A category the deck belongs to, such as `Finance`. Written as `cp:category`. */
  category?: string
  /** A longer description than `subject`. Written as `dc:description`. */
  description?: string
  /** Who last edited the deck. Without it, the author stays the last editor, as before. */
  lastModifiedBy?: string
  revision?: string | number
  rtl?: boolean
  headFontFace?: string
  bodyFontFace?: string
  theme?: PptxGenJS.ThemeProps
  /** Called with the Blob after each `toBlob()` render. */
  onRender?: (args: { blob: Blob }) => void
}
