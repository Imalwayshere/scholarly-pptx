export const CANVAS_WIDTH = 1280
export const CANVAS_HEIGHT = 720

export type NormalizedSlideType =
  | 'cover'
  | 'contents'
  | 'section'
  | 'content'
  | 'reference'
  | 'end'

export type NormalizedAssetOrigin = 'paper' | 'brand' | 'generated-illustration'

export interface GeneratedIllustrationMetadata {
  /** Provider identity is distinct from the provider-selected model name. */
  provider?: string
  model: string
  promptVersion: string
  cacheKey: string
  sanitizedSvgSha256: string
  renderedPngSha256: string
  sanitizerVersion: string
  rasterizerVersion: string
}

export interface NormalizedAsset {
  id: string
  src: string
  width?: number
  height?: number
  /** Stable MIME recorded after local content sniffing; never trusted from a remote response alone. */
  mime?: string
  /** SHA-256 of the final PPTX-embedded asset bytes. */
  sha256?: string
  /** Existing assets default to paper; generated illustrations opt in explicitly. */
  origin?: NormalizedAssetOrigin
  /** Reproducibility receipt for a sanitized and locally rasterized illustration. */
  generated?: GeneratedIllustrationMetadata
  alt?: string
  caption?: string
  sourceSlideId: string
}

export interface TextBlock {
  kind: 'text'
  id: string
  titleRef?: string
  bodyRef?: string
  /**
   * Renderer-owned semantic treatment for the whole block. Upstream planners
   * select an intent, never arbitrary font sizes or colors.
   */
  presentationRole?: TextPresentationRole
  emphasis?: EmphasisSpec[]
}

export type TextPresentationRole = 'body' | 'statement' | 'callout' | 'quote' | 'limitation'

export type MetricPresentationRole = 'metric' | 'delta'

export type EmphasisLevel = 'primary' | 'secondary'

export type InlineEmphasisStyle = 'strong' | 'accent' | 'metric'

export interface BlockEmphasisSpec {
  kind: 'statement' | 'metric' | 'delta' | 'callout'
  /** Stable source reference whose complete value receives the semantic role. */
  targetRef: string
  level: EmphasisLevel
}

export interface InlineEmphasisRange {
  /** UTF-16 code-unit offset into targetRef, matching JavaScript string indexing. */
  start: number
  length: number
}

interface InlineEmphasisBase {
  kind: 'inline'
  targetRef: string
  level: EmphasisLevel
  style: InlineEmphasisStyle
}

/**
 * Inline emphasis points at source text by a validated range or by another
 * stable contentRef. It deliberately contains no visible copy or free-form
 * typography, keeping the renderer in control of fonts and colors.
 */
export type InlineEmphasisSpec = InlineEmphasisBase & (
  | { range: InlineEmphasisRange; runRef?: never; occurrence?: never }
  | { runRef: string; occurrence?: number; range?: never }
)

export type EmphasisSpec = BlockEmphasisSpec | InlineEmphasisSpec

/**
 * A sourced, editable academic metric. Every visible component has its own
 * stable reference; the renderer may arrange or style them but never parses a
 * number out of prose or invents a comparison.
 */
export interface MetricBlock {
  kind: 'metric'
  id: string
  valueRef: string
  unitRef?: string
  labelRef?: string
  contextRef?: string
  comparisonRef?: string
  presentationRole: MetricPresentationRole
  emphasis?: EmphasisSpec[]
}

export type ImageVisualRole = 'evidence' | 'supporting-illustration'

export interface ImageBlock {
  kind: 'image'
  id: string
  assetId: string
  /** Missing values retain the existing paper-evidence behavior. */
  visualRole?: ImageVisualRole
  titleRef?: string
  bodyRef?: string
}

export interface ChartBlock {
  kind: 'chart'
  id: string
  titleRef?: string
  bodyRef?: string
  chartType: 'line' | 'bar' | 'column' | 'pie' | 'ring' | 'area' | 'radar' | 'scatter'
  labels: string[]
  series: Array<{ name: string; data: number[] }>
  options?: Record<string, unknown>
}

export const TABLE_MAX_COLUMNS = 8
export const TABLE_MAX_ROWS = 12

export type TableHeaderStyle = 'primary' | 'subtle'

export type TableHighlightStyle = 'accent' | 'strong'

export interface TableCellAddress {
  /** Zero-based data-row index; the header row is not addressable here. */
  row: number
  /** Zero-based table-column index. */
  column: number
}

/**
 * Controlled, redundant table emphasis. The renderer combines a theme-owned
 * fill with bold text, so emphasis is never communicated by color alone.
 */
export interface TableHighlightSpec {
  /** Zero-based data-row indices (caption/header/takeaway rows are excluded). */
  rows?: number[]
  /** Zero-based column indices. */
  columns?: number[]
  /** Zero-based data-cell coordinates. */
  cells?: TableCellAddress[]
  style?: TableHighlightStyle
}

/**
 * A native, editable academic table. Every visible string is represented by
 * a stable source reference. Null data cells are intentionally blank and do
 * not create a visible string.
 *
 * TABLE_MAX_ROWS counts every native table row, including the optional
 * caption and takeaway rows plus the header row.
 */
export interface TableBlock {
  kind: 'table'
  id: string
  captionRef?: string
  headerRefs: string[]
  cellRefs: Array<Array<string | null>>
  takeawayRef?: string
  headerStyle?: TableHeaderStyle
  highlight?: TableHighlightSpec
  /** Compatibility-only property for generic block visitors; never populated. */
  titleRef?: never
  /** Compatibility-only property for generic block visitors; never populated. */
  bodyRef?: never
}

export interface ReferenceBlock {
  kind: 'reference'
  id: string
  bodyRef: string
  number?: string
  doi?: string
  url?: string
  pmid?: string
}

export type NormalizedBlock = TextBlock | MetricBlock | ImageBlock | ChartBlock | TableBlock | ReferenceBlock

export interface CoverInfoRefs {
  /** Optional source-provided label such as “指南方向：”, styled independently from the guide text. */
  guideLabelRef?: string
  /** Guide text paired with guideLabelRef; cover slides usually point this at subtitleRef. */
  guideTextRef?: string
  institutionRef?: string
  presenterRef?: string
  supervisorRef?: string
  defenseDateRef?: string
}

export interface NormalizedSlide {
  id: string
  sourceIndex: number
  type: NormalizedSlideType
  /** Optional upstream template preference. It is validated against the constrained candidate set before use. */
  preferredLayoutId?: string
  titleRef?: string
  subtitleRef?: string
  /** Optional stable source refs used by formal academic-defense covers. */
  coverInfoRefs?: CoverInfoRefs
  /** Stable chapter-title refs used by full-deck navigation transition pages. */
  navigationItemRefs?: string[]
  /** Zero-based chapter highlighted by a navigation transition page. */
  navigationActiveIndex?: number
  /** Renderer projection: section source agenda is semantic-only in navigator templates. */
  sectionNavigationOnly?: true
  contentRefs: Record<string, string>
  /** Renderer-owned references (for example page numbers), never supplied by the upstream SlidePlan. */
  derivedContentRefs: Record<string, string>
  blocks: NormalizedBlock[]
  requiredContentRefs: string[]
  requiredBlockRefs: string[]
  requiredAssetIds: string[]
  notes?: string
}

export interface NormalizedDeckPlan {
  version: 1
  title: string
  language: 'zh' | 'en' | 'mixed'
  /** Renderer label language only; never rewrites the upstream paper content. */
  templateLanguage?: 'chinese' | 'english'
  canvas: { width: typeof CANVAS_WIDTH; height: typeof CANVAS_HEIGHT }
  slides: NormalizedSlide[]
  assets: Record<string, NormalizedAsset>
  /** User-supplied institutional lockup; theme-local branding is the fallback. */
  brandAssetId?: string
  /** Explicit user choice; absent means the original template/SlidePlan branding behavior. */
  brandLogoMode?: 'template' | 'upload' | 'none'
}

export type TextStyleRole =
  | 'deckTitle'
  | 'deckSubtitle'
  | 'slideTitle'
  | 'sectionTitle'
  | 'sectionSubtitle'
  | 'bodyTitle'
  | 'body'
  | 'caption'
  | 'reference'
  | 'footer'
  | 'emphasis'
  | 'claim'
  | 'metricValue'
  | 'metricLabel'
  | 'navigationIndex'
  | 'sectionIndex'
  | 'callout'
  | 'quote'
  | 'limitation'

/**
 * A renderer-owned typography token. Theme packs may override individual
 * fields, while the base academic scale remains the safe fallback.
 */
export interface TypographyOverride {
  fontFamily?: string
  fontSizePt?: number
  bold?: boolean
  color?: string
  lineHeight?: number
  paragraphAfterPt?: number
}

export interface ElementBox {
  x: number
  y: number
  w: number
  h: number
}

export interface SpecText extends ElementBox {
  type: 'text'
  contentRef: string
  styleRole: TextStyleRole
  align?: 'left' | 'center' | 'right' | 'distributed'
  valign?: 'top' | 'middle' | 'bottom'
  /** Explicitly selected two-line title templates may opt into title wrapping. */
  allowMultiLine?: boolean
  /**
   * Render a paragraph-level native PowerPoint list marker. The marker is
   * stored in paragraph properties rather than prepended to the visible text.
   */
  listMarker?: { type: 'bullet' | 'number' | 'check'; startAt?: number }
  /** @deprecated Prefer listMarker.type === 'bullet'; retained for PageSpecV2 compatibility. */
  bullet?: boolean
  color?: string
  /** Finite renderer override used by measured reference typography. */
  fontFamily?: string
  fontSizePt?: number
  bold?: boolean
  /** Native DrawingML run tracking, expressed in points. */
  letterSpacingPt?: number
  /** Finite native PowerPoint text direction used by signature navigation pages. */
  textDirection?: 'horizontal' | 'east-asian-vertical' | 'rotate-270'
  /** Native text-frame insets expressed in PowerPoint points. */
  insetsPt?: { l: number; t: number; r: number; b: number }
  /**
   * Explicit pair identifier for reference-derived text boxes whose source
   * bounds overlap while their rendered glyphs do not.
   */
  overlapGroup?: string
}

export interface SpecShape extends ElementBox {
  type: 'shape'
  shape:
    | 'rect'
    | 'roundRect'
    | 'ellipse'
    | 'triangle'
    | 'rightArrow'
    | 'leftArrow'
    | 'chevron'
    | 'diamond'
    | 'line'
    | 'lineArrow'
    | 'donut'
    | 'parallelogram'
    | 'trapezoid'
    | 'round2SameRect'
  fill?: string
  /** Native editable gradient fill; angle uses DrawingML 1/60000-degree units. */
  gradient?: {
    angle?: number
    stops: Array<{ pos: number; color: string }>
  }
  stroke?: { color: string; widthPt: number }
  /** Named OOXML preset-geometry adjustment values, such as adj1/adj2. */
  adjust?: Record<string, number>
  shadow?: {
    color: string
    blurPt: number
    distancePt: number
    angleDeg: number
    scaleX?: number
    scaleY?: number
    align?: string
  }
  decorative?: boolean
  /** Native semantic container whose intentional overlap is limited to fully contained content. */
  contentContainer?: boolean
}

export interface SpecImage extends ElementBox {
  type: 'image'
  assetId: string
  /**
   * Stable source reference represented by an authorized fixed text outline.
   * This is limited to signature template art whose source PPTX is already a
   * vector outline, not used to rasterize ordinary editable slide copy.
   */
  contentRef?: string
  fit?: 'contain' | 'cover' | 'stretch'
  /** Explicit source crop in 0..1 fractions; overrides automatic cover cropping. */
  srcRect?: { l: number; t: number; r: number; b: number }
  /** Theme chrome may participate in the decoration prefix without becoming evidence. */
  decorative?: boolean
}

export interface SpecChart extends ElementBox {
  type: 'chart'
  blockRef: string
}

export interface SpecTable extends ElementBox {
  type: 'table'
  blockRef: string
}

/**
 * One stable source reference bound into a copied native template object.
 * The optional box is a controlled transform of that one copied object; it is
 * used for measured title capacity without rebuilding the source typography.
 */
export interface SpecTemplateObjectBinding {
  slot: string
  contentRef: string
  box?: ElementBox
  /** Controlled dynamic-type adjustment; omitted to preserve the exact source run size. */
  fontSizePt?: number
  /** Finite language adaptation of copied text; omitted preserves source style. */
  fontFamily?: string
  bold?: boolean
  letterSpacingPt?: number
  lineHeight?: number
  align?: 'left' | 'center' | 'right'
  /** Renderer-owned text-box properties; omitted preserves the source box. */
  valign?: 'top' | 'middle' | 'bottom'
  autofit?: 'none' | 'shrink' | 'resize'
  insetsPt?: { l: number; t: number; r: number; b: number }
  /** Controlled wrapping adjustment for measured one-line/two-line title variants. */
  wrap?: boolean
}

/** A controlled placement for a copied decorative object such as a title rule. */
export interface SpecTemplateObjectPlacement extends ElementBox {
  slot: string
}

/**
 * A renderer-owned reference to an authorized native-object shell. It never
 * contains raw OOXML, source paths, arbitrary scripts, or visible copy. The
 * ThemePack resolves templateId/slot names to a locally pinned PPTX source.
 */
export interface SpecTemplateObject extends ElementBox {
  type: 'template-object'
  templateId: string
  bindings: SpecTemplateObjectBinding[]
  placements?: SpecTemplateObjectPlacement[]
  decorative?: boolean
}

export type PageElement = SpecText | SpecShape | SpecImage | SpecChart | SpecTable | SpecTemplateObject

export interface PageSpecV2 {
  version: 2
  slideId: string
  background?: string
  elements: PageElement[]
  /** Renderer-owned last-resort draft. Text capacity becomes a warning, never data validation. */
  draftOverflow?: true
}

export interface DeckStyle {
  name: string
  background: string
  surface: string
  primary: string
  secondary: string
  text: string
  mutedText: string
  fontFamily: string
  typography?: Partial<Record<TextStyleRole, TypographyOverride>>
}

export interface BuildManifestSlide {
  slideId: string
  sourceIndex: number
  contentRefs: string[]
  /** Required copy represented by an authorized source-outline picture. */
  outlinedContentRefs?: string[]
  blockRefs: string[]
  assetIds: string[]
  warnings: string[]
  layoutId?: string
  layoutVariant?: string
  selectorMode?: 'deterministic' | 'deepseek' | 'fallback' | 'inline-hint'
  /** Native object shell copied from an authorized, hash-pinned local reference. */
  nativeTemplateId?: string
}

export interface BuildManifest {
  engine: 'genoffice-pptx-engine'
  upstreamCommit: string
  generatedAt: string
  theme?: {
    id: string
    name: string
    version: string
    source: 'builtin' | 'user-json' | 'user-pptx'
    color?: 'red' | 'blue' | 'green' | 'purple'
  }
  layoutStrategy?: 'legacy-pagespec' | 'constrained-v3'
  slides: BuildManifestSlide[]
}

export function getSlideBlock(slide: NormalizedSlide, id: string): NormalizedBlock | undefined {
  return slide.blocks.find((block) => block.id === id)
}

export function resolveContentRef(slide: NormalizedSlide, ref: string): string | undefined {
  return slide.contentRefs[ref] ?? slide.derivedContentRefs[ref]
}
