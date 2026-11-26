export type IllustrationMode = 'off' | 'auto'

/**
 * Renderer-owned composition class. The provider receives this semantic hint
 * so it can compose for the requested aspect ratio, but it never chooses the
 * page layout or any PowerPoint coordinates.
 */
export type IllustrationComposition = 'side' | 'wide-band'

export interface IllustrationTextItem {
  title?: string
  body?: string
}

export interface SvgIllustrationRequest {
  version: 1
  slideId: string
  title?: string
  items: IllustrationTextItem[]
  palette: string[]
  viewport: { width: number; height: number }
  composition: IllustrationComposition
  visualRole: 'supporting-illustration'
}

export interface SvgIllustrationProvider {
  readonly id: string
  readonly model: string
  /** A stable local-validator hint may be supplied for one repair attempt. */
  generate(request: SvgIllustrationRequest, repairHint?: string): Promise<string>
}

export interface GeneratedIllustrationRecord {
  slideId: string
  assetId: string
  blockId: string
  cacheKey: string
  model: string
  provider: string
  promptVersion: string
  svgPath: string
  pngPath: string
  svgSha256: string
  pngSha256: string
}

/**
 * Public, content-free audit trail for the deterministic illustration gate.
 * `reason` is deliberately limited to local policy or sanitized provider
 * diagnostics; it must never contain model output or paper text.
 */
export interface IllustrationPageDecision {
  slideId: string
  sourceIndex: number
  eligible: boolean
  attempted: boolean
  accepted: boolean
  reason: string
  estimatedTextHeight: number
  availableHeight: number
  heightRatio: number
  blankRatio: number
  /** Present only for locally eligible pages. */
  composition?: IllustrationComposition
}

export interface IllustrationEnrichmentResult<TDeck> {
  deck: TDeck
  records: GeneratedIllustrationRecord[]
  decisions: IllustrationPageDecision[]
  warnings: string[]
}
