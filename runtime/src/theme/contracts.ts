import type { DeckStyle, ElementBox, NormalizedAsset, TextStyleRole, TypographyOverride } from '../contracts.ts'

export type ThemeSource = 'builtin' | 'user-json' | 'user-pptx'

export const THEME_COLORS = ['red', 'blue', 'green', 'purple'] as const
export type ThemeColor = (typeof THEME_COLORS)[number]

export type StandaloneContentsPolicy = 'keep' | 'omit-when-section-navigation'

/**
 * A small, typed structural policy owned by the theme. It can remove a
 * redundant navigation page, but it cannot invent, reorder, or rewrite slides.
 */
export interface ThemeDeckStructure {
  standaloneContents: StandaloneContentsPolicy
}

export interface ThemeManifest {
  schemaVersion: 1
  id: string
  name: string
  description?: string
  version: string
  source: ThemeSource
  canvas: { width: 1280; height: 720; aspectRatio: '16:9' }
  tokens: string
  preview?: string
  layoutFamily: 'builtin-constrained-v1'
  /** Capabilities gate theme-specific layout families without checking theme IDs. */
  capabilities?: string[]
  /** Optional deck-level behavior expressed as a closed semantic enum. */
  deckStructure?: ThemeDeckStructure
  templatePptx?: string
  /**
   * Optional local-only, provenance-pinned chrome assets. Files live in the
   * ignored `.local-assets/<theme-id>/` store and are never copied into source.
   */
  localAssets?: Record<string, ThemeLocalAssetManifest>
  /**
   * Optional object-copy source kept beside local assets. The PPTX is never
   * distributed with the ThemePack; its hash and finite object map are part of
   * the public theme contract so missing local authorization falls back safely.
   */
  localObjectTemplate?: ThemeLocalObjectTemplateManifest
  /** Optional closed color choices for one visual template family. */
  defaultColor?: ThemeColor
  colorVariants?: Partial<Record<ThemeColor, ThemeColorVariantManifest>>
}

/**
 * A color variant may replace only theme-owned visual resources. Layout
 * geometry, capabilities, and deck structure remain owned by the family.
 */
export interface ThemeColorVariantManifest {
  label: string
  name?: string
  description?: string
  tokens: string
  preview?: string
  localAssets?: Record<string, ThemeLocalAssetManifest>
  /** The object map is inherited from the family unless explicitly replaced. */
  localObjectTemplate?: ThemeLocalObjectTemplateVariantManifest
}

export interface ThemeLocalAssetManifest {
  file: string
  sha256: string
  mime: 'image/png' | 'image/jpeg'
  width: number
  height: number
  alt: string
}

export type ThemeNativeTextBindingMode = 'replace-entire' | 'replace-run' | 'replace-run-tail'

export interface ThemeNativeTextBindingManifest {
  /** Top-level PowerPoint cNvPr id in the source slide. */
  shapeId: number
  /** Optional legacy direct group-child selector matched against visible text. */
  descendantText?: string
  /** Preferred direct group-child selector using its PowerPoint cNvPr id. */
  descendantShapeId?: number
  mode: ThemeNativeTextBindingMode
  /** Flattened source run index, required by replace-run and replace-run-tail. */
  runIndex?: number
  /** Retain source run indentation such as the single space after a copied section number. */
  preserveLeadingWhitespace?: boolean
}

export interface ThemeNativePlacementManifest {
  /** Top-level PowerPoint cNvPr id in the source slide. */
  shapeId: number
}

export interface ThemeNativeObjectTemplateManifest {
  /** One-based source slide number. */
  sourceSlide: number
  /** Omit to copy the whole source slide; otherwise retain only these top-level objects. */
  keepShapeIds?: number[]
  /** Controlled source objects to omit, e.g. a Chinese outlined label replaced in an English variant. */
  excludeShapeIds?: number[]
  /** Copy only these relationship-free layout decorations, then hide inherited graphics. */
  inheritedShapeIds?: number[]
  bindings: Record<string, ThemeNativeTextBindingManifest>
  placements?: Record<string, ThemeNativePlacementManifest>
  /** Optional replacement slot for an authored reference page. */
  brand?: { shapeId?: number; box: ElementBox }
}

export interface ThemeLocalObjectTemplateManifest {
  file: string
  sha256: string
  templates: Record<string, ThemeNativeObjectTemplateManifest>
}

export interface ThemeLocalObjectTemplateVariantManifest {
  file: string
  sha256: string
  templates?: Record<string, ThemeNativeObjectTemplateManifest>
}

export interface ThemeLocalObjectTemplateRuntime extends ThemeLocalObjectTemplateManifest {
  path: string
}

export interface ThemeGeometry {
  outerMarginX: number
  outerMarginTop: number
  outerMarginBottom: number
  titleZone: { x: number; y: number; w: number; h: number }
  titleRuleGap: number
  titleToContentGap: number
  contentBottomY: number
  gutter: number
  gridSize: number
  safeArea: { x: number; y: number; w: number; h: number }
}

export interface ThemeMediaTokens {
  defaultFit: 'contain' | 'cover'
  captionGap: number
  borderWidthPt: number
  borderColor: string
  /**
   * Input is optional for pre-v1.2 ThemePacks. The theme parser always
   * materializes safe defaults so future layout compilers can opt in without
   * changing the meaning of existing theme JSON.
   */
  readability?: ThemeMediaReadabilityTokens
}

export interface ThemeMediaReadabilityTokens {
  /** Aspect-ratio threshold above which an asset is treated as wide. */
  wideRatio: number
  /** Minimum displayed height, in logical canvas pixels, for a primary visual. */
  minPrimaryDisplayedHeight: number
  /** Minimum displayed height, in logical canvas pixels, for a visual in a grid. */
  minGridDisplayedHeight: number
  /** Minimum fraction of a media frame occupied by the fitted asset. */
  minFrameUtilization: number
}

export type ThemeDecorationRole = 'cover' | 'section' | 'content' | 'list' | 'figure' | 'end'

/**
 * A decoration role intentionally carries only a solid color and a logical
 * canvas size. Placement and shape choice remain layout-template concerns.
 */
export interface ThemeDecorationToken {
  color: string
  size: number
}

export interface ThemeDecorations {
  enabled: boolean
  /** Hard cap for ordinary content, list, and figure pages. */
  contentMaxShapes: number
  /** Hard cap for cover, section, and end pages. */
  specialMaxShapes: number
  cover: ThemeDecorationToken
  section: ThemeDecorationToken
  content: ThemeDecorationToken
  list: ThemeDecorationToken
  figure: ThemeDecorationToken
  end: ThemeDecorationToken
}

export interface ThemeTokens {
  colors: {
    background: string
    surface: string
    primary: string
    secondary: string
    text: string
    mutedText: string
    inverseText: string
    rule: string
  }
  typography: Partial<Record<TextStyleRole, TypographyOverride>>
  geometry: ThemeGeometry
  media: ThemeMediaTokens
  /** Optional in persisted v1.1 ThemePacks; v1.2 packs configure it explicitly. */
  decorations?: ThemeDecorations
}

export interface ThemePack {
  /** Runtime typography projection; source theme files remain language-neutral. */
  templateLanguage?: 'chinese' | 'english'
  manifest: ThemeManifest
  /** Resolved color; absent for themes that do not expose color variants. */
  color?: ThemeColor
  tokens: ThemeTokens
  style: DeckStyle
  rootDir: string
  previewPath?: string
  templatePath?: string
  localAssetRoot?: string
  /** Only assets present in the authorized local store are materialized. */
  localAssets: Record<string, NormalizedAsset>
  /** Present only when the authorized, ignored local source PPTX exists. */
  localObjectTemplate?: ThemeLocalObjectTemplateRuntime
}

export interface ThemeSummary {
  id: string
  name: string
  description?: string
  version: string
  source: ThemeSource
  previewUrl?: string
  colors: Pick<ThemeTokens['colors'], 'background' | 'primary' | 'secondary' | 'text'>
  defaultColor?: ThemeColor
  colorVariants?: Array<{
    color: ThemeColor
    label: string
    name: string
    previewUrl?: string
    colors: Pick<ThemeTokens['colors'], 'background' | 'primary' | 'secondary' | 'text'>
  }>
}

export interface ThemeSnapshot {
  id: string
  name: string
  version: string
  source: ThemeSource
  color?: ThemeColor
  layoutFamily: ThemeManifest['layoutFamily']
  capabilities: string[]
  deckStructure: ThemeDeckStructure
  style: DeckStyle
  tokens: ThemeTokens
  localAssets: Record<string, Omit<ThemeLocalAssetManifest, 'alt'> & { alt: string }>
  /** Included only when the authorized local object source was available at resolution time. */
  localObjectTemplate?: ThemeLocalObjectTemplateManifest
}
