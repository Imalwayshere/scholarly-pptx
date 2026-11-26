import type { ElementBox, NormalizedSlideType, PageSpecV2 } from '../contracts.ts'
import type { ThreePointOrnamentId } from './signature-ornaments.ts'

/**
 * Version 3 adds a typed supporting-illustration recipe and role-aware
 * eligibility without exposing model-authored geometry. Layout behavior stays
 * in four declarative contracts rather than layout-id conditionals:
 * accepts/constraints, recipe, selection and QA.
 * ConstrainedPagePlanV3 intentionally stays at version 3 so persisted plans
 * remain readable; the compiler/selector versions invalidate derived caches.
 */
export const CONSTRAINED_LAYOUT_SCHEMA_VERSION = 3
export const CONSTRAINED_COMPILER_VERSION = '3.10.3'
export const CONSTRAINED_SELECTOR_VERSION = '3.5.1'

export type LayoutStrategy = 'legacy-pagespec' | 'constrained-v3'
export type LayoutSelectorMode = 'deterministic' | 'deepseek' | 'fallback' | 'inline-hint'
export type LayoutComposition =
  | 'cover'
  | 'contents'
  | 'section'
  | 'end'
  | 'text-grid'
  | 'text-list'
  | 'media-full'
  | 'media-left'
  | 'media-right'
  | 'media-grid'
  | 'references'
  | 'academic'

export type LayoutRecipeKind =
  | 'cover'
  | 'contents'
  | 'section'
  | 'end'
  | 'text-grid'
  | 'text-list'
  | 'media-full'
  | 'media-side'
  | 'media-grid'
  | 'supporting-illustration'
  | 'references'
  | 'academic'

export type SpecialLayoutPattern =
  | 'formal-defense-cover'
  | 'numbered-rail-contents'
  | 'numbered-rail-section'
  | 'formal-defense-end'
  | 'institutional-band-cover'
  | 'sidebar-agenda-contents'
  | 'sidebar-agenda-section'
  | 'institutional-band-end'

export interface SpecialRecipeMetadata {
  pattern: SpecialLayoutPattern
}

/**
 * A finite text-led composition. Ratios and placement are resolved by the
 * renderer from this semantic variant; themes and LLMs cannot inject geometry.
 */
export type SupportingIllustrationRecipeMetadata =
  | {
    variant: 'right-third' | 'left-third'
    /** Measured blocks share the available height from top to bottom. */
    textPacking: 'distributed-vertical'
    mediaFit: 'contain'
  }
  | {
    variant: 'top-band' | 'bottom-band'
    /** Two or three short measured blocks occupy equal horizontal columns. */
    textPacking: 'horizontal-row'
    mediaFit: 'contain'
  }

/**
 * Academic patterns are semantic geometry recipes, not aliases for concrete
 * layout IDs. A later catalog can reuse a pattern with a different variant
 * without adding ID conditionals to measurement or compilation.
 */
export type AcademicNarrativeLayoutPattern =
  | 'statement-focus'
  | 'metric-focus'
  | 'metric-delta'
  | 'quote-callout'
  | 'assertion-evidence'
  | 'claim-evidence-implication'
  | 'result-limitation-asymmetric'
  | 'definition-example'
  | 'chart-hero-annotated'
  | 'chart-with-interpretation'
  | 'chart-comparison-with-verdict'
  | 'two-visuals-with-verdict'
  | 'process-four-to-six'
  | 'timeline-milestones'
  | 'study-design-flow'
  | 'conceptual-framework'
  | 'paired-evidence-explained'
  | 'chart-metrics-summary'
  | 'metric-small-multiples'
  | 'findings-synthesis'
  | 'visual-center-annotations'

export type AcademicTableLayoutPattern =
  | 'table-full'
  | 'table-with-takeaway'
  | 'ablation-table-delta'

export type AcademicLayoutPattern = AcademicNarrativeLayoutPattern | AcademicTableLayoutPattern

export interface AcademicTableRecipeMetadata {
  /** The table stays a native editable a:tbl object. */
  nativeObject: true
  /** Guardrails mirrored by selector preflight and the native renderer. */
  maxColumns: 8
  maxRows: 12
  /** Takeaway copy remains a stable-ref-backed merged native bottom row. */
  takeawayPlacement?: 'native-bottom-row'
  /** Highlight meaning is redundant: renderer-owned fill plus bold text. */
  highlightEncoding?: 'fill-and-bold'
}

export interface AcademicRecipeMetadata {
  pattern: AcademicLayoutPattern
  /** Flow and framework recipes may encode only the supplied block order. */
  sequenceSource?: 'block-order'
  /** Deterministic geometry variant; never free-form model geometry. */
  variant?: 'balanced' | 'asymmetric' | 'vertical' | 'horizontal' | 'radial'
  /** Required only by the three native academic table patterns. */
  table?: AcademicTableRecipeMetadata
}

export type LayoutListStyle = 'bullet' | 'number' | 'check'
export type LayoutDensity = 'low' | 'medium' | 'high'
export type LayoutSemanticRole =
  | 'opening'
  | 'navigation'
  | 'transition'
  | 'statement'
  | 'list'
  | 'process'
  | 'evidence'
  | 'comparison'
  | 'references'
  | 'closing'
  | 'metric'
  | 'definition'
  | 'discussion'
  | 'quote'
  | 'interpretation'
  | 'verdict'
  | 'limitation'
  | 'timeline'
  | 'study-design'
  | 'framework'

export interface LayoutCountConstraint {
  min?: number
  max: number
}

export interface LayoutUnitConstraint {
  max: number
}

export interface LayoutConstraints {
  slideTypes: NormalizedSlideType[]
  textBlocks: LayoutCountConstraint
  visuals: LayoutCountConstraint
  charts: LayoutCountConstraint
  textUnits: LayoutUnitConstraint
  titleUnits: LayoutUnitConstraint
  /** Future block contracts can opt in without changing the compiler API. */
  blockKinds?: string[]
  /** Semantic emphasis roles accepted by this layout, once normalized upstream. */
  presentationRoles?: string[]
  /** Semantic roles that must occur, with explicit cardinality. */
  requiredPresentationRoles?: Record<string, LayoutCountConstraint>
  /** Block kinds that must occur, with explicit cardinality. */
  requiredBlockKinds?: Record<string, LayoutCountConstraint>
  /** Reserved for MetricBlock-aware recipes. Existing layouts leave it unset. */
  metricCount?: LayoutCountConstraint
  /** Native academic table cardinality and conservative geometry bounds. */
  tableCount?: LayoutCountConstraint
  tableColumnCount?: LayoutCountConstraint
  /** Includes caption/header/takeaway rows, matching the native a:tbl object. */
  tableNativeRowCount?: LayoutCountConstraint
  tableTakeawayCount?: LayoutCountConstraint
  /** Counts tables with at least one addressed row, column, or cell. */
  tableHighlightCount?: LayoutCountConstraint
  /**
   * Generated supporting images are opt-in. A layout that omits this field is
   * evidence-only and cannot accidentally receive an LLM illustration.
   */
  supportingIllustrationCount?: LayoutCountConstraint
}

export interface LayoutSurfaceBandRecipe {
  insetY: number
  padding: number
}

export interface LayoutNotesRecipe {
  minHeight: number
  maxHeight: number
  heightPerBlock: number
  maxColumns: 1 | 2
}

export interface LayoutRecipe {
  kind: LayoutRecipeKind
  /** Compatibility-facing composition; media-side carries its side separately. */
  composition: LayoutComposition
  titleLines: 1 | 2
  columns?: 1 | 2 | 3
  /** Finite, renderer-owned arrangements for exactly three editable text points. */
  trioArrangement?: 'label-rows' | 'feature-top' | 'feature-left' | 'feature-right' | 'signature-side'
  /** Editable text-frame treatment, independent of the deck-assigned side ornament. */
  trioSignatureStyle?: 'flow' | 'spine' | 'folded' | 'corners' | 'numbered'
    | 'outline' | 'heading-rule' | 'opposite-corners' | 'top-band'
  listStyle?: LayoutListStyle
  mediaPosition?: 'left' | 'right'
  blockAlignment?: 'top' | 'balanced'
  exactTextBlocks?: number
  surfaceBand?: LayoutSurfaceBandRecipe
  notes?: LayoutNotesRecipe
  decorationRole?: 'cover' | 'section' | 'content' | 'list' | 'figure' | 'end'
  /** Suppress the vertical title accent when a content band owns the emphasis. */
  titleAccent?: 'bar-and-rule' | 'rule-only'
  /** Present exactly when kind is `academic`. */
  academic?: AcademicRecipeMetadata
  /** Present exactly when kind is `supporting-illustration`. */
  supportingIllustration?: SupportingIllustrationRecipeMetadata
  /** Typed composition variants for cover, contents, section, and end pages. */
  special?: SpecialRecipeMetadata
}

export interface LayoutScoreAffinity {
  contentWithVisual?: number
  contentMultiText?: number
  contentSingleText?: number
  contentTable?: number
  contentTableWithTakeaway?: number
  contentHighlightedTable?: number
  nonContent?: number
  sourceIndexParity?: 'even' | 'odd'
}

export interface LayoutSelectionMetadata {
  family: string
  silhouette: string
  semanticRoles?: LayoutSemanticRole[]
  density: LayoutDensity
  variantGroup?: string
  allowedThemeIds?: string[]
  /** Signature treatment is allowed at most once in the whole deck. */
  oncePerDeckKey?: string
  /** Layout is eligible only when the active theme declares every capability. */
  requiredThemeCapabilities?: string[]
  /** Layout is ineligible when the active theme declares any capability. */
  excludedThemeCapabilities?: string[]
  scoreAffinity?: LayoutScoreAffinity
}

export interface LayoutQaMetadata {
  decorationBudget: 'content' | 'special'
  titlePolicy: 'none' | 'shared-zone'
  minMediaHeight?: number
  expectedTextBlocks?: number
}

export interface LayoutDefinitionInput {
  id: string
  name: string
  constraints: LayoutConstraints
  recipe: LayoutRecipe
  selection: LayoutSelectionMetadata
  qa: LayoutQaMetadata
}

/**
 * LayoutDefinition is the v2 source of truth. Deprecated top-level fields are
 * derived projections retained for v1-shaped metadata consumers only.
 */
export interface LayoutDefinition extends LayoutDefinitionInput {
  schemaVersion: typeof CONSTRAINED_LAYOUT_SCHEMA_VERSION
  /** @deprecated Read `selection.family`. */
  family: string
  /** @deprecated Read `recipe.composition`. */
  composition: LayoutComposition
  /** @deprecated Read `constraints.slideTypes`. */
  slideTypes: NormalizedSlideType[]
  /** @deprecated Read `constraints.textBlocks.max`. */
  maxTextBlocks: number
  /** @deprecated Read `constraints.textBlocks.min`. */
  minTextBlocks?: number
  /** @deprecated Read `constraints.visuals.max`. */
  maxVisuals: number
  /** @deprecated Read `constraints.charts.max`. */
  maxCharts: number
  /** @deprecated Read `constraints.textUnits.max`. */
  maxTextUnits: number
  /** @deprecated Read `constraints.titleUnits.max`. */
  maxTitleUnits: number
  /** @deprecated Read `recipe.titleLines`. */
  titleLines: 1 | 2
  /** @deprecated Read `recipe.columns`. */
  columns?: 1 | 2 | 3
  /** @deprecated Read `recipe.listStyle`. */
  listStyle?: LayoutListStyle
  /** @deprecated Read `recipe.decorationRole`. */
  decorationVariant?: 'cover' | 'section' | 'content' | 'list' | 'figure' | 'end'
}

/** Compatibility name used by the existing DeepSeek and validation modules. */
export type LayoutTemplate = LayoutDefinition

export function defineLayoutDefinition(input: LayoutDefinitionInput): LayoutDefinition {
  const { constraints, recipe, selection } = input
  if (recipe.kind === 'academic' && !recipe.academic) {
    throw new Error(`${input.id}: academic recipe requires typed academic metadata`)
  }
  if (recipe.kind !== 'academic' && recipe.academic) {
    throw new Error(`${input.id}: academic metadata is only valid for academic recipes`)
  }
  if (recipe.kind === 'supporting-illustration' && !recipe.supportingIllustration) {
    throw new Error(`${input.id}: supporting-illustration recipe requires typed supportingIllustration metadata`)
  }
  if (recipe.kind !== 'supporting-illustration' && recipe.supportingIllustration) {
    throw new Error(`${input.id}: supportingIllustration metadata is only valid for supporting-illustration recipes`)
  }
  if (recipe.trioArrangement && (recipe.kind !== 'text-grid' || recipe.exactTextBlocks !== 3)) {
    throw new Error(`${input.id}: trioArrangement requires a text-grid recipe with exactly three blocks`)
  }
  if (recipe.trioSignatureStyle && recipe.trioArrangement !== 'signature-side') {
    throw new Error(`${input.id}: trioSignatureStyle requires the signature-side arrangement`)
  }
  if (recipe.trioArrangement === 'signature-side' && !recipe.trioSignatureStyle) {
    throw new Error(`${input.id}: signature-side arrangement requires trioSignatureStyle`)
  }
  const specialKinds = new Set<LayoutRecipeKind>(['cover', 'contents', 'section', 'end'])
  if (recipe.special && !specialKinds.has(recipe.kind)) {
    throw new Error(`${input.id}: special metadata is only valid for cover, contents, section, and end recipes`)
  }
  const tablePatterns = new Set<AcademicLayoutPattern>(['table-full', 'table-with-takeaway', 'ablation-table-delta'])
  if (recipe.kind === 'academic' && recipe.academic) {
    const isTablePattern = tablePatterns.has(recipe.academic.pattern)
    if (isTablePattern && !recipe.academic.table) {
      throw new Error(`${input.id}: academic table pattern requires typed table metadata`)
    }
    if (!isTablePattern && recipe.academic.table) {
      throw new Error(`${input.id}: academic table metadata is only valid for table patterns`)
    }
  }
  return {
    ...input,
    schemaVersion: CONSTRAINED_LAYOUT_SCHEMA_VERSION,
    family: selection.family,
    composition: recipe.composition,
    slideTypes: constraints.slideTypes,
    maxTextBlocks: constraints.textBlocks.max,
    ...(constraints.textBlocks.min === undefined ? {} : { minTextBlocks: constraints.textBlocks.min }),
    maxVisuals: constraints.visuals.max,
    maxCharts: constraints.charts.max,
    maxTextUnits: constraints.textUnits.max,
    maxTitleUnits: constraints.titleUnits.max,
    titleLines: recipe.titleLines,
    ...(recipe.columns === undefined ? {} : { columns: recipe.columns }),
    ...(recipe.listStyle === undefined ? {} : { listStyle: recipe.listStyle }),
    ...(recipe.decorationRole === undefined ? {} : { decorationVariant: recipe.decorationRole }),
  }
}

export interface LayoutFeatures {
  slideType: NormalizedSlideType
  titleUnits: number
  textBlockCount: number
  visualCount: number
  chartCount: number
  totalTextUnits: number
  hasCaption: boolean
  language: 'zh' | 'en' | 'mixed'
  blockKindCounts: Record<string, number>
  presentationRoleCounts: Record<string, number>
  metricCount: number
  tableCount: number
  /** Maximum column count among table blocks; zero when no table exists. */
  tableColumnCount: number
  /** Maximum native row count among table blocks; zero when no table exists. */
  tableNativeRowCount: number
  tableTakeawayCount: number
  tableHighlightCount: number
  supportingIllustrationCount: number
}

export interface LayoutBinding {
  slotId: string
  contentRef?: string
  blockRef?: string
  assetId?: string
}

export interface ConstrainedPagePlanV3 {
  version: 3
  slideId: string
  themeId: string
  themeVersion: string
  layoutId: string
  variant?: string
  /** Renderer-owned, persisted combination choice; never requested from the LLM. */
  trioOrnamentId?: ThreePointOrnamentId
  bindings: LayoutBinding[]
  selectorMode: LayoutSelectorMode
}

export interface CompiledPage {
  spec: PageSpecV2
  plan: ConstrainedPagePlanV3
  titleBox?: ElementBox
}

export type QualityStatus = 'pass' | 'needsVisualReview'

export interface LayoutMediaCheck {
  assetId: string
  ratio?: number
  displayedHeight?: number
  frameUtilization?: number
  status: QualityStatus
  reasons: string[]
}

export interface LayoutQualityChecks {
  media: LayoutMediaCheck[]
  listStyle?: LayoutListStyle
  decorationCount: number
}

export interface LayoutDeckMetadata {
  slideId: string
  layoutId: string
  variant?: string
  trioOrnamentId?: ThreePointOrnamentId
  selectorMode: LayoutSelectorMode
  qualityStatus: QualityStatus
  checks: LayoutQualityChecks
}
