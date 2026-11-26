import { createHash } from 'node:crypto'
import type { DraftPage } from '../draft-recovery.ts'
import type { NormalizedDeckPlan, NormalizedSlide, PageElement, PageSpecV2 } from '../contracts.ts'
import {
  type ConstrainedPagePlanV3,
  type LayoutDeckMetadata,
  type LayoutMediaCheck,
  type LayoutTemplate,
  type LayoutStrategy,
  type QualityStatus,
} from '../layout-template/contracts.ts'
import { compileConstrainedPage } from '../layout-template/compile.ts'
import { getBuiltinLayout } from '../layout-template/builtins.ts'
import { THREE_POINT_ORNAMENT_IDS, type ThreePointOrnamentId } from '../layout-template/signature-ornaments.ts'
import {
  optimizeDeckLayouts,
  type DeckLayoutSelectionSource,
  type OptimizedDeckLayoutResult,
} from '../layout-template/deck-optimize.ts'
import { assessMediaReadability, type MediaLayoutKind } from '../layout-template/media-readability.ts'
import { measureLayout } from '../layout-template/measurement.ts'
import { peerTypographyGroups } from '../layout-template/peer-typography.ts'
import {
  assessDeckQualityV3,
  type DeckQualityReportV3,
  type LayoutQualityRecipeV3,
} from '../layout-template/quality-v3.ts'
import {
  candidateLayouts,
  chooseDeterministicLayout,
  effectivePreferredLayoutId,
  makeConstrainedPagePlan,
  validateConstrainedPagePlan,
} from '../layout-template/select.ts'
import type { ThemePack } from '../theme/contracts.ts'
import { validatePageSpec } from './validate.ts'

export type LayoutMode = 'deterministic'

export interface LayoutDeckOptions {
  theme: ThemePack
  /** Optional content-stage preferences; never bypass candidate or deck-level validation. */
  layoutHints?: Readonly<Record<string, string>>
  /** Prevalidated renderer-owned draft pages; never accepted from an LLM. */
  draftPages?: ReadonlyMap<string, DraftPage>
  onProgress?: (event: { page: number; total: number; slideId: string; mode: LayoutMode }) => void
}

export interface LayoutDeckResult {
  pages: PageSpecV2[]
  warnings: string[]
  strategy: LayoutStrategy
  plans?: ConstrainedPagePlanV3[]
  metadata: LayoutDeckMetadata[]
  /** Present for constrained-v3; captures local preference versus the final deck-level choice. */
  selectionTrace?: LayoutSelectionTrace[]
  /** Present for constrained-v3; hard-lock/single-candidate exceptions remain explicit. */
  optimization?: OptimizedDeckLayoutResult
  /** Automated geometry/font checks and the separate human-visual-review state. */
  qualityV3?: DeckQualityReportV3
  /** Content-derived seed for repeatable, independent frame/ornament assignment. */
  compositionSeed?: string
}

export interface LayoutSelectionTrace {
  slideId: string
  localLayoutId: string
  finalLayoutId: string
  silhouette: string
  semanticKey: string
  source: DeckLayoutSelectionSource | 'draft-recovery'
  selectorMode: ConstrainedPagePlanV3['selectorMode']
  candidateCount: number
  semanticCandidateCount: number
  cacheHit: boolean
  changedByDeckOptimizer: boolean
  trioOrnamentId?: ThreePointOrnamentId
}

interface RenderedConstrainedPage {
  spec: PageSpecV2
  plan: ConstrainedPagePlanV3
  metadata: LayoutDeckMetadata
}

interface LocalConstrainedSelection {
  slide: NormalizedSlide
  candidates: LayoutTemplate[]
  localPlan: ConstrainedPagePlanV3
  semanticKey: string
  semanticCandidates: LayoutTemplate[]
  cacheHit: boolean
  warnings: string[]
  hardLockedLayoutId?: string
}

const CACHE_FORMAT_VERSION = 9
const CONSTRAINED_SELECTION_PROMPT_VERSION = 3

function digest(value: unknown): string {
  return createHash('sha256').update(JSON.stringify(value)).digest('hex')
}

function rounded(value: number | undefined, digits = 3): number | undefined {
  return value === undefined ? undefined : Number(value.toFixed(digits))
}

function mediaKindForLayout(layoutId: string): MediaLayoutKind {
  const composition = getBuiltinLayout(layoutId)?.recipe.composition
  if (composition === 'media-left' || composition === 'media-right') return 'side'
  if (composition === 'media-full') return 'full'
  if (composition === 'media-grid') return 'grid'
  return 'primary'
}

function normalizedSemanticRoles(layout: LayoutTemplate): string {
  return [...(layout.selection.semanticRoles ?? [])].sort().join('+') || 'unspecified'
}

/**
 * Diversity may only move within an explicitly equivalent semantic group.
 * Existing list layouts historically shared one broad variantGroup, so the
 * native marker kind is part of the key to prevent process -> check/bullet
 * substitutions that would change meaning.
 */
function semanticKeyFor(layout: LayoutTemplate): string {
  const group = layout.selection.variantGroup ?? layout.selection.family
  const listKind = layout.recipe.listStyle
    ? `|list:${layout.recipe.listStyle ?? 'none'}`
    : ''
  return `${group}|roles:${normalizedSemanticRoles(layout)}${listKind}`
}

function qualityForPage(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  spec: PageSpecV2,
  layoutId: string,
  theme?: ThemePack,
): { qualityStatus: QualityStatus; checks: LayoutDeckMetadata['checks'] } {
  const kind = mediaKindForLayout(layoutId)
  const media: LayoutMediaCheck[] = spec.elements
    .filter((element): element is Extract<PageElement, { type: 'image' }> => (
      element.type === 'image' && !element.decorative
    ))
    .map((element) => {
      const asset = deck.assets[element.assetId]
      const assessment = assessMediaReadability({
        imageWidth: asset?.width,
        imageHeight: asset?.height,
        frameWidth: element.w,
        frameHeight: element.h,
        layout: kind,
        thresholds: theme?.tokens.media.readability,
      })
      return {
        assetId: element.assetId,
        ...(assessment.ratio === undefined ? {} : { ratio: rounded(assessment.ratio, 3) }),
        ...(assessment.displayedHeight === undefined ? {} : { displayedHeight: rounded(assessment.displayedHeight, 1) }),
        ...(assessment.frameUtilization === undefined ? {} : { frameUtilization: rounded(assessment.frameUtilization, 3) }),
        status: assessment.status,
        reasons: assessment.reasons,
      }
    })
  const layout = getBuiltinLayout(layoutId)
  const decorationCount = spec.elements.filter((element) => element.type === 'shape' && element.decorative).length
  const hasGeneratedIllustration = slide.blocks.some(
    (block) => block.kind === 'image' && block.visualRole === 'supporting-illustration',
  )
  const qualityStatus: QualityStatus = hasGeneratedIllustration || media.some((check) => check.status === 'needsVisualReview')
    ? 'needsVisualReview'
    : 'pass'
  return {
    qualityStatus,
    checks: {
      media,
      ...(layout?.recipe.listStyle ? { listStyle: layout.recipe.listStyle } : {}),
      decorationCount,
    },
  }
}

function qualityRecipeFor(
  slide: NormalizedSlide,
  layout: LayoutTemplate,
  theme: ThemePack,
  legacyQualityStatus: QualityStatus,
): LayoutQualityRecipeV3 {
  const measurement = measureLayout(slide, layout, theme)
  const special = layout.recipe.kind === 'cover' || layout.recipe.kind === 'section' || layout.recipe.kind === 'end'
  const media = measurement.mediaFrames.length > 0
  const references = layout.recipe.kind === 'references'
  const academicPattern = layout.recipe.academic?.pattern
  const intentionallySparse = layout.selection.density === 'low'
    && academicPattern !== undefined
    && ['statement-focus', 'metric-focus', 'metric-delta', 'quote-callout'].includes(academicPattern)
  const bottomSynthesis = academicPattern === 'findings-synthesis'
  const baseThresholds: LayoutQualityRecipeV3['thresholds'] = special
    ? {
        minForegroundHeightRatio: 0.14,
        minForegroundFootprintRatio: 0.08,
        minForegroundAreaRatio: 0.025,
        maxVerticalCenterOffsetRatio: null,
        maxWhitespaceAsymmetryRatio: null,
      }
    : intentionallySparse
      ? {
          minForegroundHeightRatio: 0.16,
          minForegroundFootprintRatio: 0.08,
          minForegroundAreaRatio: 0.025,
          maxVerticalCenterOffsetRatio: 0.18,
          maxWhitespaceAsymmetryRatio: 0.26,
        }
      : bottomSynthesis
        ? { maxVerticalCenterOffsetRatio: 0.13, maxWhitespaceAsymmetryRatio: 0.25 }
        : references
          ? {
              minForegroundHeightRatio: 0.22,
              minForegroundFootprintRatio: 0.12,
              minForegroundAreaRatio: 0.04,
              maxVerticalCenterOffsetRatio: 0.16,
              maxWhitespaceAsymmetryRatio: 0.24,
            }
          : media
            ? {
                minForegroundHeightRatio: 0.42,
                minForegroundFootprintRatio: 0.24,
                minForegroundAreaRatio: 0.12,
                maxVerticalCenterOffsetRatio: 0.14,
                maxWhitespaceAsymmetryRatio: 0.2,
              }
            : undefined
  const formalDefense = theme.manifest.capabilities?.includes('formal-defense') ?? false
  const formalSpecialChrome = formalDefense && Boolean(layout.recipe.special)
  const formalMinimums = formalDefense
    ? formalSpecialChrome
      ? {
          // These are the renderer-owned lower bounds for long, sourced
          // academic titles; short reference copy still keeps its source size.
          deckTitle: 34,
          deckSubtitle: 18,
          slideTitle: 26,
          sectionTitle: layout.recipe.special?.pattern === 'numbered-rail-section' ? 26 : 48,
          sectionSubtitle: layout.recipe.special?.pattern === 'numbered-rail-section' ? 14 : 18,
        }
      : { slideTitle: 26 }
    : undefined
  const institutionalReport = theme.manifest.capabilities?.includes('institutional-report') ?? false
  const institutionalSpecialChrome = institutionalReport && Boolean(layout.recipe.special)
  const institutionalMinimums = institutionalReport
    ? institutionalSpecialChrome
      ? {
          deckSubtitle: 16,
          sectionTitle: 23,
          sectionSubtitle: 12,
          bodyTitle: 13,
          navigationIndex: 20,
          sectionIndex: 20,
        }
      : {
          // The institutional title fitter has a controlled 29pt floor for
          // near-boundary one-line CJK/Latin titles. Keep QA aligned with that
          // renderer-owned rule instead of reporting accepted titles as errors.
          slideTitle: 29,
          bodyTitle: 20,
          callout: 22,
        }
    : undefined
  const themeMinimums = formalMinimums ?? institutionalMinimums
  // The purchased reference places a distinct synthesis statement beneath a
  // large evidence field. Its measured 25.6% top/bottom difference is an
  // intentional silhouette, so retain a narrow theme-specific tolerance
  // instead of weakening the universal findings-synthesis recipe.
  const institutionalThresholds = institutionalReport && bottomSynthesis
    ? { maxWhitespaceAsymmetryRatio: 0.27 }
    : undefined
  return {
    id: `${layout.id}@qa-v3`,
    peerTypographyGroups: peerTypographyGroups(slide, layout),
    contentRegion: measurement.contentBox ?? theme.tokens.geometry.safeArea,
    ignoredStyleRoles: ['footer'],
    thresholds: baseThresholds || themeMinimums || institutionalThresholds
      ? {
          ...baseThresholds,
          ...institutionalThresholds,
          ...(themeMinimums ? { minimumFontSizeByRole: themeMinimums } : {}),
        }
      : undefined,
    forceVisualReview: legacyQualityStatus === 'needsVisualReview'
      || slide.blocks.some((block) => block.kind === 'image' && block.visualRole === 'supporting-illustration'),
  }
}

function metadataFor(
  plan: ConstrainedPagePlanV3,
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  spec: PageSpecV2,
  theme: ThemePack,
): LayoutDeckMetadata {
  return {
    slideId: plan.slideId,
    layoutId: plan.layoutId,
    ...(plan.variant ? { variant: plan.variant } : {}),
    ...(plan.trioOrnamentId ? { trioOrnamentId: plan.trioOrnamentId } : {}),
    selectorMode: plan.selectorMode,
    ...qualityForPage(deck, slide, spec, plan.layoutId, theme),
  }
}

function localSelection(
  slide: NormalizedSlide,
  candidates: LayoutTemplate[],
  plan: ConstrainedPagePlanV3,
  cacheHit: boolean,
  warnings: string[] = [],
  hardLockedLayoutId?: string,
): LocalConstrainedSelection {
  const selectedLayout = candidates.find((candidate) => candidate.id === plan.layoutId)
  if (!selectedLayout) throw new Error(`${slide.id}: local layout ${plan.layoutId} is not an eligible candidate`)
  const semanticKey = semanticKeyFor(selectedLayout)
  const semanticCandidates = candidates.filter((candidate) => semanticKeyFor(candidate) === semanticKey)
  if (!semanticCandidates.length) throw new Error(`${slide.id}: local layout has no semantic-equivalent candidate group`)
  return {
    slide,
    candidates,
    localPlan: plan,
    semanticKey,
    semanticCandidates,
    cacheHit,
    warnings,
    ...(hardLockedLayoutId ? { hardLockedLayoutId } : {}),
  }
}

function compilableCandidates(deck: NormalizedDeckPlan, slide: NormalizedSlide, theme: ThemePack): LayoutTemplate[] {
  return candidateLayouts(deck, slide, theme).filter((layout) => {
    try {
      const plan = makeConstrainedPagePlan(
        slide, theme.manifest.id, theme.manifest.version, layout.id, 'deterministic',
      )
      compileConstrainedPage(deck, slide, theme, plan)
      return true
    } catch {
      return false
    }
  })
}

function preferredThreePointPreset(
  slide: NormalizedSlide,
  candidates: LayoutTemplate[],
  selectedLayoutId: string,
): string | undefined {
  if (
    slide.preferredLayoutId ||
    slide.type !== 'content' ||
    slide.blocks.length !== 3 ||
    !slide.blocks.every((block) => block.kind === 'text' && block.titleRef && block.bodyRef)
  ) return undefined
  const selected = candidates.find((candidate) => candidate.id === selectedLayoutId)
  if (!selected || !(
    selected.selection.family === 'text' ||
    selected.selection.family === 'text-stack' ||
    (selected.selection.family === 'list' && selected.recipe.listStyle === 'bullet')
  )) return undefined
  return candidates.find((candidate) => candidate.recipe.trioSignatureStyle === 'flow')?.id
    ?? candidates.find((candidate) => candidate.recipe.trioSignatureStyle)?.id
    ?? candidates.find((candidate) => candidate.recipe.trioArrangement
      && candidate.selection.family === selected.selection.family
      && candidate.recipe.listStyle === selected.recipe.listStyle)?.id
    ?? candidates.find((candidate) => candidate.recipe.trioArrangement)?.id
}

function threePointOptimizationCandidates(local: LocalConstrainedSelection): LayoutTemplate[] {
  const choices = local.semanticCandidates
  if (
    local.hardLockedLayoutId ||
    local.localPlan.selectorMode === 'inline-hint' ||
    local.slide.type !== 'content' ||
    local.slide.blocks.length !== 3 ||
    !local.slide.blocks.every((block) => block.kind === 'text')
  ) return choices
  const dedicated = choices.filter((choice) => choice.recipe.trioArrangement)
  return dedicated.length ? dedicated : choices
}

function threePointVarietyChoices(selections: LocalConstrainedSelection[], seed: string) {
  const useCount = new Map<string, number>()
  const usageKey = (choice: LayoutTemplate): string => choice.recipe.trioSignatureStyle ?? choice.id
  const isSignature = (choice: LayoutTemplate): boolean => Boolean(choice.recipe.trioSignatureStyle)
  let remaining = THREE_POINT_ORNAMENT_IDS.length
  let reservedForLocks = selections.filter((local) => local.hardLockedLayoutId
    && getBuiltinLayout(local.hardLockedLayoutId)?.recipe.trioSignatureStyle).length
  if (reservedForLocks > remaining) throw new Error('More hard-locked three-point pages than unique approved ornaments')
  let previousFrame: string | undefined
  return selections.map((local) => {
    let choices = threePointOptimizationCandidates(local)
    const isThreePoint = local.slide.type === 'content' &&
      local.slide.blocks.length === 3 &&
      local.slide.blocks.every((block) => block.kind === 'text' || block.kind === 'reference')
    let selected = local.localPlan.layoutId
    const locked = local.hardLockedLayoutId ? choices.find((choice) => choice.id === local.hardLockedLayoutId) : undefined
    const hinted = local.localPlan.selectorMode === 'inline-hint' ? choices.find((choice) => choice.id === selected) : undefined
    if (locked) {
      choices = [locked]
      selected = locked.id
      if (isSignature(locked)) { reservedForLocks -= 1; remaining -= 1 }
    } else if (isThreePoint) {
      const signatures = choices.filter(isSignature)
      // Reserve a unique ornament before optimizing. Do not multiply candidates
      // by 24: text fit and picture assignment are independent decisions.
      if (signatures.length && remaining > reservedForLocks && (!hinted || isSignature(hinted))) {
        choices = signatures
        remaining -= 1
        const nonAdjacent = choices.filter((choice) => usageKey(choice) !== previousFrame)
        if (nonAdjacent.length) choices = nonAdjacent
      } else {
        choices = choices.filter((choice) => !isSignature(choice))
        if (!choices.length) throw new Error(`${local.slide.id}: unique ornament pool exhausted and no fitting generic layout exists`)
      }
      if (hinted && choices.some((choice) => choice.id === hinted.id)) selected = hinted.id
      else selected = [...choices].sort((a, b) =>
        (useCount.get(usageKey(a)) ?? 0) - (useCount.get(usageKey(b)) ?? 0)
        || digest([seed, 'frame', local.slide.id, usageKey(a)]).localeCompare(digest([seed, 'frame', local.slide.id, usageKey(b)]), 'en')
        || a.id.localeCompare(b.id, 'en'))[0]!.id
    }
    const selectedLayout = choices.find((choice) => choice.id === selected)!
    const key = usageKey(selectedLayout)
    useCount.set(key, (useCount.get(key) ?? 0) + 1)
    previousFrame = selectedLayout.recipe.trioSignatureStyle
    return { candidates: choices, preferred: selected }
  })
}

function selectLocalConstrainedPage(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme: ThemePack,
  layoutHint?: string,
): LocalConstrainedSelection {
  const candidates = compilableCandidates(deck, slide, theme)
  if (!candidates.length) throw new Error(`${slide.id}: no compilable constrained layout candidates`)
  const preferredLayoutId = effectivePreferredLayoutId(slide, candidates)
  const hasPreferredLayout = Boolean(preferredLayoutId)
  const hintedLayoutId = layoutHint?.trim()
  const titleVariant = hintedLayoutId
    ? hintedLayoutId.endsWith('-title-two-line')
      ? hintedLayoutId.slice(0, -'-title-two-line'.length)
      : `${hintedLayoutId}-title-two-line`
    : undefined
  // The model should express a treatment preference, not estimate title fit.
  // The renderer may select the matching one/two-line member of that treatment.
  const validHint = hasPreferredLayout
    ? undefined
    : [hintedLayoutId, titleVariant].find((id) => id && candidates.some((candidate) => candidate.id === id))
  const hintWarnings = hintedLayoutId && !hasPreferredLayout && !validHint
    ? [`content-stage layout hint ${hintedLayoutId} was ineligible; deterministic selection used`]
    : []
  const selected: { layoutId: string; warnings: string[] } = validHint
    ? { layoutId: validHint, warnings: [] }
    : { layoutId: chooseDeterministicLayout(deck, slide, theme, candidates).id, warnings: hintWarnings }
  const selectorMode = hasPreferredLayout ? 'deterministic' : validHint ? 'inline-hint' : hintWarnings.length ? 'fallback' : 'deterministic'
  const plan = makeConstrainedPagePlan(
    slide,
    theme.manifest.id,
    theme.manifest.version,
    validHint ? selected.layoutId : preferredThreePointPreset(slide, candidates, selected.layoutId) ?? selected.layoutId,
    selectorMode,
  )
  const planErrors = validateConstrainedPagePlan(deck, slide, plan, {
    id: theme.manifest.id,
    version: theme.manifest.version,
  }, theme)
  if (planErrors.length) throw new Error(`${slide.id}: invalid generated constrained plan: ${planErrors.join('; ')}`)
  return localSelection(slide, candidates, plan, false, selected.warnings, preferredLayoutId)
}

export async function layoutDeck(deck: NormalizedDeckPlan, options: LayoutDeckOptions): Promise<LayoutDeckResult> {
  const strategy = 'constrained-v3' as const
  const theme = options.theme

  if (options.draftPages?.size) {
    const normalSlides = deck.slides.filter((slide) => !options.draftPages!.has(slide.id))
    const normal = normalSlides.length ? await layoutDeck({ ...deck, slides: normalSlides }, {
      ...options, draftPages: undefined,
      onProgress: (event) => options.onProgress?.({ ...event, total: deck.slides.length,
        page: deck.slides.findIndex((slide) => slide.id === event.slideId) + 1 }),
    }) : undefined
    const normalIndices = new Map(normalSlides.map((slide, index) => [slide.id, index]))
    const pages: PageSpecV2[] = [], plans: ConstrainedPagePlanV3[] = []
    const metadata: LayoutDeckMetadata[] = [], selectionTrace: LayoutSelectionTrace[] = []
    const warnings = [...(normal?.warnings ?? [])]
    for (const [index, slide] of deck.slides.entries()) {
      const draft = options.draftPages.get(slide.id)
      if (draft) {
        const validation = validatePageSpec(deck, slide, draft.spec, theme!.style)
        if (!validation.ok) throw new Error(`${slide.id}: invalid editable draft: ${validation.errors.join('; ')}`)
        pages.push(draft.spec); plans.push(draft.plan)
        metadata.push({ ...metadataFor(draft.plan, deck, slide, draft.spec, theme!), qualityStatus: 'needsVisualReview' })
        warnings.push(...draft.warnings, ...validation.warnings.map((warning) => `${slide.id}: ${warning}`))
        selectionTrace.push({ slideId: slide.id, localLayoutId: draft.plan.layoutId, finalLayoutId: draft.plan.layoutId,
          silhouette: 'editable-draft', semanticKey: 'draft-recovery', source: 'draft-recovery',
          selectorMode: 'fallback', candidateCount: 0, semanticCandidateCount: 0, cacheHit: false, changedByDeckOptimizer: false })
        options.onProgress?.({ page: index + 1, total: deck.slides.length, slideId: slide.id, mode: 'deterministic' })
      } else {
        const i = normalIndices.get(slide.id)!
        pages.push(normal!.pages[i]!); plans.push(normal!.plans![i]!)
        metadata.push(normal!.metadata[i]!); selectionTrace.push(normal!.selectionTrace![i]!)
      }
    }
    // Subset diversity/QA receipts must not masquerade as whole-deck receipts.
    // Draft pages carry explicit warnings and a mandatory review state instead.
    return { strategy, pages, plans, metadata, selectionTrace, warnings,
      ...(normal?.compositionSeed ? { compositionSeed: normal.compositionSeed } : {}) }
  }

  const warnings: string[] = []
  const resolvedTheme = theme
  const resolvedLocalSelections = deck.slides.map((slide, index) => {
    options.onProgress?.({ page: index + 1, total: deck.slides.length, slideId: slide.id, mode: 'deterministic' })
    const selected = selectLocalConstrainedPage(deck, slide, theme, options.layoutHints?.[slide.id])
    warnings.push(...selected.warnings.map((warning) => `${slide.id}: ${warning}`))
    return selected
  })
  // Exclude mutable derived references, asset caches and timestamps from the seed.
  const compositionSeed = digest({ policy: 'three-point-composition-v1', slides: deck.slides.map((slide) => ({
    id: slide.id, type: slide.type, content: Object.entries(slide.contentRefs).sort(([a], [b]) => a.localeCompare(b, 'en')),
  })) })
  const varietyChoices = threePointVarietyChoices(resolvedLocalSelections, compositionSeed)
  const ornamentOrder = [...THREE_POINT_ORNAMENT_IDS].sort((a, b) =>
    digest([compositionSeed, 'ornament', a]).localeCompare(digest([compositionSeed, 'ornament', b]), 'en'))

  // Phase 2: optimize the full sequence within each page's semantic-equivalent
  // group, then compile only the final choices. preferredLayoutId remains a
  // hard lock; a sole semantic candidate is an explicit, traceable exception.
  const optimization = optimizeDeckLayouts(
    resolvedLocalSelections.map((local, index) => ({
      slideId: local.slide.id,
      candidates: varietyChoices[index]!.candidates.map((candidate) => ({
        layoutId: candidate.id,
        silhouette: candidate.selection.silhouette,
        semanticKey: local.semanticKey,
        baseScore: (candidate.id === varietyChoices[index]!.preferred ? 10 : 0)
          + (local.localPlan.selectorMode === 'inline-hint' && candidate.id === local.localPlan.layoutId ? 8 : 0),
        ...(candidate.selection.oncePerDeckKey ? { oncePerDeckKey: candidate.selection.oncePerDeckKey } : {}),
      })),
      ...(local.hardLockedLayoutId ? { hardLockedLayoutId: local.hardLockedLayoutId } : {}),
      requiredSemanticKey: local.semanticKey,
    })),
    { maxSameLayoutRun: 2, maxSameSilhouetteRun: 3 },
  )

  for (const violation of optimization.violations) {
    const exception = violation.allowedException ? 'allowed exception' : 'constraint violation'
    warnings.push(
      `${violation.slideId}: deck diversity ${exception}: ${violation.kind} ${violation.key} run ${violation.actualRun} exceeds ${violation.limit} (${violation.reason})`,
    )
  }

  let ornamentIndex = 0
  const rendered = optimization.selections.map((selection, index): RenderedConstrainedPage => {
    const local = resolvedLocalSelections[index]!
    if (selection.slideId !== local.slide.id) {
      throw new Error(`deck optimizer returned ${selection.slideId} for page ${index + 1}; expected ${local.slide.id}`)
    }
    const plan = makeConstrainedPagePlan(
      local.slide,
      resolvedTheme.manifest.id,
      resolvedTheme.manifest.version,
      selection.layoutId,
      local.localPlan.selectorMode,
    )
    if (getBuiltinLayout(selection.layoutId)?.recipe.trioSignatureStyle) {
      const ornamentId = ornamentOrder[ornamentIndex++]
      if (!ornamentId) throw new Error(`${local.slide.id}: unique three-point ornament budget exceeded`)
      plan.trioOrnamentId = ornamentId
    }
    const planErrors = validateConstrainedPagePlan(deck, local.slide, plan, {
      id: resolvedTheme.manifest.id,
      version: resolvedTheme.manifest.version,
    }, resolvedTheme)
    if (planErrors.length) {
      throw new Error(`${local.slide.id}: invalid optimized constrained plan: ${planErrors.join('; ')}`)
    }
    const compiled = compileConstrainedPage(deck, local.slide, resolvedTheme, plan)
    return {
      spec: compiled.spec,
      plan,
      metadata: metadataFor(plan, deck, local.slide, compiled.spec, resolvedTheme),
    }
  })

  const selectionTrace: LayoutSelectionTrace[] = optimization.selections.map((selection, index) => {
    const local = resolvedLocalSelections[index]!
    return {
      slideId: selection.slideId,
      localLayoutId: local.localPlan.layoutId,
      finalLayoutId: selection.layoutId,
      silhouette: selection.silhouette,
      semanticKey: local.semanticKey,
      source: selection.source,
      selectorMode: local.localPlan.selectorMode,
      candidateCount: local.candidates.length,
      semanticCandidateCount: local.semanticCandidates.length,
      cacheHit: local.cacheHit,
      changedByDeckOptimizer: selection.layoutId !== local.localPlan.layoutId,
      ...(rendered[index]!.plan.trioOrnamentId ? { trioOrnamentId: rendered[index]!.plan.trioOrnamentId } : {}),
    }
  })

  const qualityV3 = assessDeckQualityV3(
    rendered.map((page, index) => {
      const local = resolvedLocalSelections[index]!
      const selection = optimization.selections[index]!
      const layout = getBuiltinLayout(page.plan.layoutId)
      if (!layout) throw new Error(`${page.plan.slideId}: optimized layout ${page.plan.layoutId} disappeared from catalog`)
      const diversityException = selection.source === 'hard-lock' || selection.source === 'single-candidate'
        ? selection.source
        : undefined
      return {
        page: page.spec,
        layoutId: page.plan.layoutId,
        silhouette: selection.silhouette,
        recipe: qualityRecipeFor(local.slide, layout, resolvedTheme, page.metadata.qualityStatus),
        deckStyle: resolvedTheme.style,
        ...(diversityException ? { diversityException } : {}),
      }
    }),
    { maxSameLayoutRun: 2, maxSameSilhouetteRun: 3 },
  )

  return {
    pages: rendered.map((page) => page.spec),
    warnings,
    strategy,
    plans: rendered.map((page) => page.plan),
    metadata: rendered.map((page) => page.metadata),
    selectionTrace,
    optimization,
    qualityV3,
    compositionSeed,
  }
}
