import type { NormalizedDeckPlan, NormalizedSlide } from '../contracts.ts'
import type { ThemePack } from '../theme/contracts.ts'
import { getBuiltinLayout, LAYOUT_CATALOG } from './builtins.ts'
import type { ConstrainedPagePlanV3, LayoutFeatures, LayoutSelectorMode, LayoutTemplate } from './contracts.ts'
import { analyzeSlideFeatures } from './features.ts'
import { assessMediaReadability, type MediaLayoutKind } from './media-readability.ts'
import { measureLayout, measureSlideTitleFit } from './measurement.ts'
import { isThreePointOrnamentId } from './signature-ornaments.ts'
import { applyEnglishTypography, hasEnglishTypography } from '../theme/english-typography.ts'

function titleCandidateEligible(
  slide: NormalizedSlide,
  layout: LayoutTemplate,
  theme: ThemePack | undefined,
): boolean {
  if (!slide.titleRef) return true
  if (hasEnglishTypography(theme) && layout.recipe.special) return true
  return measureSlideTitleFit(slide, layout, theme).fits
}

function supportingIllustrationCandidateEligible(
  slide: NormalizedSlide,
  layout: LayoutTemplate,
  theme: ThemePack | undefined,
): boolean {
  if (layout.recipe.kind !== 'supporting-illustration') return true
  const images = slide.blocks.filter((block) => block.kind === 'image')
  const ordinaryText = slide.blocks.filter((block) => block.kind === 'text')
  if (
    images.length !== 1 ||
    images[0]!.visualRole !== 'supporting-illustration' ||
    images[0]!.titleRef ||
    images[0]!.bodyRef ||
    ordinaryText.length < 2 ||
    ordinaryText.length > 3 ||
    ordinaryText.some((block) => !block.titleRef && !block.bodyRef)
  ) return false

  const measurement = measureLayout(slide, layout, theme)
  const content = measurement.contentBox
  if (!content || measurement.textFrames.length !== ordinaryText.length || measurement.mediaFrames.length !== 1) return false
  return measurement.textFrames.every((frame) =>
    frame.x >= content.x &&
    frame.y >= content.y &&
    frame.x + frame.w <= content.x + content.w &&
    frame.y + frame.h <= content.y + content.h)
}

function mediaLayoutKind(layout: LayoutTemplate): MediaLayoutKind {
  if (layout.recipe.kind === 'media-side') return 'side'
  if (layout.recipe.kind === 'media-full') return 'full'
  if (layout.recipe.kind === 'media-grid') return 'grid'
  if (layout.recipe.kind === 'academic') {
    const pattern = layout.recipe.academic?.pattern
    if (pattern === 'chart-comparison-with-verdict' || pattern === 'two-visuals-with-verdict' || pattern === 'paired-evidence-explained') return 'grid'
    if (pattern === 'assertion-evidence' || pattern === 'claim-evidence-implication' || pattern === 'chart-hero-annotated' || pattern === 'visual-center-annotations') return 'side'
    return 'full'
  }
  return 'primary'
}

function candidateMediaFrames(
  slide: NormalizedSlide,
  layout: LayoutTemplate,
  theme: ThemePack | undefined,
): Map<string, { width: number; height: number }> {
  const measurement = measureLayout(slide, layout, theme)
  return new Map(measurement.mediaFrames.map((frame) => [frame.blockId, {
    width: Math.max(1, frame.box.w),
    height: Math.max(1, frame.box.h),
  }]))
}

function mediaCandidateEligible(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  layout: LayoutTemplate,
  theme: ThemePack | undefined,
): boolean {
  const imageBlocks = slide.blocks.filter((block) => block.kind === 'image')
  if (!imageBlocks.length || (!layout.recipe.kind.startsWith('media') && layout.recipe.kind !== 'academic')) return true
  const frames = candidateMediaFrames(slide, layout, theme)
  const kind = mediaLayoutKind(layout)
  return imageBlocks.every((block) => {
    const frame = frames.get(block.id)
    if (!frame) return false
    const asset = deck.assets[block.assetId]
    const assessment = assessMediaReadability({
      imageWidth: asset?.width,
      imageHeight: asset?.height,
      frameWidth: frame.width,
      frameHeight: frame.height,
      layout: kind,
      thresholds: theme?.tokens.media.readability,
    })
    // A two-column grid is not useful when `contain` makes each paper figure
    // too shallow to read. Reject it so wide evidence pairs select the stacked
    // grid; one-column/full-width layouts remain eligible for visual review.
    const academicGrid = layout.recipe.kind === 'academic' && (
      layout.recipe.academic?.pattern === 'two-visuals-with-verdict' ||
      layout.recipe.academic?.pattern === 'chart-comparison-with-verdict' ||
      layout.recipe.academic?.pattern === 'paired-evidence-explained'
    )
    if ((layout.recipe.kind === 'media-grid' && (layout.recipe.columns ?? 2) > 1 || academicGrid) && assessment.status !== 'pass') return false
    if (!assessment.eligible && hasEnglishTypography(theme) && layout.recipe.kind === 'media-side'
      && assessment.displayedHeight !== undefined) {
      // The old wide-image exclusion must not force an even smaller figure
      // above long English notes. Relax it only for a larger contain result;
      // text compilation still chooses among the existing valid recipes.
      const fullLayouts = LAYOUT_CATALOG.filter(candidate => candidate.recipe.kind === 'media-full'
        && themeCompatible(candidate, theme) && compatible(candidate, analyzeSlideFeatures(deck, slide), theme)
        && titleCandidateEligible(slide, candidate, theme))
      const fullHeights = fullLayouts.map(candidate => {
        const fullFrame = candidateMediaFrames(slide, candidate, theme).get(block.id)
        return fullFrame && assessMediaReadability({ imageWidth: asset?.width, imageHeight: asset?.height,
          frameWidth: fullFrame.width, frameHeight: fullFrame.height, layout: 'full' }).displayedHeight
      }).filter((height): height is number => height !== undefined)
      if (fullHeights.length && assessment.displayedHeight > Math.max(...fullHeights)) return true
    }
    return assessment.eligible
  })
}

function themeCompatible(layout: LayoutTemplate, theme: ThemePack | undefined): boolean {
  const allowedIds = layout.selection.allowedThemeIds
  if (allowedIds && (!theme || !allowedIds.includes(theme.manifest.id))) return false
  const active = new Set(theme?.manifest.capabilities ?? [])
  const required = layout.selection.requiredThemeCapabilities ?? []
  const excluded = layout.selection.excludedThemeCapabilities ?? []
  if (required.length && (!theme || required.some((capability) => !active.has(capability)))) return false
  if (excluded.some((capability) => active.has(capability))) return false
  return true
}

/**
 * Renderer-owned semantic locks are intentionally finite and coordinate-free.
 * A body followed by a callout is a comparison-to-conclusion argument: keeping
 * both text blocks in one balanced row preserves their relationship and gives
 * their headings one shared baseline. Explicit upstream preferences still win.
 */
export function effectivePreferredLayoutId(
  slide: NormalizedSlide,
  candidates?: readonly LayoutTemplate[],
): string | undefined {
  if (slide.preferredLayoutId) return slide.preferredLayoutId
  if (
    slide.type === 'content' &&
    slide.blocks.length === 2 &&
    slide.blocks.every((block) => block.kind === 'text') &&
    slide.blocks[0]?.kind === 'text' &&
    slide.blocks[0].presentationRole === 'body' &&
    slide.blocks[1]?.kind === 'text' &&
    slide.blocks[1].presentationRole === 'callout'
  ) {
    const rendererPreference = 'text-two-balanced'
    if (!candidates || candidates.some((candidate) => candidate.id === rendererPreference)) return rendererPreference
  }
  return undefined
}

export function candidateLayouts(deck: NormalizedDeckPlan, slide: NormalizedSlide, theme?: ThemePack): LayoutTemplate[] {
  if (theme) theme = applyEnglishTypography(theme, deck.templateLanguage)
  const features = analyzeSlideFeatures(deck, slide)
  const compatibleLayouts = LAYOUT_CATALOG.filter((layout) =>
    themeCompatible(layout, theme) &&
    compatible(layout, features, theme) &&
    titleCandidateEligible(slide, layout, theme) &&
    supportingIllustrationCandidateEligible(slide, layout, theme) &&
    mediaCandidateEligible(deck, slide, layout, theme))
  // A two-line title template deliberately moves the content baseline. It is
  // an overflow variant, not a visual preference: whenever a compatible
  // one-line template exists, neither the deterministic selector nor DeepSeek
  // may choose a taller title zone for a short title.
  const oneLineVariantGroups = new Set(compatibleLayouts.flatMap((layout) =>
    layout.recipe.titleLines === 1 && layout.selection.variantGroup
      ? [layout.selection.variantGroup]
      : []))
  return compatibleLayouts.filter((layout) =>
    layout.recipe.titleLines === 1 ||
    !layout.selection.variantGroup ||
    !oneLineVariantGroups.has(layout.selection.variantGroup))
}

export function compatible(layout: LayoutTemplate, features: LayoutFeatures, theme?: ThemePack): boolean {
  const constraints = layout.constraints
  if (!constraints.slideTypes.includes(features.slideType)) return false
  if (features.textBlockCount < (constraints.textBlocks.min ?? 0)) return false
  if (features.textBlockCount > constraints.textBlocks.max) return false
  if (features.visualCount < (constraints.visuals.min ?? 0) || features.visualCount > constraints.visuals.max) return false
  if (features.chartCount < (constraints.charts.min ?? 0) || features.chartCount > constraints.charts.max) return false
  // English capacity is decided by measured word wrapping in the actual
  // frames. Chinese character budgets are not an English page-length limit.
  if (features.totalTextUnits > constraints.textUnits.max && !hasEnglishTypography(theme)) return false
  if (features.titleUnits > constraints.titleUnits.max && !hasEnglishTypography(theme)) return false
  // Existing media layouts are evidence-only by default. Generated supporting
  // illustrations must opt into an explicit cardinality contract.
  if (features.supportingIllustrationCount > 0 && !constraints.supportingIllustrationCount) return false
  if (constraints.supportingIllustrationCount) {
    const count = constraints.supportingIllustrationCount
    if (features.supportingIllustrationCount < (count.min ?? 0) || features.supportingIllustrationCount > count.max) return false
  }
  if (constraints.blockKinds) {
    const acceptedKinds = new Set(constraints.blockKinds)
    if (Object.entries(features.blockKindCounts).some(([kind, count]) => count > 0 && !acceptedKinds.has(kind))) return false
  }
  if (constraints.presentationRoles) {
    const acceptedRoles = new Set(constraints.presentationRoles)
    if (Object.entries(features.presentationRoleCounts).some(([role, count]) => count > 0 && !acceptedRoles.has(role))) return false
  }
  if (constraints.requiredPresentationRoles) {
    for (const [role, count] of Object.entries(constraints.requiredPresentationRoles)) {
      const actual = features.presentationRoleCounts[role] ?? 0
      if (actual < (count.min ?? 0) || actual > count.max) return false
    }
  }
  if (constraints.requiredBlockKinds) {
    for (const [kind, count] of Object.entries(constraints.requiredBlockKinds)) {
      const actual = features.blockKindCounts[kind] ?? 0
      if (actual < (count.min ?? 0) || actual > count.max) return false
    }
  }
  if (constraints.metricCount) {
    if (features.metricCount < (constraints.metricCount.min ?? 0) || features.metricCount > constraints.metricCount.max) return false
  }
  const tableConstraints: Array<[number, typeof constraints.tableCount]> = [
    [features.tableCount, constraints.tableCount],
    [features.tableColumnCount, constraints.tableColumnCount],
    [features.tableNativeRowCount, constraints.tableNativeRowCount],
    [features.tableTakeawayCount, constraints.tableTakeawayCount],
    [features.tableHighlightCount, constraints.tableHighlightCount],
  ]
  for (const [actual, constraint] of tableConstraints) {
    if (constraint && (actual < (constraint.min ?? 0) || actual > constraint.max)) return false
  }
  return true
}

function layoutScore(layout: LayoutTemplate, features: LayoutFeatures, sourceIndex: number): number {
  const constraints = layout.constraints
  const capacity =
    (constraints.textBlocks.max - features.textBlockCount) * 9 +
    (constraints.visuals.max - features.visualCount) * 6 +
    (constraints.textUnits.max - features.totalTextUnits) / 100
  const affinity = layout.selection.scoreAffinity
  const matchingComposition =
    features.slideType === 'content' && features.tableCount > 0
      ? features.tableHighlightCount > 0
        ? affinity?.contentHighlightedTable ?? 56
        : features.tableTakeawayCount > 0
          ? affinity?.contentTableWithTakeaway ?? 52
          : affinity?.contentTable ?? 48
      : features.slideType === 'content' && features.visualCount > 0
      ? affinity?.contentWithVisual ?? (layout.recipe.kind.startsWith('media') ? 30 : 0)
      : features.slideType === 'content'
        ? features.textBlockCount >= 2
          ? affinity?.contentMultiText ?? (layout.recipe.kind === 'text-list' ? 34 : layout.recipe.kind === 'text-grid' ? 28 : 0)
          : affinity?.contentSingleText ?? (layout.recipe.kind === 'text-grid' ? 30 : layout.recipe.kind === 'text-list' ? 26 : 0)
        : affinity?.nonContent ?? 40
  const parity = affinity?.sourceIndexParity
  const variety = parity && ((parity === 'even') === (sourceIndex % 2 === 0)) ? 2 : 0
  return matchingComposition - Math.max(0, capacity) * 0.08 + variety
}

export function chooseDeterministicLayout(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme?: ThemePack,
  prevalidatedCandidates?: LayoutTemplate[],
): LayoutTemplate {
  const features = analyzeSlideFeatures(deck, slide)
  const candidates = prevalidatedCandidates ?? candidateLayouts(deck, slide, theme)
  if (!candidates.length) {
    throw new Error(`${slide.id}: no constrained layout can satisfy ${JSON.stringify(features)}`)
  }
  const preferredLayoutId = effectivePreferredLayoutId(slide, candidates)
  if (preferredLayoutId) {
    const preferred = candidates.find((candidate) => candidate.id === preferredLayoutId)
    if (!preferred) {
      throw new Error(`${slide.id}: preferred layout ${preferredLayoutId} is not compatible with ${JSON.stringify(features)}`)
    }
    return preferred
  }
  const effectiveTheme = theme && applyEnglishTypography(theme, deck.templateLanguage)
  const mediaScores = new Map<string, number>()
  if (hasEnglishTypography(effectiveTheme) && features.visualCount === 1) {
    const image = slide.blocks.find(block => block.kind === 'image' && block.visualRole !== 'supporting-illustration')
    if (image?.kind === 'image') {
      const asset = deck.assets[image.assetId]
      for (const candidate of candidates) {
        if (candidate.recipe.kind !== 'media-full' && candidate.recipe.kind !== 'media-side') continue
        const frame = candidateMediaFrames(slide, candidate, effectiveTheme).get(image.id)
        if (!frame) continue
        const result = assessMediaReadability({ imageWidth: asset?.width, imageHeight: asset?.height,
          frameWidth: frame.width, frameHeight: frame.height, layout: mediaLayoutKind(candidate) })
        if (result.displayedHeight !== undefined) mediaScores.set(candidate.id, result.displayedHeight)
      }
    }
  }
  const maximum = Math.max(1, ...mediaScores.values())
  const score = (layout: LayoutTemplate) => layoutScore(layout, features, slide.sourceIndex)
    + (mediaScores.get(layout.id) ?? 0) / maximum * 20
  return [...candidates].sort((a, b) => score(b) - score(a) || a.id.localeCompare(b.id))[0]!
}

export function bindingsForSlide(slide: NormalizedSlide): ConstrainedPagePlanV3['bindings'] {
  const bindings: ConstrainedPagePlanV3['bindings'] = []
  const used = new Set<string>()
  const addText = (slotId: string, ref: string | undefined) => {
    if (!ref || used.has(`text:${ref}`)) return
    used.add(`text:${ref}`)
    bindings.push({ slotId, contentRef: ref })
  }
  addText('title', slide.titleRef)
  addText('subtitle', slide.subtitleRef)
  if (slide.coverInfoRefs) {
    addText('cover-guide-label', slide.coverInfoRefs.guideLabelRef)
    addText('cover-guide-text', slide.coverInfoRefs.guideTextRef)
    addText('cover-institution', slide.coverInfoRefs.institutionRef)
    addText('cover-presenter', slide.coverInfoRefs.presenterRef)
    addText('cover-supervisor', slide.coverInfoRefs.supervisorRef)
    addText('cover-defense-date', slide.coverInfoRefs.defenseDateRef)
  }
  slide.navigationItemRefs?.forEach((ref, index) => addText(`navigation-item-${index + 1}`, ref))
  slide.blocks.forEach((block, index) => {
    const prefix = `${block.kind}-${index + 1}`
    if (block.kind === 'reference') {
      addText(`${prefix}-body`, block.bodyRef)
      return
    }
    if (block.kind === 'metric') {
      addText(`${prefix}-value`, block.valueRef)
      addText(`${prefix}-unit`, block.unitRef)
      addText(`${prefix}-label`, block.labelRef)
      addText(`${prefix}-context`, block.contextRef)
      addText(`${prefix}-comparison`, block.comparisonRef)
      return
    }
    if (block.kind === 'table') {
      addText(`${prefix}-caption`, block.captionRef)
      block.headerRefs.forEach((ref, column) => addText(`${prefix}-header-${column + 1}`, ref))
      block.cellRefs.forEach((row, rowIndex) => row.forEach((ref, columnIndex) =>
        addText(`${prefix}-cell-${rowIndex + 1}-${columnIndex + 1}`, ref ?? undefined)))
      addText(`${prefix}-takeaway`, block.takeawayRef)
      bindings.push({ slotId: `${prefix}-table`, blockRef: block.id })
      return
    }
    addText(`${prefix}-title`, block.titleRef)
    addText(`${prefix}-body`, block.bodyRef)
    if (block.kind === 'image') bindings.push({ slotId: `${prefix}-media`, assetId: block.assetId })
    if (block.kind === 'chart') bindings.push({ slotId: `${prefix}-media`, blockRef: block.id })
  })
  Object.keys(slide.derivedContentRefs).forEach((ref, index) => addText(`derived-${index + 1}`, ref))
  return bindings
}

export function makeConstrainedPagePlan(
  slide: NormalizedSlide,
  themeId: string,
  themeVersion: string,
  layoutId: string,
  selectorMode: LayoutSelectorMode,
): ConstrainedPagePlanV3 {
  if (!getBuiltinLayout(layoutId)) throw new Error(`${slide.id}: unknown layoutId ${layoutId}`)
  return {
    version: 3,
    slideId: slide.id,
    themeId,
    themeVersion,
    layoutId,
    bindings: bindingsForSlide(slide),
    selectorMode,
  }
}

export function validateConstrainedPagePlan(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  plan: ConstrainedPagePlanV3,
  expectedTheme: { id: string; version: string },
  theme?: ThemePack,
): string[] {
  const errors: string[] = []
  if (plan.version !== 3) errors.push('constrained plan version must be 3')
  if (plan.slideId !== slide.id) errors.push(`constrained plan slideId must be ${slide.id}`)
  if (plan.themeId !== expectedTheme.id || plan.themeVersion !== expectedTheme.version) {
    errors.push(`constrained plan theme must be ${expectedTheme.id}@${expectedTheme.version}`)
  }
  const candidates = candidateLayouts(deck, slide, theme)
  if (!candidates.some((layout) => layout.id === plan.layoutId)) errors.push(`layoutId ${plan.layoutId} is not a valid candidate`)
  if (plan.trioOrnamentId !== undefined) {
    if (!isThreePointOrnamentId(plan.trioOrnamentId)) errors.push('trioOrnamentId must name an approved ornament')
    if (!getBuiltinLayout(plan.layoutId)?.recipe.trioSignatureStyle) errors.push('trioOrnamentId requires a signature three-point layout')
  }
  const preferredLayoutId = effectivePreferredLayoutId(slide, candidates)
  if (preferredLayoutId && plan.layoutId !== preferredLayoutId) {
    errors.push(`layoutId ${plan.layoutId} must match preferred layout ${preferredLayoutId}`)
  }
  if (!['deterministic', 'deepseek', 'fallback', 'inline-hint'].includes(plan.selectorMode)) {
    errors.push('selectorMode must be deterministic, deepseek, fallback, or inline-hint')
  }
  if (!Array.isArray(plan.bindings)) {
    errors.push('bindings must be an array')
    return [...new Set(errors)]
  }
  const refs = new Set<string>()
  const assets = new Set<string>()
  const blocks = new Set<string>()
  const slots = new Set<string>()
  for (const binding of plan.bindings) {
    if (!binding.slotId || slots.has(binding.slotId)) errors.push(`duplicate or missing slotId ${binding.slotId || '(empty)'}`)
    slots.add(binding.slotId)
    const count = Number(Boolean(binding.contentRef)) + Number(Boolean(binding.assetId)) + Number(Boolean(binding.blockRef))
    if (count !== 1) errors.push(`binding ${binding.slotId} must target exactly one stable reference`)
    if (binding.contentRef) {
      if (refs.has(binding.contentRef)) errors.push(`duplicate contentRef binding ${binding.contentRef}`)
      refs.add(binding.contentRef)
    }
    if (binding.assetId) {
      // One normalized paper asset may be intentionally reused by more than one
      // image block on the same slide. Slot IDs remain unique, so repeated asset
      // references are deterministic and do not weaken the binding contract.
      assets.add(binding.assetId)
    }
    if (binding.blockRef) {
      if (blocks.has(binding.blockRef)) errors.push(`duplicate blockRef binding ${binding.blockRef}`)
      blocks.add(binding.blockRef)
    }
  }
  for (const ref of slide.requiredContentRefs) if (!refs.has(ref)) errors.push(`required contentRef is missing from bindings: ${ref}`)
  for (const assetId of slide.requiredAssetIds) if (!assets.has(assetId)) errors.push(`required assetId is missing from bindings: ${assetId}`)
  for (const blockId of slide.requiredBlockRefs) {
    const block = slide.blocks.find((item) => item.id === blockId)
    if ((block?.kind === 'chart' || block?.kind === 'table') && !blocks.has(blockId)) {
      errors.push(`required ${block.kind} block is missing from bindings: ${blockId}`)
    }
  }
  const expected = bindingsForSlide(slide)
  const key = (binding: ConstrainedPagePlanV3['bindings'][number]) =>
    `${binding.slotId}:${binding.contentRef ? `text=${binding.contentRef}` : binding.assetId ? `asset=${binding.assetId}` : `block=${binding.blockRef || ''}`}`
  const expectedKeys = new Set(expected.map(key))
  const actualKeys = new Set(plan.bindings.map(key))
  if (actualKeys.size !== expectedKeys.size || [...actualKeys].some((item) => !expectedKeys.has(item))) {
    errors.push('bindings must exactly match the renderer-owned stable binding contract')
  }
  return [...new Set(errors)]
}
