import {
  TABLE_MAX_COLUMNS, TABLE_MAX_ROWS, resolveContentRef,
  type NormalizedBlock, type NormalizedDeckPlan, type NormalizedSlide,
  type PageElement, type PageSpecV2, type TableBlock,
} from './contracts.ts'
import { compileConstrainedPage, compileDraftBodyChrome, forumCombinedTitleFontSize } from './layout-template/compile.ts'
import { bindingsForSlide, candidateLayouts, makeConstrainedPagePlan } from './layout-template/select.ts'
import { estimatedTextHeight, measureLayout, measureEnglishMetricMultiples } from './layout-template/measurement.ts'
import type { ConstrainedPagePlanV3, LayoutTemplate } from './layout-template/contracts.ts'
import type { ThemePack } from './theme/contracts.ts'
import { validatePageSpec } from './layout/validate.ts'
import { assertNativeTableCapacity } from './pptx/build.ts'
import { getBuiltinLayout } from './layout-template/builtins.ts'
import { weightedTextUnits } from './layout-template/features.ts'
import { applyEnglishTypography, englishTextHeight, fitEnglishFont, fitEnglishSlideTitle, hasEnglishTypography } from './theme/english-typography.ts'
import { resolveTextStyle } from './style.ts'

export interface DraftRepairRequest {
  slideId: string
  pageType: string
  templateId: string
  language: 'chinese' | 'english'
  reason: string
  texts: Array<{ ref: string; text: string }>
}
export type DraftRepairProvider = (request: DraftRepairRequest) => Promise<Record<string, string>>
export interface DraftPage {
  spec: PageSpecV2
  plan: ConstrainedPagePlanV3
  warnings: string[]
}
export interface DraftRecoveryDecision {
  slideId: string
  sourceIndex: number
  action: 'layout-relaxed' | 'repaired' | 'split' | 'manual-adjustment'
  repairAttempts: number
  repairedContentRefs?: string[]
  outputSlideIds: string[]
}

/** Low-level constrained compilation stays strict; only the delivery coordinator is tolerant. */
function fittingPage(deck: NormalizedDeckPlan, slide: NormalizedSlide, theme: ThemePack): boolean {
  return candidateLayouts(deck, slide, theme).some((layout) => {
    try {
      const compiled = compileConstrainedPage(deck, slide, theme,
        makeConstrainedPagePlan(slide, theme.manifest.id, theme.manifest.version, layout.id, 'deterministic'))
      assertNativeTableCapacity(slide, compiled.spec, theme.style)
      return nativeBindingsFit(slide, compiled.spec, theme)
    } catch { return false }
  })
}

function blockTextRefs(block: NormalizedBlock): string[] {
  if (block.kind === 'reference') return [block.bodyRef]
  if (block.kind === 'metric') return [block.valueRef, block.unitRef, block.labelRef, block.contextRef, block.comparisonRef].filter((ref): ref is string => Boolean(ref))
  if (block.kind === 'table') return [block.captionRef, ...block.headerRefs, ...block.cellRefs.flat(), block.takeawayRef].filter((ref): ref is string => Boolean(ref))
  return [block.titleRef, block.bodyRef].filter((ref): ref is string => Boolean(ref))
}

function repairTexts(slide: NormalizedSlide): DraftRepairRequest['texts'] {
  // Metrics, evidence captions, tables, charts, names, dates and fixed labels
  // are immutable. A repair is not allowed to manufacture missing evidence.
  const refs = [slide.titleRef, slide.subtitleRef, ...slide.blocks.flatMap((block) =>
    block.kind === 'text' ? [block.titleRef, block.bodyRef] : [])]
    .filter((ref): ref is string => Boolean(ref))
  return [...new Set(refs)].map((ref) => ({ ref, text: slide.contentRefs[ref]! }))
    .filter((entry) => typeof entry.text === 'string' && Boolean(entry.text.trim()))
}

function numbers(text: string): string[] {
  return (text.match(/[+\-−]?\d+(?:[.,]\d+)*(?:[eE][+\-−]?\d+)?(?:[ \t]*(?:%|‰))?/g) ?? [])
    .map((token) => token.replace(/[ \t]/g, '')).sort()
}

function acceptRepair(slide: NormalizedSlide, replacements: Record<string, string>): { slide: NormalizedSlide; refs: string[] } {
  const allowed = new Map(repairTexts(slide).map((entry) => [entry.ref, entry.text]))
  if (!replacements || typeof replacements !== 'object' || Array.isArray(replacements)) throw new Error('invalid single-page repair response')
  const refs = Object.keys(replacements)
  if (!refs.length || refs.some((ref) => !allowed.has(ref))) throw new Error('single-page repair changed an unapproved reference')
  for (const ref of refs) {
    const before = allowed.get(ref)!, after = replacements[ref]
    if (typeof after !== 'string' || !after.trim() || after.length > before.length ||
      /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(after) ||
      JSON.stringify(numbers(before)) !== JSON.stringify(numbers(after))) {
      throw new Error('single-page repair must shorten text without changing numeric evidence')
    }
  }
  return { slide: { ...slide, contentRefs: { ...slide.contentRefs, ...replacements } }, refs }
}

function compactProjection(slide: NormalizedSlide): NormalizedSlide {
  // Used ONLY to recover the existing template's geometry. These strings are
  // never built into PPTX: final native objects resolve against the real slide.
  return { ...slide, preferredLayoutId: undefined, derivedContentRefs: { ...slide.derivedContentRefs },
    contentRefs: Object.fromEntries(Object.keys(slide.contentRefs).map((ref) => [ref, 'X'])) }
}

function restoreChineseForumDraftTitle(slide: NormalizedSlide, spec: PageSpecV2, theme: ThemePack): void {
  if (hasEnglishTypography(theme) || !theme.manifest.capabilities?.includes('combined-title-band')
    || (slide.type !== 'content' && slide.type !== 'reference')) return
  const shell = spec.elements.find(element => element.type === 'template-object'
    && element.templateId.startsWith('body-shell-combined-title'))
  if (shell?.type !== 'template-object') return
  const title = shell.bindings.find(binding => binding.slot === 'title')
  const index = shell.bindings.find(binding => binding.slot === 'index')
  if (!title || !index) return
  try {
    // Projection's "X" is geometry only, never the actual heading's size.
    title.fontSizePt = forumCombinedTitleFontSize(slide, title.contentRef, index.contentRef, 36)
  } catch {
    // Reuse the existing native band but split the long Chinese draft title
    // from its number. Keep all source words, the original logo anchor, and
    // readable 32 pt type; this is not another output rejection gate.
    shell.templateId = shell.templateId.endsWith('unbranded') ? 'body-shell-english-unbranded' : 'body-shell-english'
    shell.bindings = []
    shell.h = 112
    shell.placements = [{ slot: 'header-band', x: 0, y: 0, w: 1280, h: 112 }]
    // Source Han CJK's actual glyph bounds are taller than Arial's. Reserve
    // that height only for this two-line draft heading, not for normal pages.
    const body = spec.elements.filter(element => element.type !== 'template-object' && element.y >= 96
      && !(element.type === 'text' && element.styleRole === 'footer'))
    const shift = Math.max(0, 128 - Math.min(...body.map(element => element.y)))
    for (const element of body) element.y += shift
    spec.elements.push(
      { type: 'text', contentRef: index.contentRef, styleRole: 'navigationIndex',
        x: 48, y: 4, w: 88, h: 104, fontFamily: '思源黑体 CN Bold', fontSizePt: 36,
        bold: true, color: '#FFFFFF', valign: 'middle', insetsPt: { l: 0, t: 0, r: 0, b: 0 } },
      { type: 'text', contentRef: title.contentRef, styleRole: 'slideTitle',
        x: 144, y: 4, w: 884, h: 104, fontFamily: '思源黑体 CN Bold', fontSizePt: 32,
        bold: true, color: '#FFFFFF', valign: 'middle', allowMultiLine: true,
        insetsPt: { l: 0, t: 0, r: 0, b: 0 } },
    )
  }
}

function restoreEnglishDraftTypography(slide: NormalizedSlide, spec: PageSpecV2, theme: ThemePack, layout?: LayoutTemplate): void {
  if (!hasEnglishTypography(theme)) return
  // Projection recovers a shell only. Its short placeholder must never decide
  // the final size or heading/body separation for the restored source copy.
  for (const element of spec.elements) {
    if (element.type === 'template-object') for (const binding of element.bindings) {
      if (!binding.box || binding.fontSizePt === undefined) continue
      if (binding.contentRef === slide.titleRef && slide.type !== 'cover' && slide.type !== 'end') {
        binding.fontSizePt = fitEnglishSlideTitle(resolveContentRef(slide, binding.contentRef), binding.box).fontSizePt
        continue
      }
      const minimum = binding.contentRef === slide.titleRef ? slide.type === 'cover' ? 30 : 22 : 14
      binding.fontSizePt = fitEnglishFont(resolveContentRef(slide, binding.contentRef), binding.box,
        binding.fontSizePt, Math.min(binding.fontSizePt, minimum), binding.lineHeight ?? 104, 6, binding.bold ?? false)
    }
    if (element.type === 'text' && element.contentRef === slide.titleRef) {
      const base = element.fontSizePt ?? resolveTextStyle(element.styleRole, theme.style).fontSizePt
      element.fontSizePt = slide.type !== 'cover' && slide.type !== 'end'
        ? fitEnglishSlideTitle(resolveContentRef(slide, element.contentRef), element).fontSizePt
        : fitEnglishFont(resolveContentRef(slide, element.contentRef), element, base, slide.type === 'cover' ? 30 : 22, 104, 4, true)
      element.allowMultiLine = true
    }
  }
  for (const block of slide.blocks) {
    if (block.kind !== 'text' || !block.titleRef || !block.bodyRef) continue
    const title = spec.elements.find((item) => item.type === 'text' && item.contentRef === block.titleRef)
    const body = spec.elements.find((item) => item.type === 'text' && item.contentRef === block.bodyRef)
    if (title?.type !== 'text' || body?.type !== 'text') continue
    const bottom = body.y + body.h
    const size = Math.min(20, title.fontSizePt ?? resolveTextStyle(title.styleRole, theme.style).fontSizePt)
    title.fontSizePt = size
    title.h = Math.min(Math.max(32, englishTextHeight(resolveContentRef(slide, title.contentRef), title.w, size, 108, 0, true)), Math.max(32, bottom - title.y - 40))
    body.y = title.y + title.h + 8
    body.h = Math.max(24, bottom - body.y)
    body.fontSizePt = fitEnglishFont(resolveContentRef(slide, body.contentRef), body, 17, 16, 112)
    title.valign = body.valign = 'top'
  }
  if (layout?.recipe.academic?.pattern === 'metric-small-multiples') {
    const measured = measureLayout(slide, layout, theme).academic!
    const metricRefs = new Set(slide.blocks.filter(block => block.kind === 'metric').flatMap(blockTextRefs))
    // Drop only the optional metric surface, never the shared header or logo.
    spec.elements = spec.elements.filter(element => !(element.type === 'text' && metricRefs.has(element.contentRef))
      && !(element.type === 'shape' && element.decorative && element.fill === theme.tokens.colors.surface))
    for (const slot of measured.slots) if (slot.kind === 'text') spec.elements.push({ type: 'text',
      contentRef: slot.contentRef, styleRole: slot.styleRole, ...slot.box, align: slot.align, valign: slot.valign,
      fontSizePt: slot.fontSizePt, allowMultiLine: true })
  }
}

function nativeBindingsFit(slide: NormalizedSlide, spec: PageSpecV2, theme: ThemePack): boolean {
  return spec.elements.every((element) => element.type !== 'template-object' || element.bindings.every((binding) => {
    const value = resolveContentRef(slide, binding.contentRef)
    if (!value) return true
    // Missing box means retain the source object's own typography/geometry.
    // A universal character cutoff falsely rejects legitimate native labels.
    // Actual recipe capacity is checked separately, including on projections.
    if (!binding.box) return true
    const role = binding.contentRef === slide.titleRef ? slide.type === 'cover' ? 'deckTitle' : 'slideTitle' : 'body'
    return estimatedTextHeight(value, role, binding.box.w, theme, binding.fontSizePt) <= binding.box.h
  }))
}

function projectedPage(deck: NormalizedDeckPlan, slide: NormalizedSlide, theme: ThemePack): DraftPage | undefined {
  const compact = compactProjection(slide)
  const actualEligibleIds = new Set(candidateLayouts(deck, { ...slide, preferredLayoutId: undefined }, theme).map((layout) => layout.id))
  const layouts = candidateLayouts(deck, compact, theme)
    .filter((layout) => !layout.recipe.trioSignatureStyle && layout.recipe.kind !== 'supporting-illustration')
    .sort((a, b) => Number(b.recipe.kind === 'text-list') - Number(a.recipe.kind === 'text-list') || a.id.localeCompare(b.id))
  let first: DraftPage | undefined
  for (const layout of layouts) {
    try {
      const projection = makeConstrainedPagePlan(compact, theme.manifest.id, theme.manifest.version, layout.id, 'fallback')
      const compiled = compileConstrainedPage(deck, compact, theme, projection)
      const spec: PageSpecV2 = { ...compiled.spec, slideId: slide.id }
      restoreChineseForumDraftTitle(slide, spec, theme)
      restoreEnglishDraftTypography(slide, spec, theme, layout)
      // Keep the source chrome, but do not add optional ornaments on a page
      // that is already at risk of overflowing.
      const actual = validatePageSpec(deck, slide, spec, theme.style)
      let tableFits = true
      try { assertNativeTableCapacity(slide, spec, theme.style) } catch { tableFits = false }
      const fits = actualEligibleIds.has(layout.id) && actual.ok && !actual.warnings.length && tableFits && nativeBindingsFit(slide, spec, theme)
      const page: DraftPage = {
        spec: fits ? spec : { ...spec, draftOverflow: true, elements: spec.elements.map((element) =>
          element.type === 'text' && element.contentRef === slide.titleRef
            ? { ...element, ...(!hasEnglishTypography(theme) && !theme.manifest.capabilities?.includes('institutional-report') ? { valign: 'top' as const } : {}), allowMultiLine: true } : element) },
        plan: makeConstrainedPagePlan(slide, theme.manifest.id, theme.manifest.version, layout.id, 'fallback'),
        warnings: fits ? [`${slide.id}: optional decoration/layout capacity relaxed; source content preserved`]
          : [`${slide.id}: editable draft retained full text at readable sizes; manual adjustment may be needed`],
      }
      const validation = validatePageSpec(deck, slide, page.spec, theme.style)
      if (!validation.ok) continue
      if (fits) return page
      first ??= page
    } catch { /* Try another source-compatible recipe; never invent content. */ }
  }
  return first
}

function splitTable(block: TableBlock): TableBlock[] {
  const columnGroups: number[][] = []
  if (block.headerRefs.length <= TABLE_MAX_COLUMNS) columnGroups.push(block.headerRefs.map((_, index) => index))
  else for (let start = 1; start < block.headerRefs.length; start += TABLE_MAX_COLUMNS - 1) {
    columnGroups.push([0, ...Array.from({ length: Math.min(TABLE_MAX_COLUMNS - 1, block.headerRefs.length - start) }, (_, offset) => start + offset)])
  }
  const maxRows = TABLE_MAX_ROWS - 1 - Number(Boolean(block.captionRef)) - Number(Boolean(block.takeawayRef))
  const pieces: TableBlock[] = []
  for (const columns of columnGroups) for (let start = 0; start < block.cellRefs.length; start += maxRows) {
    const rows = block.cellRefs.slice(start, start + maxRows)
    const mapColumn = (column: number): number => columns.indexOf(column)
    const highlight = block.highlight ? {
      ...block.highlight,
      rows: block.highlight.rows?.filter((row) => row >= start && row < start + rows.length).map((row) => row - start),
      columns: block.highlight.columns?.map(mapColumn).filter((column) => column >= 0),
      cells: block.highlight.cells?.filter((cell) => cell.row >= start && cell.row < start + rows.length && mapColumn(cell.column) >= 0)
        .map((cell) => ({ row: cell.row - start, column: mapColumn(cell.column) })),
    } : undefined
    pieces.push({ ...block, id: `${block.id}-part-${pieces.length + 1}`,
      headerRefs: columns.map((column) => block.headerRefs[column]!),
      cellRefs: rows.map((row) => columns.map((column) => row[column]!)), highlight })
  }
  return pieces
}

function splitBlocks(slide: NormalizedSlide): NormalizedSlide[] {
  if (slide.type !== 'content' && slide.type !== 'reference') return [{ ...slide }]
  const blocks = slide.blocks.flatMap((block) => block.kind === 'table' &&
    (block.headerRefs.length > TABLE_MAX_COLUMNS || block.cellRefs.length + 1 + Number(Boolean(block.captionRef)) + Number(Boolean(block.takeawayRef)) > TABLE_MAX_ROWS)
    ? splitTable(block) : [block])
  if (blocks.length <= 3 && blocks.every((block, index) => block === slide.blocks[index])) return [{ ...slide }]
  const groups: NormalizedBlock[][] = []
  for (const block of blocks) {
    const current = groups.at(-1)
    if (!current || current.length >= 3 || block.kind === 'table' || current.some((item) => item.kind === 'table')) groups.push([block])
    else current.push(block)
  }
  return groups.map((group, index) => {
    const refs = new Set([slide.titleRef, slide.subtitleRef, ...group.flatMap(blockTextRefs)].filter(Boolean))
    return { ...slide, id: index === 0 ? slide.id : `${slide.id}-draft-${index + 1}`, preferredLayoutId: undefined,
      blocks: group, requiredBlockRefs: group.map((block) => block.id),
      requiredContentRefs: slide.requiredContentRefs.filter((ref) => refs.has(ref)),
      requiredAssetIds: [...new Set(group.flatMap((block) => block.kind === 'image' ? [block.assetId] : []))] }
  })
}

function plainDraftPage(deck: NormalizedDeckPlan, slide: NormalizedSlide, theme: ThemePack): DraftPage {
  const chrome = (hasEnglishTypography(theme) || theme.manifest.capabilities?.includes('combined-title-band'))
    && (slide.type === 'content' || slide.type === 'reference')
    ? compileDraftBodyChrome(deck, slide, theme) : undefined
  const elements: PageElement[] = chrome?.elements ?? []
  const add = (ref: string | undefined, y: number, h: number, title = false) => {
    if (ref) elements.push({ type: 'text', contentRef: ref, styleRole: title ? 'slideTitle' : 'body',
      x: 72, y, w: 1136, h, valign: 'top', allowMultiLine: true })
  }
  if (!chrome) add(slide.titleRef, 32, 88, true)
  const metrics = chrome ? slide.blocks.filter(block => block.kind === 'metric') : []
  const metricRefs = new Set(metrics.flatMap(blockTextRefs))
  const items = [...new Set(slide.requiredContentRefs.filter((ref) => ref !== slide.titleRef && !metricRefs.has(ref)))]
  const tables = slide.blocks.filter((block) => block.kind === 'table')
  const tableRefs = new Set(tables.flatMap(blockTextRefs))
  const refs = items.filter((ref) => !tableRefs.has(ref))
  const visuals = slide.blocks.filter((block) => block.kind === 'image' || block.kind === 'chart' || block.kind === 'table')
  const count = Math.max(1, refs.length + visuals.length + Number(metrics.length > 0))
  const rowHeight = Math.min(500, (chrome?.content.h ?? 528) / count)
  let y = chrome?.content.y ?? 136
  if (metrics.length && chrome) {
    const measured = measureEnglishMetricMultiples(slide, metrics, { ...chrome.content, h: rowHeight }, theme)
    for (const slot of measured.slots) if (slot.kind === 'text') elements.push({ type: 'text', contentRef: slot.contentRef,
      styleRole: slot.styleRole, ...slot.box, fontSizePt: slot.fontSizePt, align: slot.align, valign: slot.valign, allowMultiLine: true })
    y = Math.max(y + rowHeight, ...measured.slots.map(slot => slot.box.y + slot.box.h)) + 12
  }
  // A metric group may need more than its initial row share. Keep every
  // remaining native object on the canvas; long draft copy can still be
  // adjusted manually instead of failing on invalid box coordinates.
  const remainingRowHeight = metrics.length && chrome
    ? Math.max(1, (chrome.content.y + chrome.content.h - y) / Math.max(1, refs.length + visuals.length)) : rowHeight
  for (const ref of refs) { add(ref, y, Math.max(1, remainingRowHeight - 8)); y += remainingRowHeight }
  for (const block of visuals) {
    const box = { x: 72, y, w: 1136, h: Math.max(1, remainingRowHeight - 8) }
    elements.push(block.kind === 'image' ? { type: 'image', assetId: block.assetId, fit: 'contain', ...box }
      : { type: block.kind === 'table' ? 'table' : 'chart', blockRef: block.id, ...box })
    y += remainingRowHeight
  }
  const spec: PageSpecV2 = { version: 2, slideId: slide.id, background: theme.style.background, elements, draftOverflow: true }
  if (chrome) {
    restoreChineseForumDraftTitle(slide, spec, theme)
    restoreEnglishDraftTypography(slide, spec, theme)
  }
  const validation = validatePageSpec(deck, slide, spec, theme.style)
  if (!validation.ok) throw new Error(`${slide.id}: draft still has invalid data or references: ${validation.errors.join('; ')}`)
  // This is an explicit emergency treatment, not a claim that a normal catalog
  // candidate fits. It keeps native editable objects and the original refs.
  return { spec, plan: { version: 3, slideId: slide.id, themeId: theme.manifest.id, themeVersion: theme.manifest.version,
    layoutId: 'draft-editable', bindings: bindingsForSlide(slide), selectorMode: 'fallback' },
    warnings: [`${slide.id}: source shell could not fit; plain editable draft supplied for manual adjustment`] }
}

export async function prepareDraftDeck(deck: NormalizedDeckPlan, theme: ThemePack, options: {
  repairProvider?: DraftRepairProvider
  onProgress?: (event: { slideId: string; detail: string }) => void
} = {}): Promise<{ deck: NormalizedDeckPlan; pages: Map<string, DraftPage>; decisions: DraftRecoveryDecision[]; warnings: string[] }> {
  theme = applyEnglishTypography(theme, deck.templateLanguage)
  const pages = new Map<string, DraftPage>(), decisions: DraftRecoveryDecision[] = [], warnings: string[] = []
  const slides: NormalizedSlide[] = []
  for (const original of deck.slides) {
    if (fittingPage(deck, original, theme)) { slides.push(original); continue }
    let slide = original
    let projected = projectedPage(deck, slide, theme)
    if (projected && !projected.spec.draftOverflow) {
      pages.set(slide.id, projected); slides.push(slide); warnings.push(...projected.warnings)
      decisions.push({ slideId: original.id, sourceIndex: original.sourceIndex, action: 'layout-relaxed', repairAttempts: 0, outputSlideIds: [slide.id] })
      continue
    }
    let attempts = 0
    const tableRequiresSplit = slide.blocks.some((block) => block.kind === 'table' &&
      (block.headerRefs.length > TABLE_MAX_COLUMNS || block.cellRefs.length + 1 + Number(Boolean(block.captionRef)) + Number(Boolean(block.takeawayRef)) > TABLE_MAX_ROWS))
    const strictProjection = projected ? validatePageSpec(deck, slide, { ...projected.spec, draftOverflow: undefined }, theme.style) : undefined
    const textNeedsRepair = !projected || strictProjection!.errors.some((error) => /^contentRef .* (needs about|is a one-line title)/.test(error))
      || !nativeBindingsFit(slide, projected.spec, theme)
      || Boolean(slide.titleRef && weightedTextUnits(resolveContentRef(slide, slide.titleRef)) >
        (getBuiltinLayout(projected.plan.layoutId)?.constraints.titleUnits.max ?? 80))
    // Row/column counts and scientific table cells are immutable. Asking an
    // LLM to shorten an already fitting heading cannot solve those failures.
    if (!tableRequiresSplit && textNeedsRepair && options.repairProvider && repairTexts(slide).length) {
      attempts = 1
      options.onProgress?.({ slideId: slide.id, detail: 'Trying one targeted upstream text repair' })
      try {
        const repaired = acceptRepair(slide, await options.repairProvider({ slideId: slide.id, pageType: slide.type,
          templateId: theme.manifest.id, language: deck.templateLanguage ?? (deck.language === 'en' ? 'english' : 'chinese'),
          reason: 'Page text exceeds readable template capacity. Shorten only supplied text; preserve all numeric evidence.', texts: repairTexts(slide) }))
        if (fittingPage(deck, repaired.slide, theme)) {
          slide = repaired.slide
          slides.push(slide)
          warnings.push(`${slide.id}: upstream shortened only this page; review the editable draft against the source`)
          decisions.push({ slideId: original.id, sourceIndex: original.sourceIndex, action: 'repaired', repairAttempts: attempts,
            repairedContentRefs: repaired.refs, outputSlideIds: [slide.id] })
          continue
        }
        // A successful but still over-capacity repair must not replace the
        // original copy. Final manual fallback keeps every original string.
        warnings.push(`${slide.id}: targeted repair did not fit; original text restored for draft delivery`)
      } catch {
        warnings.push(`${slide.id}: targeted upstream repair unavailable or rejected; original text preserved`)
      }
    }
    const pieces = splitBlocks(slide)
    for (const piece of pieces) {
      if (!fittingPage(deck, piece, theme)) {
        projected = projectedPage(deck, piece, theme) ?? plainDraftPage(deck, piece, theme)
        pages.set(piece.id, projected)
        warnings.push(...projected.warnings)
        if (projected.spec.draftOverflow) piece.notes = `${piece.notes ?? ''}\n[Editable draft] Text may overflow. Adjust manually; no source text or numbers were truncated.`.trim()
      }
      slides.push(piece)
    }
    if (pieces.length > 1) warnings.push(`${original.id}: split into ${pieces.length} editable pages; all source text, rows and numbers preserved`)
    decisions.push({ slideId: original.id, sourceIndex: original.sourceIndex, action: pieces.length > 1 ? 'split' : 'manual-adjustment',
      repairAttempts: attempts, outputSlideIds: pieces.map((piece) => piece.id) })
  }
  return { deck: { ...deck, slides }, pages, decisions, warnings }
}
