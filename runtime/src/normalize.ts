import {
  CANVAS_HEIGHT,
  CANVAS_WIDTH,
  type CoverInfoRefs,
  type ChartBlock,
  type EmphasisSpec,
  type ImageBlock,
  type MetricBlock,
  type NormalizedAsset,
  type NormalizedBlock,
  type NormalizedDeckPlan,
  type NormalizedSlide,
  type NormalizedSlideType,
  type ReferenceBlock,
  TABLE_MAX_COLUMNS,
  TABLE_MAX_ROWS,
  type TableBlock,
  type TableCellAddress,
  type TableHighlightSpec,
  type TextBlock,
  type TextPresentationRole,
} from './contracts.ts'
import { coverCreditRef, FIXED_COVER_CREDITS } from './cover-credits.ts'

type JsonObject = Record<string, unknown>

function object(value: unknown): JsonObject {
  return value && typeof value === 'object' && !Array.isArray(value) ? (value as JsonObject) : {}
}

function array(value: unknown): unknown[] {
  return Array.isArray(value) ? value : []
}

function text(value: unknown): string {
  if (value == null) return ''
  const raw = typeof value === 'string' ? value : String(value)
  return raw
    // Some legacy JSON files contain LaTeX commands with a single backslash.
    // JSON then decodes \theta/\beta/\frac as control escapes; recover the
    // unambiguous academic commands before enforcing the XML character set.
    .replace(/\t(?=heta\b)/g, '\\t')
    .replace(/\u0008(?=eta\b)/g, '\\b')
    .replace(/\u000c(?=rac\b)/g, '\\f')
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '\uFFFD')
    .trim()
}

function finiteNumber(value: unknown): number | undefined {
  const n = Number(value)
  return Number.isFinite(n) && n > 0 ? n : undefined
}

function slugPart(value: string): string {
  return value
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[^a-z0-9\u3400-\u9fff]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 32)
}

function languageOf(values: string[]): 'zh' | 'en' | 'mixed' {
  const joined = values.join(' ')
  const cjk = (joined.match(/[\u3400-\u9fff]/g) ?? []).length
  const latin = (joined.match(/[A-Za-z]/g) ?? []).length
  if (cjk > 0 && latin > 0) return cjk >= latin * 0.2 && latin >= cjk * 0.2 ? 'mixed' : cjk > latin ? 'zh' : 'en'
  return cjk > 0 ? 'zh' : 'en'
}

function normalizedType(value: unknown): NormalizedSlideType {
  switch (text(value).toLowerCase()) {
    case 'cover':
      return 'cover'
    case 'contents':
      return 'contents'
    case 'transition':
    case 'section':
      return 'section'
    case 'reference':
      return 'reference'
    case 'end':
      return 'end'
    default:
      return 'content'
  }
}

function uniqueId(preferred: string, used: Set<string>): string {
  const base = preferred || 'asset'
  let candidate = base
  let suffix = 2
  while (used.has(candidate)) candidate = `${base}-${suffix++}`
  used.add(candidate)
  return candidate
}

function itemCharacters(rawItem: unknown): number {
  const item = object(rawItem)
  let count = ['title', 'text', 'value', 'unit', 'label', 'context', 'comparison', 'caption', 'takeaway']
    .reduce((sum, key) => sum + text(item[key]).length, 0)
  if (text(item.kind).toLowerCase() === 'table') {
    const explicitRefs = object(firstDefined(item.contentRefs, item.refs))
    if (Object.keys(explicitRefs).length) {
      return count + Object.values(explicitRefs).reduce<number>((sum, value) => sum + tableCellValue(value).length, 0)
    }
    count += array(firstDefined(item.headers, item.columns)).reduce<number>((sum, value) => sum + tableCellValue(value).length, 0)
    count += array(firstDefined(item.rows, item.data, item.cells)).reduce<number>((sum, rawRow) => {
      const rowObject = object(rawRow)
      const cells = Array.isArray(rawRow) ? rawRow : array(firstDefined(rowObject.cells, rowObject.values, rowObject.data))
      return sum + cells.reduce<number>((rowSum, value) => rowSum + tableCellValue(value).length, 0)
    }, 0)
  }
  return count
}

function isVisualItem(rawItem: unknown): boolean {
  const kind = text(object(rawItem).kind).toLowerCase()
  return kind === 'image' || kind === 'chart' || kind === 'table'
}

/**
 * Keep the upstream copy intact, but split content-heavy legacy slides before
 * assigning stable refs. A single visual plus two concise text blocks is the
 * safe maximum for a 16:9 academic slide at presentation-readable type sizes.
 */
function splitDenseSlides(rawSlides: unknown[]): unknown[] {
  const expanded: unknown[] = []
  for (const rawSlide of rawSlides) {
    const legacy = object(rawSlide)
    const data = object(legacy.data)
    const items = array(data.items)
    // An explicit layout is a hard upstream contract. Splitting it here can
    // silently destroy structures such as 4-6 step processes, timelines, or
    // conceptual frameworks. Preserve the page intact and let constrained
    // candidate validation fail closed if the requested layout cannot fit.
    if (text(data.layoutId || data.layout_id)) {
      expanded.push(rawSlide)
      continue
    }
    if (normalizedType(legacy.type) !== 'content' || items.length <= 1) {
      expanded.push(rawSlide)
      continue
    }

    // A visual evidence group is already a valid semantic slide. Keeping up to
    // four figures together lets the constrained compiler use its editable
    // media-grid templates instead of creating a sequence of image-only pages.
    if (items.length <= 4 && items.every(isVisualItem)) {
      expanded.push(rawSlide)
      continue
    }

    const chunks: unknown[][] = []
    let current: unknown[] = []
    let characters = 0
    let visuals = 0
    for (const item of items) {
      const nextCharacters = itemCharacters(item)
      const nextVisuals = isVisualItem(item) ? 1 : 0
      const visualOnlyGroup = current.length > 0 && current.every(isVisualItem) && nextVisuals === 1
      const exceeds =
        current.length > 0 &&
        ((visualOnlyGroup ? current.length >= 4 : current.length >= 3) ||
          characters + nextCharacters > 300 ||
          (!visualOnlyGroup && visuals + nextVisuals > 1))
      if (exceeds) {
        chunks.push(current)
        current = []
        characters = 0
        visuals = 0
      }
      current.push(item)
      characters += nextCharacters
      visuals += nextVisuals
    }
    if (current.length) chunks.push(current)

    if (chunks.length === 1) {
      expanded.push(rawSlide)
      continue
    }
    for (const chunk of chunks) {
      expanded.push({ ...legacy, data: { ...data, items: chunk } })
    }
  }
  return expanded
}

function addContentRef(
  slide: NormalizedSlide,
  ref: string,
  value: unknown,
  required = true,
): string | undefined {
  const resolved = text(value)
  if (!resolved) return undefined
  slide.contentRefs[ref] = resolved
  if (required) slide.requiredContentRefs.push(ref)
  return ref
}

function firstDefined(...values: unknown[]): unknown {
  return values.find((value) => value !== undefined && value !== null)
}

function textPresentationRole(value: unknown): TextPresentationRole | undefined {
  const role = text(value).toLowerCase()
  return ['body', 'statement', 'callout', 'quote', 'limitation'].includes(role)
    ? (role as TextPresentationRole)
    : undefined
}

function metricPresentationRole(kind: string, value: unknown): MetricBlock['presentationRole'] {
  const role = text(value).toLowerCase()
  return kind === 'delta' || role === 'delta' ? 'delta' : 'metric'
}

function tableCellValue(value: unknown): string {
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    const cell = object(value)
    return text(firstDefined(cell.text, cell.value, cell.label, cell.title))
  }
  return text(value)
}

function tableIndex(value: unknown, name: string, upperBound: number): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0 || value >= upperBound) {
    throw new Error(`${name} must be a zero-based integer below ${upperBound}`)
  }
  return value
}

function tableIndices(value: unknown, name: string, upperBound: number): number[] | undefined {
  if (value === undefined) return undefined
  if (!Array.isArray(value)) throw new Error(`${name} must be an array`)
  const result = value.map((entry, index) => tableIndex(entry, `${name}[${index}]`, upperBound))
  return [...new Set(result)]
}

function tableHighlight(
  rawValue: unknown,
  rowCount: number,
  columnCount: number,
  blockId: string,
): TableHighlightSpec | undefined {
  if (rawValue === undefined) return undefined
  const source = object(rawValue)
  const rows = tableIndices(source.rows, `${blockId}: highlight.rows`, rowCount)
  const columns = tableIndices(source.columns, `${blockId}: highlight.columns`, columnCount)
  let cells: TableCellAddress[] | undefined
  if (source.cells !== undefined) {
    if (!Array.isArray(source.cells)) throw new Error(`${blockId}: highlight.cells must be an array`)
    cells = source.cells.map((rawCell, index) => {
      const pair = Array.isArray(rawCell) ? rawCell : undefined
      const cell = object(rawCell)
      const row = tableIndex(pair ? pair[0] : cell.row, `${blockId}: highlight.cells[${index}].row`, rowCount)
      const column = tableIndex(
        pair ? pair[1] : firstDefined(cell.column, cell.col),
        `${blockId}: highlight.cells[${index}].column`,
        columnCount,
      )
      return { row, column }
    })
    const seen = new Set<string>()
    cells = cells.filter((cell) => {
      const key = `${cell.row}:${cell.column}`
      if (seen.has(key)) return false
      seen.add(key)
      return true
    })
  }
  const styleValue = text(source.style).toLowerCase()
  if (styleValue && styleValue !== 'accent' && styleValue !== 'strong') {
    throw new Error(`${blockId}: highlight.style must be accent or strong`)
  }
  const style = styleValue ? (styleValue as TableHighlightSpec['style']) : undefined
  if (!(rows?.length || columns?.length || cells?.length)) {
    if (style) throw new Error(`${blockId}: highlight.style requires at least one highlighted row, column, or cell`)
    return undefined
  }
  return {
    ...(rows?.length ? { rows } : {}),
    ...(columns?.length ? { columns } : {}),
    ...(cells?.length ? { cells } : {}),
    ...(style ? { style } : {}),
  }
}

function emphasisLevel(value: unknown, fallback: EmphasisSpec['level']): EmphasisSpec['level'] {
  const level = text(value).toLowerCase()
  if (!level) return fallback
  if (level !== 'primary' && level !== 'secondary') throw new Error(`emphasis level must be primary or secondary`)
  return level
}

function nonNegativeInteger(value: unknown, name: string): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0) throw new Error(`${name} must be a non-negative integer`)
  return value
}

function positiveInteger(value: unknown, name: string): number {
  const result = nonNegativeInteger(value, name)
  if (result === 0) throw new Error(`${name} must be greater than zero`)
  return result
}

function normalizeEmphasis(
  rawValue: unknown,
  slide: NormalizedSlide,
  blockId: string,
  refs: Record<string, string | undefined>,
  defaultBlock?: { kind: 'statement' | 'metric' | 'delta' | 'callout'; targetRef: string },
): EmphasisSpec[] | undefined {
  const rawSpecs = rawValue === undefined
    ? []
    : Array.isArray(rawValue)
      ? rawValue
      : [rawValue]
  const specs: EmphasisSpec[] = []

  rawSpecs.forEach((rawSpec, index) => {
    const source = typeof rawSpec === 'string' ? { kind: rawSpec } : object(rawSpec)
    const kind = text(source.kind).toLowerCase()
    if (!kind) throw new Error(`${blockId}: emphasis ${index + 1} is missing kind`)

    const targetKey = text(source.target || source.targetKey)
    const explicitTargetRef = text(source.targetRef)
    const semanticFallback = kind === 'inline'
      ? refs.body || refs.value || refs.title
      : refs.title || refs.value || refs.body
    const targetRef = explicitTargetRef || refs[targetKey] || defaultBlock?.targetRef || semanticFallback
    if (!targetRef || slide.contentRefs[targetRef] === undefined) {
      throw new Error(`${blockId}: emphasis ${index + 1} has an unknown targetRef`)
    }

    if (kind === 'statement' || kind === 'metric' || kind === 'delta' || kind === 'callout') {
      specs.push({
        kind,
        targetRef,
        level: emphasisLevel(source.level, 'primary'),
      })
      return
    }
    if (kind !== 'inline') throw new Error(`${blockId}: unsupported emphasis kind ${kind}`)

    const inlineStyle = text(source.style || source.mode).toLowerCase() || 'accent'
    if (!['strong', 'accent', 'metric'].includes(inlineStyle)) {
      throw new Error(`${blockId}: inline emphasis style must be strong, accent, or metric`)
    }
    const base = {
      kind: 'inline' as const,
      targetRef,
      level: emphasisLevel(source.level, 'secondary'),
      style: inlineStyle as 'strong' | 'accent' | 'metric',
    }

    const rawRange = object(source.range)
    const hasRange = source.range !== undefined || source.start !== undefined || source.length !== undefined
    const explicitRunRef = text(source.runRef)
    const runText = text(firstDefined(source.runText, source.run))
    if (hasRange && (explicitRunRef || runText)) {
      throw new Error(`${blockId}: inline emphasis ${index + 1} must use either range or runRef`)
    }
    if (hasRange) {
      const start = nonNegativeInteger(firstDefined(rawRange.start, source.start), `${blockId}: emphasis range start`)
      const length = positiveInteger(firstDefined(rawRange.length, source.length), `${blockId}: emphasis range length`)
      if (start + length > slide.contentRefs[targetRef]!.length) {
        throw new Error(`${blockId}: emphasis range exceeds targetRef ${targetRef}`)
      }
      specs.push({ ...base, range: { start, length } })
      return
    }

    let runRef = explicitRunRef
    if (runRef && slide.contentRefs[runRef] === undefined) {
      throw new Error(`${blockId}: inline emphasis ${index + 1} has an unknown runRef`)
    }
    if (!runRef && runText) {
      runRef = addContentRef(slide, `${blockId}.emphasis-${String(index + 1).padStart(2, '0')}.run`, runText, false) || ''
    }
    if (!runRef) throw new Error(`${blockId}: inline emphasis ${index + 1} requires range, runRef, or runText`)
    const occurrence = source.occurrence === undefined
      ? undefined
      : positiveInteger(source.occurrence, `${blockId}: inline emphasis occurrence`)
    const target = slide.contentRefs[targetRef]!
    const needle = slide.contentRefs[runRef]!
    if (occurrence === undefined && target.indexOf(needle) !== target.lastIndexOf(needle)) {
      throw new Error(`${blockId}: runRef ${runRef} occurs more than once in ${targetRef}; occurrence is required`)
    }
    let found = -1
    let cursor = 0
    const wanted = occurrence ?? 1
    for (let count = 1; count <= wanted; count++) {
      found = target.indexOf(needle, cursor)
      if (found < 0) break
      cursor = found + Math.max(1, needle.length)
    }
    if (found < 0) throw new Error(`${blockId}: runRef ${runRef} does not resolve inside targetRef ${targetRef}`)
    specs.push({ ...base, runRef, ...(occurrence === undefined ? {} : { occurrence }) })
  })

  if (defaultBlock && !specs.some((spec) => spec.kind !== 'inline' && spec.targetRef === defaultBlock.targetRef)) {
    specs.unshift({ ...defaultBlock, level: 'primary' })
  }
  if (specs.filter((spec) => spec.level === 'primary').length > 1) {
    throw new Error(`${blockId}: at most one primary emphasis is allowed`)
  }
  if (specs.filter((spec) => spec.level === 'secondary').length > 2) {
    throw new Error(`${blockId}: at most two secondary emphases are allowed`)
  }
  return specs.length ? specs : undefined
}

function addAsset(
  assets: Record<string, NormalizedAsset>,
  usedAssetIds: Set<string>,
  slideId: string,
  source: JsonObject,
  preferredId: string,
): string | undefined {
  const src = text(source.src || source.url || source.path || source.original_path)
  if (!src) return undefined
  const requested = slugPart(text(source.id)) || preferredId
  const existing = Object.values(assets).find((asset) => asset.src === src)
  if (existing) return existing.id
  const id = uniqueId(requested, usedAssetIds)
  assets[id] = {
    id,
    src,
    width: finiteNumber(source.width),
    height: finiteNumber(source.height),
    alt: text(source.alt) || undefined,
    caption: text(source.caption || source.text || source.title) || undefined,
    sourceSlideId: slideId,
  }
  return id
}

export interface NormalizationOptions {
  tolerateStyleErrors?: boolean
  warnings?: string[]
  fixedCoverCredits?: boolean
}

export function normalizeLegacySlidePlan(input: unknown, options: NormalizationOptions = {}): NormalizedDeckPlan {
  const optionalStyle = <T>(context: string, operation: () => T, fallback: T): T => {
    try { return operation() } catch (error) {
      if (!options.tolerateStyleErrors) throw error
      options.warnings?.push(`${context}: invalid optional style ignored; source text and numbers preserved`)
      return fallback
    }
  }
  const root = object(input)
  const sourceSlides = Array.isArray(input) ? input : array(root.slides)
  // Academic SlidePlan V2 has already passed a finite semantic-profile
  // contract. Preserve its narrative skeleton here; the delivery coordinator
  // owns bounded capacity recovery. The legacy adapter retains its
  // historical dense-slide splitting behavior for compatibility.
  const rawSlides = root.schemaVersion === 2 ? sourceSlides : splitDenseSlides(sourceSlides)
  if (rawSlides.length === 0) throw new Error('SlidePlan must contain at least one slide')

  const assets: Record<string, NormalizedAsset> = {}
  const usedAssetIds = new Set<string>()
  const allText: string[] = []
  let brandAssetId: string | undefined
  let sectionCounter = 0
  let sectionPageCounter = 0
  const slides: NormalizedSlide[] = rawSlides.map((raw, sourceIndex) => {
    const legacy = object(raw)
    const data = object(legacy.data)
    const type = normalizedType(legacy.type)
    if (type === 'section') {
      sectionCounter += 1
      sectionPageCounter = 0
    } else if (type === 'content' || type === 'reference') {
      sectionPageCounter += 1
    }
    const id = `slide-${String(sourceIndex + 1).padStart(2, '0')}`
    const slide: NormalizedSlide = {
      id,
      sourceIndex,
      type,
      preferredLayoutId: text(data.layoutId || data.layout || legacy.layoutId) || undefined,
      contentRefs: {},
      derivedContentRefs: {},
      blocks: [],
      requiredContentRefs: [],
      requiredBlockRefs: [],
      requiredAssetIds: [],
      notes: text(legacy.notes || legacy.remark) || undefined,
    }
    if (slide.notes?.includes('[Editable draft]')) options.warnings?.push(`${id}: upstream editable draft warning; see slide notes`)
    slide.derivedContentRefs[`${id}.brand-placeholder`] = '机构名称'
    if (type === 'cover' || type === 'end') {
      slide.derivedContentRefs[`${id}.presenter-label`] = '汇报人'
      for (let placeholderIndex = 1; placeholderIndex <= 7; placeholderIndex += 1) {
        slide.derivedContentRefs[
          `${id}.organization-placeholder-${String(placeholderIndex).padStart(2, '0')}`
        ] = `合作单位 ${placeholderIndex}`
      }
    }

    slide.titleRef = addContentRef(slide, `${id}.title`, data.title, type !== 'end')
    slide.subtitleRef = addContentRef(
      slide,
      `${id}.subtitle`,
      firstDefined(data.englishTitle, data.subtitle, data.text),
      type === 'cover' || type === 'contents' || type === 'section',
    )

    if (type === 'cover') {
      for (const credit of options.fixedCoverCredits === false ? [] : FIXED_COVER_CREDITS) {
        const ref = coverCreditRef(id, credit.key)
        slide.derivedContentRefs[ref] = credit.value
        slide.requiredContentRefs.push(ref)
      }
      const guideLabelRef = addContentRef(
        slide,
        `${id}.guide-label`,
        firstDefined(data.guideLabel, data.directionLabel),
      )
      const institutionRef = addContentRef(slide, `${id}.institution`, data.institution, false)
      const presenterRef = addContentRef(slide, `${id}.presenter`, data.presenter, false)
      const supervisorRef = addContentRef(slide, `${id}.supervisor`, data.supervisor, false)
      const defenseDateRef = addContentRef(slide, `${id}.defense-date`, firstDefined(data.defenseDate, data.date), false)
      const coverInfoRefs: CoverInfoRefs = {
        ...(guideLabelRef && slide.subtitleRef ? { guideLabelRef, guideTextRef: slide.subtitleRef } : {}),
        ...(institutionRef ? { institutionRef } : {}),
        ...(presenterRef ? { presenterRef } : {}),
        ...(supervisorRef ? { supervisorRef } : {}),
        ...(defenseDateRef ? { defenseDateRef } : {}),
      }
      if (Object.values(coverInfoRefs).some(Boolean)) slide.coverInfoRefs = coverInfoRefs
      const rawLogoLockup = firstDefined(data.logoLockup, data.schoolLogoLockup, data.institutionLogoLockup)
      const rawLogo = firstDefined(rawLogoLockup, data.logo, data.schoolLogo, data.institutionLogo)
      const logoSource = typeof rawLogo === 'string' ? { src: rawLogo } : object(rawLogo)
      const logoAssetId = addAsset(assets, usedAssetIds, id, logoSource, `cover-logo-${sourceIndex + 1}`)
      if (logoAssetId) {
        assets[logoAssetId]!.origin = 'brand'
        brandAssetId ??= logoAssetId
        const logoBlockId = rawLogoLockup ? `${id}.cover-logo-lockup` : `${id}.cover-logo`
        slide.blocks.push({ kind: 'image', id: logoBlockId, assetId: logoAssetId })
        slide.requiredBlockRefs.push(logoBlockId)
        slide.requiredAssetIds.push(logoAssetId)
      }
    }

    if (type === 'contents') {
      const contentsItems = array(data.items)
      contentsItems.forEach((item, itemIndex) => {
        const blockId = `${id}.item-${String(itemIndex + 1).padStart(2, '0')}`
        const itemObject = object(item)
        const structured = Object.keys(itemObject).length > 0
        const titleRef = structured
          ? addContentRef(slide, `${blockId}.title`, firstDefined(itemObject.title, itemObject.label))
          : undefined
        const bodyRef = addContentRef(
          slide,
          `${blockId}.body`,
          structured
            ? firstDefined(itemObject.englishTitle, itemObject.subtitle, itemObject.text)
            : item,
        )
        if (!titleRef && !bodyRef) return
        const block: TextBlock = { kind: 'text', id: blockId, titleRef, bodyRef }
        slide.blocks.push(block)
        slide.requiredBlockRefs.push(blockId)
        slide.derivedContentRefs[`${blockId}.navigation-index`] = String(itemIndex + 1).padStart(2, '0')
      })
    } else if (type === 'section') {
      const agendaItems = array(data.items)
      agendaItems.forEach((item, itemIndex) => {
        const blockId = `${id}.agenda-${String(itemIndex + 1).padStart(2, '0')}`
        const bodyRef = addContentRef(slide, `${blockId}.body`, item)
        if (!bodyRef) return
        slide.blocks.push({ kind: 'text', id: blockId, bodyRef })
        slide.requiredBlockRefs.push(blockId)
        slide.derivedContentRefs[`${blockId}.navigation-index`] = String(itemIndex + 1).padStart(2, '0')
        slide.derivedContentRefs[`${blockId}.section-navigation-index`] = String(itemIndex + 2).padStart(2, '0')
      })
    } else if (type === 'content') {
      array(data.items).forEach((rawItem, itemIndex) => {
        const item = object(rawItem)
        const kind = text(item.kind).toLowerCase()
        const blockId = `${id}.block-${String(itemIndex + 1).padStart(2, '0')}`

        if (kind === 'metric' || kind === 'delta') {
          const valueRef = addContentRef(slide, `${blockId}.value`, firstDefined(item.value, item.metricValue))
          if (!valueRef) throw new Error(`${id}: metric item ${itemIndex + 1} is missing value`)
          const unitRef = addContentRef(slide, `${blockId}.unit`, item.unit)
          const labelRef = addContentRef(slide, `${blockId}.label`, firstDefined(item.label, item.title))
          const contextRef = addContentRef(slide, `${blockId}.context`, firstDefined(item.context, item.text))
          const comparisonRef = addContentRef(slide, `${blockId}.comparison`, firstDefined(item.comparison, item.delta))
          const presentationRole = metricPresentationRole(kind, item.presentationRole || item.role)
          const block: MetricBlock = {
            kind: 'metric',
            id: blockId,
            valueRef,
            unitRef,
            labelRef,
            contextRef,
            comparisonRef,
            presentationRole,
          }
          block.emphasis = optionalStyle(`${blockId}: emphasis`, () => normalizeEmphasis(
            firstDefined(item.emphasis, item.emphases),
            slide,
            blockId,
            { value: valueRef, unit: unitRef, label: labelRef, context: contextRef, comparison: comparisonRef },
            { kind: presentationRole, targetRef: valueRef },
          ), [{ kind: presentationRole, targetRef: valueRef, level: 'primary' }])
          slide.blocks.push(block)
          slide.requiredBlockRefs.push(blockId)
          return
        }

        if (kind === 'table') {
          const legacyRefs = object(firstDefined(item.contentRefs, item.refs))
          const fromLegacyRef = (rawRef: unknown, name: string): unknown => {
            if (rawRef === null || rawRef === undefined || text(rawRef) === '') return ''
            const descriptor = object(rawRef)
            const ref = text(firstDefined(descriptor.contentRef, descriptor.ref, rawRef))
            if (!ref || legacyRefs[ref] === undefined) throw new Error(`${id}: table item ${itemIndex + 1} has unknown ${name} ${ref || '(empty)'}`)
            return legacyRefs[ref]
          }
          const rawHeaders = item.headerRefs !== undefined
            ? array(item.headerRefs).map((rawRef, columnIndex) => fromLegacyRef(rawRef, `headerRef ${columnIndex + 1}`))
            : array(firstDefined(item.headers, item.columns))
          if (rawHeaders.length === 0) throw new Error(`${id}: table item ${itemIndex + 1} is missing headers`)
          if (rawHeaders.length > TABLE_MAX_COLUMNS && !options.tolerateStyleErrors) {
            throw new Error(`${id}: table item ${itemIndex + 1} exceeds ${TABLE_MAX_COLUMNS} columns`)
          }
          const rawRows = item.cellRefs !== undefined
            ? array(item.cellRefs).map((rawRow, rowIndex) => {
                if (!Array.isArray(rawRow)) throw new Error(`${id}: table item ${itemIndex + 1} cellRefs row ${rowIndex + 1} must be an array`)
                return rawRow.map((rawRef, columnIndex) => fromLegacyRef(rawRef, `cellRef ${rowIndex + 1}:${columnIndex + 1}`))
              })
            : array(firstDefined(item.rows, item.data, item.cells))
          if (rawRows.length === 0) throw new Error(`${id}: table item ${itemIndex + 1} is missing data rows`)

          const captionRef = addContentRef(
            slide,
            `${blockId}.caption`,
            tableCellValue(item.captionRef !== undefined
              ? fromLegacyRef(item.captionRef, 'captionRef')
              : firstDefined(item.caption, item.title)),
          )
          const takeawayRef = addContentRef(
            slide,
            `${blockId}.takeaway`,
            tableCellValue(item.takeawayRef !== undefined
              ? fromLegacyRef(item.takeawayRef, 'takeawayRef')
              : firstDefined(item.takeaway, item.text)),
          )
          const headerRefs = rawHeaders.map((rawHeader, columnIndex) => {
            const ref = addContentRef(slide, `${blockId}.header-${String(columnIndex + 1).padStart(2, '0')}`, tableCellValue(rawHeader))
            if (!ref) throw new Error(`${id}: table item ${itemIndex + 1} has an empty header at column ${columnIndex + 1}`)
            return ref
          })
          const cellRefs = rawRows.map((rawRow, rowIndex) => {
            const rowObject = object(rawRow)
            const cells = Array.isArray(rawRow)
              ? rawRow
              : array(firstDefined(rowObject.cells, rowObject.values, rowObject.data))
            if (cells.length !== headerRefs.length) {
              throw new Error(
                `${id}: table item ${itemIndex + 1} row ${rowIndex + 1} has ${cells.length} cells; expected ${headerRefs.length}`,
              )
            }
            return cells.map((rawCell, columnIndex) => (
              addContentRef(
                slide,
                `${blockId}.row-${String(rowIndex + 1).padStart(2, '0')}.cell-${String(columnIndex + 1).padStart(2, '0')}`,
                tableCellValue(rawCell),
              ) ?? null
            ))
          })
          const nativeRowCount = cellRefs.length + 1 + (captionRef ? 1 : 0) + (takeawayRef ? 1 : 0)
          if (nativeRowCount > TABLE_MAX_ROWS && !options.tolerateStyleErrors) {
            throw new Error(
              `${id}: table item ${itemIndex + 1} needs ${nativeRowCount} native rows; maximum is ${TABLE_MAX_ROWS}`,
            )
          }
          let headerStyleValue = text(item.headerStyle).toLowerCase()
          if (headerStyleValue && headerStyleValue !== 'primary' && headerStyleValue !== 'subtle') {
            if (!options.tolerateStyleErrors) throw new Error(`${id}: table item ${itemIndex + 1} headerStyle must be primary or subtle`)
            options.warnings?.push(`${blockId}: invalid table header style ignored; table data preserved`)
            headerStyleValue = ''
          }
          const explicitHighlight = firstDefined(item.highlight, item.highlights)
          const legacyHighlight = explicitHighlight === undefined && (
            item.highlightRows !== undefined || item.highlightColumns !== undefined || item.highlightCells !== undefined
          )
            ? {
                rows: item.highlightRows,
                columns: item.highlightColumns,
                cells: item.highlightCells,
                style: item.highlightStyle,
              }
            : explicitHighlight
          const highlight = legacyHighlight === undefined
            ? undefined
            : optionalStyle(`${blockId}: highlight`, () => tableHighlight(legacyHighlight, cellRefs.length, headerRefs.length, blockId), undefined)
          const block: TableBlock = {
            kind: 'table',
            id: blockId,
            captionRef,
            headerRefs,
            cellRefs,
            takeawayRef,
            ...(headerStyleValue ? { headerStyle: headerStyleValue as TableBlock['headerStyle'] } : {}),
            ...(highlight ? { highlight } : {}),
          }
          slide.blocks.push(block)
          slide.requiredBlockRefs.push(blockId)
          return
        }

        const titleRef = addContentRef(slide, `${blockId}.title`, item.title)
        const bodyRef = addContentRef(slide, `${blockId}.body`, item.text)

        if (kind === 'image') {
          const assetId = addAsset(assets, usedAssetIds, id, item, `figure-${sourceIndex + 1}-${itemIndex + 1}`)
          if (!assetId) throw new Error(`${id}: image item ${itemIndex + 1} is missing src`)
          const block: ImageBlock = { kind: 'image', id: blockId, assetId, titleRef, bodyRef }
          slide.blocks.push(block)
          slide.requiredBlockRefs.push(blockId)
          slide.requiredAssetIds.push(assetId)
          return
        }

        if (kind === 'chart') {
          const chartTypeRaw = text(item.chartType).toLowerCase()
          const chartType = (
            ['line', 'bar', 'column', 'pie', 'ring', 'area', 'radar', 'scatter'].includes(chartTypeRaw)
              ? chartTypeRaw
              : 'bar'
          ) as ChartBlock['chartType']
          const labels = array(item.labels).map(text)
          const series = array(item.series).map((entry, seriesIndex) => {
            const row = object(entry)
            return {
              name: text(row.name) || `Series ${seriesIndex + 1}`,
              data: array(row.data).map((rawValue, valueIndex) => {
                if ((typeof rawValue !== 'number' && typeof rawValue !== 'string') ||
                  (typeof rawValue === 'string' && !rawValue.trim()) || !Number.isFinite(Number(rawValue))) {
                  throw new Error(`${id}: chart item ${itemIndex + 1} series ${seriesIndex + 1} value ${valueIndex + 1} must be a finite number; never replaced with zero`)
                }
                return Number(rawValue)
              }),
            }
          })
          if (!labels.length || !series.length || series.some((entry) => entry.data.length !== labels.length)) {
            throw new Error(`${id}: chart item ${itemIndex + 1} must have matching non-empty labels and series`)
          }
          const block: ChartBlock = {
            kind: 'chart',
            id: blockId,
            titleRef,
            bodyRef,
            chartType,
            labels,
            series,
            options: object(item.options),
          }
          slide.blocks.push(block)
          slide.requiredBlockRefs.push(blockId)
          return
        }

        if (!titleRef && !bodyRef && typeof rawItem === 'string') {
          const fallbackRef = addContentRef(slide, `${blockId}.body`, rawItem)
          if (fallbackRef) {
            slide.blocks.push({ kind: 'text', id: blockId, bodyRef: fallbackRef })
            slide.requiredBlockRefs.push(blockId)
          }
          return
        }

        if (titleRef || bodyRef) {
          const presentationRole = textPresentationRole(item.presentationRole || item.role)
          const block: TextBlock = { kind: 'text', id: blockId, titleRef, bodyRef, presentationRole }
          const blockKind = presentationRole === 'statement'
            ? 'statement'
            : presentationRole === 'callout'
              ? 'callout'
              : undefined
          block.emphasis = optionalStyle(`${blockId}: emphasis`, () => normalizeEmphasis(
            firstDefined(item.emphasis, item.emphases),
            slide,
            blockId,
            { title: titleRef, body: bodyRef },
            blockKind && (titleRef || bodyRef) ? { kind: blockKind, targetRef: titleRef || bodyRef! } : undefined,
          ), undefined)
          slide.blocks.push(block)
          slide.requiredBlockRefs.push(blockId)
        }
      })
    } else if (type === 'reference') {
      array(data.references).forEach((rawReference, itemIndex) => {
        const reference = object(rawReference)
        const blockId = `${id}.reference-${String(itemIndex + 1).padStart(2, '0')}`
        const bodyRef = addContentRef(slide, `${blockId}.body`, reference.text)
        if (!bodyRef) return
        const block: ReferenceBlock = {
          kind: 'reference',
          id: blockId,
          bodyRef,
          number: text(reference.number) || undefined,
          doi: text(reference.doi) || undefined,
          url: text(reference.url) || undefined,
          pmid: text(reference.pmid) || undefined,
        }
        slide.blocks.push(block)
        slide.requiredBlockRefs.push(blockId)
      })
    }

    array(legacy.images).forEach((rawImage, imageIndex) => {
      const image = object(rawImage)
      const assetId = addAsset(assets, usedAssetIds, id, image, `figure-${sourceIndex + 1}-${imageIndex + 1}`)
      if (!assetId || slide.requiredAssetIds.includes(assetId)) return
      const blockId = `${id}.image-${String(imageIndex + 1).padStart(2, '0')}`
      const bodyRef = addContentRef(slide, `${blockId}.body`, image.alt || image.caption, false)
      slide.blocks.push({ kind: 'image', id: blockId, assetId, bodyRef })
      slide.requiredBlockRefs.push(blockId)
      slide.requiredAssetIds.push(assetId)
    })

    if (type === 'section') {
      slide.derivedContentRefs[`${id}.section-index`] = String(sectionCounter).padStart(2, '0')
      slide.derivedContentRefs[`${id}.navigator-heading`] = '汇报提纲'
      slide.derivedContentRefs[`${id}.navigator-label`] = 'CONTENTS'
      const sectionWords = ['One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten']
      slide.derivedContentRefs[`${id}.section-label`] = `Part ${sectionWords[sectionCounter - 1] ?? sectionCounter}`
    } else if (!['cover', 'end'].includes(type)) {
      slide.derivedContentRefs[`${id}.page-number`] = String(sourceIndex + 1)
    }
    if (type === 'content' || type === 'reference') {
      slide.derivedContentRefs[`${id}.body-navigation-index`] = `${Math.max(1, sectionCounter)}.${Math.max(1, sectionPageCounter)}`
    }

    allText.push(...Object.values(slide.contentRefs))
    return slide
  })

  // Navigation transition pages reproduce the complete deck chapter list and
  // only change the active row. Values are copied into stable source refs on
  // each section slide; they are never regenerated by the renderer.
  const contentsSlide = slides.find((slide) => slide.type === 'contents')
  const sectionSlides = slides.filter((slide) => slide.type === 'section')
  const contentsEntries = contentsSlide?.blocks
    .filter((block) => block.kind === 'text' || block.kind === 'reference')
    .map((block) => {
      const ref = block.kind === 'reference' ? block.bodyRef : block.titleRef || block.bodyRef
      return ref ? contentsSlide.contentRefs[ref] : undefined
    })
    .filter((value): value is string => Boolean(value)) ?? []
  const sectionEntries = sectionSlides
    .map((section) => section.titleRef ? section.contentRefs[section.titleRef] : undefined)
    .filter((value): value is string => Boolean(value))
  const navigationEntries = contentsEntries.length > 0 ? contentsEntries : sectionEntries
  sectionSlides.forEach((section, sectionIndex) => {
    const title = section.titleRef ? section.contentRefs[section.titleRef] : undefined
    const matched = title ? navigationEntries.indexOf(title) : -1
    const activeIndex = matched >= 0 ? matched : Math.min(sectionIndex, Math.max(0, navigationEntries.length - 1))
    section.navigationActiveIndex = activeIndex
    section.navigationItemRefs = navigationEntries.map((value, itemIndex) => {
      if (itemIndex === activeIndex && section.titleRef) return section.titleRef
      const ref = `${section.id}.navigation-item-${String(itemIndex + 1).padStart(2, '0')}`
      addContentRef(section, ref, value, false)
      return ref
    })
    section.navigationItemRefs.forEach((_, itemIndex) => {
      section.derivedContentRefs[`${section.id}.navigation-index-${String(itemIndex + 1).padStart(2, '0')}`] =
        String(itemIndex + 1).padStart(2, '0')
    })
  })

  // Body numbering follows the chapter selected by the global navigator. The
  // reference deck starts chapter one immediately after contents and inserts
  // transition pages only for chapters two onward, so counting transition
  // slides alone would incorrectly label chapter two as 1.x.
  let activeChapter = 1
  let chapterPage = 0
  slides.forEach((slide) => {
    if (slide.type === 'section') {
      activeChapter = (slide.navigationActiveIndex ?? 0) + 1
      chapterPage = 0
      return
    }
    if (slide.type !== 'content' && slide.type !== 'reference') return
    chapterPage += 1
    slide.derivedContentRefs[`${slide.id}.body-navigation-index`] = `${activeChapter}.${chapterPage}`
  })

  // The purchased reference repeats the cover guide, logo context, presenter,
  // institutions, and date on its closing page. Copy those source values into
  // end-slide refs so every visible string remains auditable.
  const coverSlide = slides.find((slide) => slide.type === 'cover')
  if (coverSlide?.coverInfoRefs) {
    slides.filter((slide) => slide.type === 'end').forEach((endSlide) => {
      const copy = (contentRefId: string | undefined, suffix: string): string | undefined => {
        if (!contentRefId) return undefined
        const value = coverSlide.contentRefs[contentRefId]
        return addContentRef(endSlide, `${endSlide.id}.${suffix}`, value, false)
      }
      const refs = coverSlide.coverInfoRefs!
      endSlide.coverInfoRefs = {
        guideLabelRef: copy(refs.guideLabelRef, 'guide-label'),
        guideTextRef: copy(refs.guideTextRef, 'guide-text'),
        institutionRef: copy(refs.institutionRef, 'institution'),
        presenterRef: copy(refs.presenterRef, 'presenter'),
        supervisorRef: copy(refs.supervisorRef, 'supervisor'),
        defenseDateRef: copy(refs.defenseDateRef, 'defense-date'),
      }
    })
  }

  const title =
    slides.map((slide) => (slide.titleRef ? slide.contentRefs[slide.titleRef] : '')).find(Boolean) ||
    text(root.title) ||
    'Academic Presentation'

  return {
    version: 1,
    title,
    language: languageOf(allText),
    canvas: { width: CANVAS_WIDTH, height: CANVAS_HEIGHT },
    slides,
    assets,
    brandAssetId,
  }
}
