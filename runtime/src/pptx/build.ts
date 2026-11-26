import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { basename } from 'node:path'
import {
  addChart,
  addElement,
  addPicture,
  appendRawElements,
  buildTableGridXml,
  createBlankPptx,
  deleteElement,
  deleteSlide,
  duplicateSlide,
  editPictureSrcRect,
  insertBlankSlide,
  moveSlide,
  openPptx,
  groupChildSlices,
  patchElementPPr,
  patchTextElementXml,
  promoteSlideBackground,
  reorderElement,
  savePptx,
  setElementFill,
  setElementEffects,
  setShapeAdjustValues,
  setElementTextBodyProps,
  setElementTextAnchor,
  setSlideBgGraphicsHidden,
  setSlideNotes,
  type GradientFillPatch,
  type NewChartKind,
  type NewTableCellSpec,
  type OpenedPptx,
  type Paragraph,
  type Slide,
  type SlideElement,
  type GroupElement,
  type TextElement,
  type TextRun,
} from '../../third_party/genoffice/pptx-engine/src/index.ts'
import { loadAsset, type AssetLoadOptions, type LoadedAsset } from '../assets.ts'
import {
  getSlideBlock,
  resolveContentRef,
  TABLE_MAX_COLUMNS,
  TABLE_MAX_ROWS,
  type BuildManifest,
  type BuildManifestSlide,
  type DeckStyle,
  type ElementBox,
  type EmphasisSpec,
  type InlineEmphasisSpec,
  type NormalizedDeckPlan,
  type NormalizedSlide,
  type PageSpecV2,
  type SpecChart,
  type SpecImage,
  type SpecShape,
  type SpecTable,
  type SpecTemplateObject,
  type SpecText,
  type TableBlock,
} from '../contracts.ts'
import { rendererTextRole, resolveTextStyle } from '../style.ts'
import { validatePageSpec } from '../layout/validate.ts'
import type { LayoutDeckMetadata, LayoutStrategy } from '../layout-template/contracts.ts'
import type {
  ThemeLocalObjectTemplateRuntime,
  ThemeNativeObjectTemplateManifest,
  ThemeNativeTextBindingManifest,
} from '../theme/contracts.ts'
import { validateTemplateUpload } from '../template/validate.ts'
import { fitNativeTableGrid } from './table-fit.ts'

const UPSTREAM_COMMIT = '5073e4d36b31100d549163f66c5939ceb00b3638'
const EMU_PER_PT = 12_700

export interface BuildDeckOptions {
  style: DeckStyle
  theme?: NonNullable<BuildManifest['theme']>
  layoutStrategy?: LayoutStrategy
  pageLayouts?: LayoutDeckMetadata[]
  assetOptions?: AssetLoadOptions
  layoutWarnings?: string[]
  /** Authorized, hash-pinned local PPTX used only for object-level shell copying. */
  nativeObjectTemplate?: ThemeLocalObjectTemplateRuntime
  onProgress?: (event: { page: number; total: number; slideId: string }) => void
}

export interface BuildDeckResult {
  bytes: Uint8Array
  manifest: BuildManifest
}

function cleanColor(value: string): string {
  const hex = value.trim().replace(/^#/, '')
  if (!/^[0-9a-f]{6}([0-9a-f]{2})?$/i.test(hex)) throw new Error(`invalid color: ${value}`)
  return `#${hex.toUpperCase()}`
}

function mixColor(foreground: string, background: string, foregroundWeight: number): string {
  const parse = (value: string) => {
    const hex = cleanColor(value).slice(1, 7)
    return [0, 2, 4].map((offset) => Number.parseInt(hex.slice(offset, offset + 2), 16))
  }
  const front = parse(foreground)
  const back = parse(background)
  const weight = Math.max(0, Math.min(1, foregroundWeight))
  const hex = front
    .map((channel, index) => Math.round(channel * weight + back[index]! * (1 - weight)))
    .map((channel) => channel.toString(16).padStart(2, '0'))
    .join('')
  return `#${hex.toUpperCase()}`
}

function contrastTextColor(fill: string): string {
  const hex = cleanColor(fill).slice(1, 7)
  const channels = [0, 2, 4].map((offset) => Number.parseInt(hex.slice(offset, offset + 2), 16) / 255)
  const linear = channels.map((value) => (value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4))
  const luminance = linear[0]! * 0.2126 + linear[1]! * 0.7152 + linear[2]! * 0.0722
  return luminance < 0.42 ? '#FFFFFF' : '#101820'
}

function chartCanvasColor(style: DeckStyle): string {
  return contrastTextColor(style.background) === '#FFFFFF' ? style.text : style.background
}

function anchor(value: SpecText['valign']): 't' | 'ctr' | 'b' {
  return value === 'middle' ? 'ctr' : value === 'bottom' ? 'b' : 't'
}

function proofingLanguage(text: string): 'zh-CN' | 'en-US' {
  // PowerPoint uses the run language for East Asian kinsoku rules. Without an
  // explicit Chinese tag it may wrap a comma or full stop onto the next line.
  return /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\uff00-\uffef]/u.test(text)
    ? 'zh-CN'
    : 'en-US'
}

function latinTypeface(fontFamily: string): string {
  // Use a compact Office-standard Latin face alongside YaHei CJK glyphs. This
  // keeps English method names from consuming an East-Asian full-width rhythm
  // while preserving every source character and every normal breakable space.
  return /^Microsoft YaHei(?: Light)?$/i.test(fontFamily) ? 'Arial' : fontFamily
}

const LINE_BREAK_POLICY = {
  eastAsianLineBreak: true,
  latinLineBreak: false,
  hangingPunctuation: true,
} as const satisfies Partial<Paragraph>

function listBullet(element: SpecText, paragraphIndex: number): Paragraph['bullet'] | undefined {
  // listMarker supersedes the legacy boolean. Keeping the marker on the
  // paragraph makes it editable in PowerPoint and keeps source text unchanged.
  const marker = element.listMarker ?? (element.bullet ? { type: 'bullet' as const } : undefined)
  if (!marker) return undefined
  if (marker.type === 'number') {
    return {
      type: 'number',
      numType: 'arabicPeriod',
      ...(paragraphIndex === 0 && marker.startAt !== undefined ? { startAt: marker.startAt } : {}),
    }
  }
  if (marker.type === 'check') {
    // Segoe UI Symbol ships with supported Windows PowerPoint environments and
    // contains the check mark independently of the text run's body font.
    return { type: 'char', char: '✓', font: 'Segoe UI Symbol' }
  }
  return { type: 'char', char: '•', font: 'Segoe UI Symbol' }
}

function emphasisFor(slide: NormalizedSlide, contentRef: string): EmphasisSpec[] {
  return slide.blocks.flatMap((block) => {
    if (!('emphasis' in block) || !block.emphasis) return []
    return block.emphasis.filter((spec) => spec.targetRef === contentRef)
  })
}

function runRefStart(text: string, needle: string, occurrence = 1): number {
  let found = -1
  let cursor = 0
  for (let count = 1; count <= occurrence; count++) {
    found = text.indexOf(needle, cursor)
    if (found < 0) return -1
    cursor = found + Math.max(1, needle.length)
  }
  return found
}

function inlineRanges(
  text: string,
  slide: NormalizedSlide,
  contentRef: string,
): Array<{ spec: InlineEmphasisSpec; start: number; end: number }> {
  return emphasisFor(slide, contentRef)
    .filter((spec): spec is InlineEmphasisSpec => spec.kind === 'inline')
    .map((spec) => {
      if (spec.range) {
        const end = spec.range.start + spec.range.length
        if (spec.range.start < 0 || spec.range.length <= 0 || end > text.length) {
          throw new Error(`${slide.id}: inline emphasis range exceeds ${contentRef}`)
        }
        return { spec, start: spec.range.start, end }
      }
      const needle = resolveContentRef(slide, spec.runRef)
      if (!needle) throw new Error(`${slide.id}: unknown or empty inline emphasis runRef ${spec.runRef}`)
      if (spec.occurrence === undefined && text.indexOf(needle) !== text.lastIndexOf(needle)) {
        throw new Error(`${slide.id}: inline emphasis runRef ${spec.runRef} is ambiguous in ${contentRef}`)
      }
      const start = runRefStart(text, needle, spec.occurrence ?? 1)
      if (start < 0) throw new Error(`${slide.id}: inline emphasis runRef ${spec.runRef} is not present in ${contentRef}`)
      return { spec, start, end: start + needle.length }
    })
}

function paragraphSlices(text: string): Array<{ text: string; start: number }> {
  const slices: Array<{ text: string; start: number }> = []
  const newline = /\r\n|\r|\n/g
  let start = 0
  for (const match of text.matchAll(newline)) {
    const index = match.index ?? start
    slices.push({ text: text.slice(start, index), start })
    start = index + match[0].length
  }
  slices.push({ text: text.slice(start), start })
  return slices
}

function nativeRun(
  value: string,
  base: ReturnType<typeof resolveTextStyle>,
  style: DeckStyle,
  active: InlineEmphasisSpec[],
  letterSpacingPt?: number,
): TextRun {
  let fontSize = base.fontSizePt
  let bold = base.bold
  let color = cleanColor(base.color)
  for (const spec of [...active].sort((a, b) => (a.level === 'primary' ? 1 : 0) - (b.level === 'primary' ? 1 : 0))) {
    bold = true
    if (spec.style === 'strong') continue
    if (spec.style === 'accent') {
      const claim = resolveTextStyle('claim', style)
      color = cleanColor(spec.level === 'primary' ? claim.color : style.secondary)
      continue
    }
    const metric = resolveTextStyle('metricValue', style)
    color = cleanColor(metric.color)
    // A metric embedded in a sentence receives a controlled 15% lift. The
    // dedicated metric layout uses the full metricValue token instead.
    fontSize = Math.min(metric.fontSizePt, Math.max(fontSize, Math.round(base.fontSizePt * 1.15)))
  }
  return {
    text: value,
    lang: proofingLanguage(value),
    fontSize,
    bold,
    color,
    fontFamily: base.fontFamily,
    latinFont: latinTypeface(base.fontFamily),
    eaFont: base.fontFamily,
    ...(letterSpacingPt === undefined ? {} : { letterSpacing: letterSpacingPt }),
  }
}

function toParagraph(text: string, element: SpecText, style: DeckStyle, slide: NormalizedSlide): Paragraph[] {
  // DeepSeek chooses geometry and content placement. Typography remains a
  // renderer-owned design token so a single page cannot introduce arbitrary
  // white-on-white text, giant background labels, or undersized body copy.
  const resolved = resolveTextStyle(element.styleRole, style, {
    ...(element.fontFamily === undefined ? {} : { fontFamily: element.fontFamily }),
    ...(element.fontSizePt === undefined ? {} : { fontSizePt: element.fontSizePt }),
    ...(element.bold === undefined ? {} : { bold: element.bold }),
    ...(element.color === undefined ? {} : { color: element.color }),
  })
  const ranges = inlineRanges(text, slide, element.contentRef)
  return paragraphSlices(text).map((paragraph, paragraphIndex) => {
    const bullet = listBullet(element, paragraphIndex)
    const paragraphStart = paragraph.start
    const paragraphEnd = paragraph.start + paragraph.text.length
    const boundaries = new Set<number>([paragraphStart, paragraphEnd])
    for (const range of ranges) {
      if (range.end <= paragraphStart || range.start >= paragraphEnd) continue
      boundaries.add(Math.max(paragraphStart, range.start))
      boundaries.add(Math.min(paragraphEnd, range.end))
    }
    const points = [...boundaries].sort((a, b) => a - b)
    const runs = points.slice(0, -1).map((start, index) => {
      const end = points[index + 1]!
      const active = ranges
        .filter((range) => range.start < end && range.end > start)
        .map((range) => range.spec)
      return nativeRun(text.slice(start, end), resolved, style, active, element.letterSpacingPt)
    })
    if (runs.length === 0) runs.push(nativeRun('', resolved, style, [], element.letterSpacingPt))
    return {
      runs,
      align: element.align ?? 'left',
      lineHeight: resolved.lineHeight,
      spaceAfter: resolved.paragraphAfterPt,
      ...LINE_BREAK_POLICY,
      ...(bullet ? { bullet, marL: 228_600, indent: -228_600 } : {}),
    }
  })
}

type NativeTableCellRole = 'caption' | 'header' | 'body' | 'highlight' | 'takeaway'

function tableParagraphs(
  value: string,
  role: NativeTableCellRole,
  style: DeckStyle,
  options: { align: Paragraph['align']; fillColor: string; strongHighlight?: boolean; bodyFontCapPt?: number },
): Paragraph[] {
  const body = resolveTextStyle('body', style)
  const bodyTitle = resolveTextStyle('bodyTitle', style)
  const bodyFontPt = Math.min(body.fontSizePt, options.bodyFontCapPt ?? body.fontSizePt)
  const isDisplayRow = role === 'caption' || role === 'takeaway'
  const fontSize = role === 'caption'
    ? Math.min(options.bodyFontCapPt === undefined ? Number.POSITIVE_INFINITY : 18,
        Math.max(bodyFontPt, Math.min(20, bodyTitle.fontSizePt)))
    : role === 'takeaway'
      ? options.bodyFontCapPt === undefined ? Math.max(bodyFontPt, Math.min(18, bodyFontPt + 1)) : bodyFontPt
      : bodyFontPt
  const bold = role !== 'body'
  const color = role === 'header' || options.strongHighlight
    ? contrastTextColor(options.fillColor)
    : role === 'caption'
      ? cleanColor(bodyTitle.color)
      : cleanColor(body.color)

  const lines = paragraphSlices(value)
  return lines.map((line) => ({
    runs: [{
      text: line.text,
      lang: proofingLanguage(line.text),
      fontSize,
      bold,
      color,
      fontFamily: body.fontFamily,
      latinFont: latinTypeface(body.fontFamily),
      eaFont: body.fontFamily,
    }],
    align: options.align,
    lineHeight: isDisplayRow ? 105 : 100,
    spaceAfter: 0,
    ...LINE_BREAK_POLICY,
  }))
}

function tableBlockRefs(block: TableBlock): string[] {
  return [
    block.captionRef,
    ...block.headerRefs,
    ...block.cellRefs.flat(),
    block.takeawayRef,
  ].filter((ref): ref is string => Boolean(ref))
}

function tableCellHighlighted(block: TableBlock, row: number, column: number): boolean {
  return Boolean(
    block.highlight?.rows?.includes(row) ||
    block.highlight?.columns?.includes(column) ||
    block.highlight?.cells?.some((cell) => cell.row === row && cell.column === column),
  )
}

function nativeTableGrid(
  slide: NormalizedSlide,
  block: TableBlock,
  element: SpecTable,
  style: DeckStyle,
  toEmu: (value: number) => number,
  allowDraftOverflow = false,
): { cells: NewTableCellSpec[][]; colWidthsEmu: number[]; rowHeightsEmu: number[]; contentRefs: string[]; fontScale: number; overflow?: true } {
  const columns = block.headerRefs.length
  if (columns < 1 || columns > TABLE_MAX_COLUMNS) {
    throw new Error(`${slide.id}: table ${block.id} must contain 1-${TABLE_MAX_COLUMNS} columns`)
  }
  if (block.cellRefs.length < 1) throw new Error(`${slide.id}: table ${block.id} has no data rows`)
  for (const [rowIndex, row] of block.cellRefs.entries()) {
    if (row.length !== columns) {
      throw new Error(`${slide.id}: table ${block.id} row ${rowIndex + 1} has ${row.length} cells; expected ${columns}`)
    }
  }
  const nativeRows = block.cellRefs.length + 1 + (block.captionRef ? 1 : 0) + (block.takeawayRef ? 1 : 0)
  const bodyFontCapPt = nativeRows >= 10 ? 15 : undefined
  if (nativeRows > TABLE_MAX_ROWS) {
    throw new Error(`${slide.id}: table ${block.id} has ${nativeRows} native rows; maximum is ${TABLE_MAX_ROWS}`)
  }
  if (!allowDraftOverflow && element.w / columns < 72) {
    throw new Error(`${slide.id}: table ${block.id} provides less than 72px per column`)
  }
  if (!allowDraftOverflow && element.h / nativeRows < 32) {
    throw new Error(`${slide.id}: table ${block.id} provides less than 32px per native row`)
  }
  for (const row of block.highlight?.rows ?? []) {
    if (!Number.isInteger(row) || row < 0 || row >= block.cellRefs.length) {
      throw new Error(`${slide.id}: table ${block.id} highlight row ${row} is out of range`)
    }
  }
  for (const column of block.highlight?.columns ?? []) {
    if (!Number.isInteger(column) || column < 0 || column >= columns) {
      throw new Error(`${slide.id}: table ${block.id} highlight column ${column} is out of range`)
    }
  }
  for (const cell of block.highlight?.cells ?? []) {
    if (!Number.isInteger(cell.row) || cell.row < 0 || cell.row >= block.cellRefs.length ||
      !Number.isInteger(cell.column) || cell.column < 0 || cell.column >= columns) {
      throw new Error(`${slide.id}: table ${block.id} highlight cell ${cell.row}:${cell.column} is out of range`)
    }
  }

  const refs = tableBlockRefs(block)
  const values = new Map(refs.map((ref) => {
    const value = resolveContentRef(slide, ref)
    if (value === undefined) throw new Error(`${slide.id}: table ${block.id} has unknown contentRef ${ref}`)
    return [ref, value] as const
  }))
  const baseFill = cleanColor(style.surface)
  const headerFill = block.headerStyle === 'subtle'
    ? mixColor(style.primary, style.surface, 0.16)
    : cleanColor(style.primary)
  const accentFill = mixColor(style.secondary, style.surface, 0.22)
  const strongFill = cleanColor(style.secondary)
  const takeawayFill = mixColor(style.secondary, style.surface, 0.16)
  const margin = toEmu(8)
  const marginsEmu = { l: margin, t: toEmu(5), r: margin, b: toEmu(5) }
  const cells: NewTableCellSpec[][] = []

  const mergedRow = (ref: string, role: 'caption' | 'takeaway', fillColor: string) => {
    const value = values.get(ref)!
    cells.push(Array.from({ length: columns }, (_, column): NewTableCellSpec => column === 0
      ? {
          paragraphs: tableParagraphs(value, role, style, { align: 'left', fillColor, bodyFontCapPt }),
          gridSpan: columns,
          fillColor,
          anchor: 'ctr',
          marginsEmu,
        }
      : { hMerge: true, fillColor, anchor: 'ctr', marginsEmu }))
  }

  if (block.captionRef) mergedRow(block.captionRef, 'caption', baseFill)
  cells.push(block.headerRefs.map((ref) => ({
    paragraphs: tableParagraphs(values.get(ref)!, 'header', style, { align: 'center', fillColor: headerFill, bodyFontCapPt }),
    fillColor: headerFill,
    anchor: 'ctr',
    marginsEmu,
  })))

  block.cellRefs.forEach((row, rowIndex) => {
    cells.push(row.map((ref, columnIndex) => {
      const highlighted = tableCellHighlighted(block, rowIndex, columnIndex)
      const strong = highlighted && block.highlight?.style === 'strong'
      const fillColor = highlighted ? (strong ? strongFill : accentFill) : baseFill
      return {
        paragraphs: tableParagraphs(ref ? values.get(ref)! : '', highlighted ? 'highlight' : 'body', style, {
          align: columnIndex === 0 ? 'left' : 'center',
          fillColor,
          strongHighlight: strong,
          bodyFontCapPt,
        }),
        fillColor,
        anchor: 'ctr',
        marginsEmu,
      }
    }))
  })
  if (block.takeawayRef) mergedRow(block.takeawayRef, 'takeaway', takeawayFill)

  try {
    const fitted = fitNativeTableGrid(cells, toEmu(element.w), toEmu(element.h), allowDraftOverflow)
    return { ...fitted, contentRefs: refs }
  } catch (error) {
    throw new Error(`${slide.id}: table ${block.id}: ${String(error)}`)
  }
}

/** Same native table check as construction, before choosing a strict recipe. */
export function assertNativeTableCapacity(slide: NormalizedSlide, spec: PageSpecV2, style: DeckStyle): void {
  for (const element of spec.elements) if (element.type === 'table') {
    const block = getSlideBlock(slide, element.blockRef)
    if (!block || block.kind !== 'table') throw new Error('invalid native table reference')
    nativeTableGrid(slide, block, element, style, (value) => Math.round(value * 0.75 * EMU_PER_PT))
  }
}

function chartKind(type: string): { kind: NewChartKind; barDir?: 'bar' | 'col' } {
  switch (type) {
    case 'line':
      return { kind: 'line' }
    case 'area':
      return { kind: 'area' }
    case 'pie':
      return { kind: 'pie' }
    case 'ring':
      return { kind: 'doughnut' }
    case 'radar':
      return { kind: 'radar' }
    case 'scatter':
      return { kind: 'scatter' }
    case 'bar':
      return { kind: 'bar', barDir: 'bar' }
    default:
      return { kind: 'bar', barDir: 'col' }
  }
}

function fitContain(box: ElementBox, imageWidth: number, imageHeight: number): ElementBox {
  if (imageWidth <= 0 || imageHeight <= 0) return box
  const scale = Math.min(box.w / imageWidth, box.h / imageHeight)
  const w = imageWidth * scale
  const h = imageHeight * scale
  return { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h }
}

function coverCrop(imageWidth: number, imageHeight: number, frameWidth: number, frameHeight: number) {
  const imageRatio = imageWidth / imageHeight
  const frameRatio = frameWidth / frameHeight
  if (!Number.isFinite(imageRatio) || !Number.isFinite(frameRatio) || imageRatio <= 0 || frameRatio <= 0) return undefined
  if (imageRatio > frameRatio) {
    const visible = frameRatio / imageRatio
    const crop = (1 - visible) / 2
    return { l: crop, t: 0, r: crop, b: 0 }
  }
  if (imageRatio < frameRatio) {
    const visible = imageRatio / frameRatio
    const crop = (1 - visible) / 2
    return { l: 0, t: crop, r: 0, b: crop }
  }
  return undefined
}

function sourceNotes(deck: NormalizedDeckPlan, slide: NormalizedSlide): string {
  const lines: string[] = []
  if (slide.notes) lines.push(slide.notes.trim())
  const sources: string[] = []
  const generatedAssets: string[] = []
  for (const block of slide.blocks) {
    if (block.kind === 'reference') {
      const label = resolveContentRef(slide, block.bodyRef) || block.id
      const locator = block.doi ? `https://doi.org/${block.doi}` : block.url || (block.pmid ? `PMID:${block.pmid}` : '')
      sources.push(locator ? `${label} — ${locator}` : label)
    } else if (block.kind === 'image') {
      const asset = deck.assets[block.assetId]
      if (asset?.origin === 'generated-illustration') {
        const generated = asset.generated
        generatedAssets.push(
          `AI-generated supporting illustration ${block.assetId}`
          + (generated
            ? ` — provider=${generated.provider || 'unknown'}; model=${generated.model}; prompt=${generated.promptVersion}; sha256=${generated.renderedPngSha256}`
            : ''),
        )
      } else if (asset) {
        const locator = asset.src.startsWith('data:') ? 'embedded image' : asset.src
        sources.push(`${asset.origin === 'brand' ? 'Brand asset' : 'Paper asset'} ${block.assetId}: ${locator}`)
      }
    }
  }
  const hasExplicitSources = /\[Sources\][\s\S]*?\[\/Sources\]/i.test(slide.notes ?? '')
  if (sources.length && !hasExplicitSources) {
    lines.push(`[Sources]\n${sources.map((source) => `- ${source}`).join('\n')}\n[/Sources]`)
  }
  const hasGeneratedAssetNotes = /\[Generated Assets\][\s\S]*?\[\/Generated Assets\]/i.test(slide.notes ?? '')
  if (generatedAssets.length && !hasGeneratedAssetNotes) {
    lines.push(`[Generated Assets]\n${generatedAssets.map((source) => `- ${source}`).join('\n')}\n[/Generated Assets]`)
  }
  return lines.join('\n\n')
}

function nativeTemplateElement(spec: PageSpecV2): SpecTemplateObject | undefined {
  const found = spec.elements.filter((element): element is SpecTemplateObject => element.type === 'template-object')
  if (found.length > 1) throw new Error(`${spec.slideId}: only one native template object is allowed per page`)
  return found[0]
}

function sourceShapeId(element: SlideElement): number | undefined {
  const direct = Number(element.nvId)
  if (Number.isInteger(direct) && direct > 0) return direct
  const match = /<p:cNvPr\s[^>]*\bid="(\d+)"/.exec(element.anchor.originalXml)
  if (!match) return undefined
  element.nvId = match[1]
  return Number(match[1])
}

function elementText(element: SlideElement): string {
  if (element.type !== 'text' && element.type !== 'shape') return ''
  return element.text?.paragraphs.flatMap((paragraph) => paragraph.runs.map((run) => run.text)).join('') ?? ''
}

interface NativeTextTarget {
  element: TextElement
  /** The top-level copied group whose original XML owns every descendant. */
  rootGroup?: GroupElement
}

function descendantTextTarget(
  group: GroupElement,
  predicate: (element: SlideElement) => boolean,
): NativeTextTarget | undefined {
  for (const child of group.children) {
    if ((child.type === 'text' || child.type === 'shape') && child.text && predicate(child)) {
      return { element: child as TextElement }
    }
    if (child.type === 'group') {
      const nestedGroup = child as GroupElement
      sourceShapeId(nestedGroup)
      const nested = descendantTextTarget(nestedGroup, predicate)
      if (nested) return nested
    }
  }
  return undefined
}

function patchNativeTracking(xml: string, spacing: number | undefined): string {
  if (spacing === undefined) return xml
  // The pinned engine patches size/font but not tracking on unchanged runs.
  // Only an explicit renderer-owned binding may replace this source styling.
  return xml.replace(/<a:(?:rPr|defRPr|endParaRPr)\b[^>]*>/g, (tag) => {
    const attr = ` spc="${Math.round(spacing * 100)}"`
    return /\sspc="[^"]*"/.test(tag)
      ? tag.replace(/\sspc="[^"]*"/, attr)
      : tag.replace(/(\/?>)$/, `${attr}$1`)
  })
}

function patchedDescendantTextXml(groupXml: string, target: TextElement, binding: SpecTemplateObject['bindings'][number]): string | undefined {
  for (const slice of groupChildSlices(groupXml)) {
    if (slice.nvId === target.nvId) {
      let replacement = patchTextElementXml(target, slice.xml)
      if (target.dirtyPPr) replacement = patchElementPPr(target, replacement, target.dirtyPPr) ?? replacement
      replacement = patchNativeTracking(replacement, binding.letterSpacingPt)
      return groupXml.slice(0, slice.start) + replacement + groupXml.slice(slice.end)
    }
    if (slice.xml.startsWith('<p:grpSp')) {
      const nested = patchedDescendantTextXml(slice.xml, target, binding)
      if (nested !== undefined) {
        return groupXml.slice(0, slice.start) + nested + groupXml.slice(slice.end)
      }
    }
  }
  return undefined
}

function patchNativeDescendantText(slide: Slide, target: NativeTextTarget, binding: SpecTemplateObject['bindings'][number]): boolean {
  if (!target.rootGroup || !target.element.nvId) return false
  const patched = patchedDescendantTextXml(target.rootGroup.anchor.originalXml, target.element, binding)
  if (patched === undefined) return false
  target.rootGroup.anchor.originalXml = patched
  slide.structureDirty = true
  return true
}

function nativeTextTarget(
  slide: Slide,
  binding: ThemeNativeTextBindingManifest,
): NativeTextTarget | undefined {
  const top = slide.elements.find((element) => sourceShapeId(element) === binding.shapeId)
  if (!top) return undefined
  if (!binding.descendantText && binding.descendantShapeId === undefined) {
    if ((top.type === 'text' || top.type === 'shape') && top.text) return { element: top as TextElement }
    return undefined
  }
  if (top.type !== 'group') return undefined
  const group = top as GroupElement
  const descendant = descendantTextTarget(
    group,
    binding.descendantShapeId !== undefined
      ? (candidate) => sourceShapeId(candidate) === binding.descendantShapeId
      : (candidate) => elementText(candidate).includes(binding.descendantText!),
  )
  return descendant ? { ...descendant, rootGroup: group } : undefined
}

function paragraphWithText(source: Paragraph | undefined, value: string): Paragraph {
  const paragraph: Paragraph = source
    ? structuredClone(source)
    : { runs: [{ text: '' }] }
  const sourceRun = paragraph.runs.find((run) => !run.field) ?? paragraph.runs[0] ?? { text: '' }
  paragraph.runs = [{ ...structuredClone(sourceRun), text: value }]
  return paragraph
}

function replaceNativeText(target: TextElement, binding: ThemeNativeTextBindingManifest, value: string): void {
  if (!target.text) throw new Error(`native template binding ${binding.shapeId} does not contain text`)
  if (binding.mode === 'replace-entire') {
    const sourceParagraphs = target.text.paragraphs
    const lines = value.split(/\r\n|\r|\n/)
    target.text.paragraphs = lines.map((line, index) => (
      paragraphWithText(sourceParagraphs[index] ?? sourceParagraphs[0], line)
    ))
    return
  }
  const runs = target.text.paragraphs.flatMap((paragraph) => paragraph.runs)
  const runIndex = binding.runIndex ?? -1
  const run = runs[runIndex]
  if (!run) throw new Error(`native template binding ${binding.shapeId} has no run ${runIndex}`)
  const leadingWhitespace = binding.preserveLeadingWhitespace
    ? /^\s*/.exec(run.text)?.[0] ?? ''
    : ''
  run.text = `${leadingWhitespace}${value}`
  if (binding.mode === 'replace-run-tail') {
    for (const trailing of runs.slice(runIndex + 1)) trailing.text = ''
  }
}

function applyNativeBindingTypography(target: TextElement, binding: SpecTemplateObject['bindings'][number], source: ThemeNativeTextBindingManifest): void {
  let runIndex = 0
  for (const paragraph of target.text?.paragraphs ?? []) {
    if (binding.lineHeight !== undefined) {
      paragraph.lineHeight = binding.lineHeight
      delete paragraph.lineExact
      paragraph.pPrExplicit = { ...paragraph.pPrExplicit, lnSpc: true }
      target.dirtyPPr = { ...target.dirtyPPr, lnSpc: true }
    }
    if (binding.align !== undefined) {
      paragraph.align = binding.align
      paragraph.pPrExplicit = { ...paragraph.pPrExplicit, align: true }
      target.dirtyPPr = { ...target.dirtyPPr, align: true }
    }
    for (const run of paragraph.runs) {
      const currentIndex = runIndex++
      if (source.mode === 'replace-run' && currentIndex !== source.runIndex) continue
      if (source.mode === 'replace-run-tail' && currentIndex < (source.runIndex ?? 0)) continue
      if (binding.fontSizePt !== undefined) {
        run.fontSize = binding.fontSizePt
        delete run.fontSizeImplicit
      }
      if (binding.fontFamily !== undefined) {
        run.fontFamily = binding.fontFamily
        // These fields mean "preserve original XML font" to the engine.
        delete run.latinFont
        delete run.eaFont
        delete run.csFont
        delete run.fontImplicit
        delete run.fontScriptHint
      }
      if (binding.bold !== undefined) run.bold = binding.bold
      if (binding.letterSpacingPt !== undefined) run.letterSpacing = binding.letterSpacingPt
    }
  }
}

function applyNativeTemplateObject(
  slide: Slide,
  element: SpecTemplateObject,
  definition: ThemeNativeObjectTemplateManifest,
  normalizedSlide: NormalizedSlide,
  offset: (box: ElementBox) => { x: number; y: number; cx: number; cy: number },
): string[] {
  const representedRefs: string[] = []
  for (const binding of element.bindings) {
    const sourceBinding = definition.bindings[binding.slot]
    if (!sourceBinding) throw new Error(`${normalizedSlide.id}: native template ${element.templateId} has no binding slot ${binding.slot}`)
    const target = nativeTextTarget(slide, sourceBinding)
    if (!target) throw new Error(`${normalizedSlide.id}: native template slot ${binding.slot} cannot find source shape ${sourceBinding.shapeId}`)
    const value = resolveContentRef(normalizedSlide, binding.contentRef)
    if (value === undefined) throw new Error(`${normalizedSlide.id}: unknown native template contentRef ${binding.contentRef}`)
    replaceNativeText(target.element, sourceBinding, value)
    applyNativeBindingTypography(target.element, binding, sourceBinding)
    if (binding.box) {
      if (target.rootGroup) throw new Error(`${normalizedSlide.id}: group-child binding ${binding.slot} cannot override geometry`)
      target.element.transform = { ...target.element.transform, offset: offset(binding.box) }
      target.element.dirtyTransform = true
    }
    if (target.rootGroup) {
      if (binding.wrap !== undefined) throw new Error(`${normalizedSlide.id}: group-child binding ${binding.slot} cannot override wrapping`)
      if (!patchNativeDescendantText(slide, target, binding)) {
        throw new Error(`${normalizedSlide.id}: failed to patch native group-child binding ${binding.slot}`)
      }
    } else {
      target.element.anchor.originalXml = patchNativeTracking(target.element.anchor.originalXml, binding.letterSpacingPt)
      target.element.dirty = true
      const bodyPatch = {
        ...(binding.wrap === undefined ? {} : { wrap: binding.wrap }),
        ...(binding.autofit === undefined ? {} : { autofit: binding.autofit }),
        ...(binding.insetsPt === undefined ? {} : { insets: Object.fromEntries(
          Object.entries(binding.insetsPt).map(([side, pt]) => [side, pt * EMU_PER_PT])) }),
      }
      if (Object.keys(bodyPatch).length && !setElementTextBodyProps(slide, target.element.id, bodyPatch)) {
        throw new Error(`${normalizedSlide.id}: failed to apply text-box properties for native template binding ${binding.slot}`)
      }
      if (binding.valign !== undefined && !setElementTextAnchor(slide, target.element.id, binding.valign)) {
        throw new Error(`${normalizedSlide.id}: failed to align native template binding ${binding.slot}`)
      }
    }
    representedRefs.push(binding.contentRef)
  }
  for (const placement of element.placements ?? []) {
    const sourcePlacement = definition.placements?.[placement.slot]
    if (!sourcePlacement) throw new Error(`${normalizedSlide.id}: native template ${element.templateId} has no placement slot ${placement.slot}`)
    const target = slide.elements.find((candidate) => sourceShapeId(candidate) === sourcePlacement.shapeId)
    if (!target) throw new Error(`${normalizedSlide.id}: native placement ${placement.slot} cannot find source shape ${sourcePlacement.shapeId}`)
    target.transform = { ...target.transform, offset: offset(placement) }
    target.dirtyTransform = true
  }
  slide.structureDirty = true
  return representedRefs
}

function promoteRetainedNativeShell(
  slide: Slide,
  definition: ThemeNativeObjectTemplateManifest,
): void {
  // Retained body chrome is copied before generated content. Some PowerPoint
  // render paths can therefore paint a later picture/text frame over the
  // source title rule, logo, or footer even when their nominal boxes do not
  // intersect. Move only the explicitly allowlisted shell objects back to the
  // front, preserving their source order. Full-slide cover/section/end shells
  // have no keepShapeIds and retain their untouched native z-order.
  for (const shapeId of definition.keepShapeIds ?? []) {
    const target = slide.elements.find((candidate) => sourceShapeId(candidate) === shapeId)
    if (!target) throw new Error(`native template retained shape ${shapeId} disappeared before z-order finalization`)
    reorderElement(slide, target.id, 'front')
  }
}

async function openNativeTemplateSource(runtime: ThemeLocalObjectTemplateRuntime): Promise<OpenedPptx> {
  const bytes = await readFile(runtime.path)
  const sha256 = createHash('sha256').update(bytes).digest('hex').toUpperCase()
  if (sha256 !== runtime.sha256) {
    throw new Error(`native object template hash mismatch: expected ${runtime.sha256}, received ${sha256}`)
  }
  await validateTemplateUpload(bytes, { fileName: basename(runtime.path) })
  const opened = await openPptx(bytes)
  // Source add-in tags are non-visual metadata, not paper content. The pinned
  // duplicator shares their parts; repeating one tagged source slide then makes
  // PowerPoint reject the deck although engine reopen succeeds. Strip only tag
  // references in the in-memory source before duplication. Never edit the asset.
  const withoutTags = (xml: string): string => xml.replace(/<p:tags\b[^>]*\/>/g, '')
    .replace(/<p:custDataLst\b[^>]*>\s*<\/p:custDataLst>/g, '')
  const stripElementTags = (element: SlideElement): void => {
    element.anchor.originalXml = withoutTags(element.anchor.originalXml)
    if (element.type === 'group') element.children.forEach(stripElementTags)
  }
  for (const slide of opened.deck.slides) {
    slide.originalXml = withoutTags(slide.originalXml)
    slide.bodyPrefix = withoutTags(slide.bodyPrefix)
    slide.bodySuffix = withoutTags(slide.bodySuffix)
    slide.elements.forEach(stripElementTags)
    opened.archive.entries.set(slide.path, Buffer.from(slide.originalXml, 'utf8'))
    const relsPath = slide.path.replace('/slides/', '/slides/_rels/') + '.rels'
    const rels = opened.archive.readText(relsPath)
    if (rels) opened.archive.entries.set(relsPath, Buffer.from(rels.replace(/<Relationship\b[^>]*Type="[^"]*\/tags"[^>]*\/>/g, ''), 'utf8'))
  }
  return opened
}

async function createTemplateBackedDeck(
  pageSpecs: PageSpecV2[],
  runtime: ThemeLocalObjectTemplateRuntime,
  deck: NormalizedDeckPlan,
): Promise<OpenedPptx> {
  const assembled = await openNativeTemplateSource(runtime)
  const sourcePaths = assembled.deck.slides.map((slide) => slide.path)
  const targetPaths: string[] = []

  for (const spec of pageSpecs) {
    const template = nativeTemplateElement(spec)
    if (!template) {
      const blank = insertBlankSlide(assembled, assembled.deck.slides.length - 1)
      if (!blank) throw new Error(`${spec.slideId}: could not create a blank slide beside native template shells`)
      // A fully rebuilt 201 page owns its chrome. The preceding copied body
      // layout must not leak its original band/logo into a later chapter page.
      if (runtime.templates['body-shell-combined-title'] || Object.keys(runtime.templates).some((id) => id.startsWith('agent-'))) {
        setSlideBgGraphicsHidden(assembled, blank, true)
      }
      targetPaths.push(blank.path)
      continue
    }
    const definition = runtime.templates[template.templateId]
    if (!definition) throw new Error(`${spec.slideId}: unknown native template ${template.templateId}`)
    const sourcePath = sourcePaths[definition.sourceSlide - 1]
    if (!sourcePath) throw new Error(`${spec.slideId}: native template source slide ${definition.sourceSlide} is missing`)
    const sourceIndex = assembled.deck.slides.findIndex((slide) => slide.path === sourcePath)
    if (sourceIndex < 0) throw new Error(`${spec.slideId}: native template source slide ${definition.sourceSlide} was removed`)
    const copied = duplicateSlide(assembled, sourceIndex)
    if (!copied) throw new Error(`${spec.slideId}: failed to copy native template ${template.templateId}`)
    const copiedIndex = assembled.deck.slides.findIndex((slide) => slide.path === copied.path)
    if (copiedIndex !== assembled.deck.slides.length - 1) {
      if (!moveSlide(assembled, copiedIndex, assembled.deck.slides.length - 1)) {
        throw new Error(`${spec.slideId}: failed to order native template ${template.templateId}`)
      }
    }
    if (definition.keepShapeIds) {
      const retained = new Set(definition.keepShapeIds)
      for (const sourceElement of [...copied.elements]) {
        const id = sourceShapeId(sourceElement)
        if (id === undefined || !retained.has(id)) deleteElement(assembled, copied, sourceElement.id)
      }
      for (const id of retained) {
        if (!copied.elements.some((candidate) => sourceShapeId(candidate) === id)) {
          throw new Error(`${spec.slideId}: copied template ${template.templateId} is missing retained shape ${id}`)
        }
      }
    }
    for (const id of definition.excludeShapeIds ?? []) {
      const excluded = copied.elements.find((candidate) => sourceShapeId(candidate) === id)
      if (!excluded || !deleteElement(assembled, copied, excluded.id)) {
        throw new Error(`${spec.slideId}: copied template ${template.templateId} cannot omit source shape ${id}`)
      }
    }
    if (definition.brand?.shapeId && (deck.brandAssetId || deck.brandLogoMode === 'none')) {
      const originalBrand = copied.elements.find((element) => sourceShapeId(element) === definition.brand!.shapeId)
      if (originalBrand) deleteElement(assembled, copied, originalBrand.id)
    }
    if (definition.inheritedShapeIds) {
      // Decorations are read-only parsed projections. Copy their original,
      // explicitly allowlisted layout XML before disabling inherited logos.
      const layoutXml = copied.layoutPath ? assembled.archive.readText(copied.layoutPath) ?? '' : ''
      const inherited = groupChildSlices(layoutXml)
      const xmls = definition.inheritedShapeIds.map(id => {
        const xml = inherited.find(shape => shape.nvId === String(id))?.xml
        if (!xml || /\br:(?:embed|link|id)=/.test(xml)) {
          throw new Error(`native template ${template.templateId} has no safe inherited shape ${id}`)
        }
        return xml
      })
      setSlideBgGraphicsHidden(assembled, copied, true)
      const targetIndex = assembled.deck.slides.findIndex(candidate => candidate.path === copied.path)
      if (!appendRawElements(assembled, targetIndex, xmls)) {
        throw new Error(`native template ${template.templateId} could not copy its inherited decorations`)
      }
    }
    targetPaths.push(copied.path)
  }

  const originalSlides = sourcePaths
    .map((path) => assembled.deck.slides.findIndex((slide) => slide.path === path))
    .filter((index) => index >= 0)
    .sort((a, b) => b - a)
  for (const index of originalSlides) {
    if (!deleteSlide(assembled, index)) throw new Error(`could not remove native template source slide ${index + 1}`)
  }
  if (assembled.deck.slides.length !== pageSpecs.length) {
    throw new Error(`native template assembly created ${assembled.deck.slides.length} slides for ${pageSpecs.length} pages`)
  }
  const actualPaths = assembled.deck.slides.map((slide) => slide.path)
  if (actualPaths.some((path, index) => path !== targetPaths[index])) {
    throw new Error('native template assembly did not preserve requested slide order')
  }
  return assembled
}

async function buildSinglePage(
  opened: OpenedPptx,
  targetSlide: Slide,
  slideIndex: number,
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  spec: PageSpecV2,
  style: DeckStyle,
  assetCache: Map<string, Promise<LoadedAsset>>,
  assetOptions: AssetLoadOptions,
  nativeObjectTemplate?: ThemeLocalObjectTemplateRuntime,
): Promise<BuildManifestSlide> {
  const validation = validatePageSpec(deck, slide, spec, style)
  if (!validation.ok) throw new Error(`${slide.id}: ${validation.errors.join('; ')}`)
  const nativeTemplate = nativeTemplateElement(spec)

  // GenOffice's addChart reparses and replaces the slide object. Keep using the
  // returned instance so captions/text emitted after a native chart are not
  // written into a stale detached slide model.
  let activeSlide = targetSlide

  const scale = opened.deck.size.cx / deck.canvas.width
  const emu = (value: number) => Math.max(0, Math.round(value * scale))
  const offset = (box: ElementBox) => ({ x: emu(box.x), y: emu(box.y), cx: Math.max(1, emu(box.w)), cy: Math.max(1, emu(box.h)) })
  const zeroInsets = { l: 0, t: 0, r: 0, b: 0 }
  const contentRefs: string[] = []
  const outlinedContentRefs: string[] = []
  const blockRefs: string[] = []
  const assetIds: string[] = []
  const warnings = [...validation.warnings]
  let nativeTemplateId: string | undefined

  // Section background ownership belongs to the compiled PageSpec. Most
  // section recipes still compile a full primary background, while H175-like
  // transitions intentionally keep a white canvas with a bounded blue rail.
  const pageBackground = spec.background
  if (pageBackground && !nativeTemplate) {
    addElement(activeSlide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: opened.deck.size.cx, cy: opened.deck.size.cy },
      fillColor: cleanColor(pageBackground),
    })
  }

  for (const element of spec.elements) {
    if (element.type === 'template-object') {
      if (!nativeObjectTemplate) throw new Error(`${slide.id}: native template source is unavailable`)
      const definition = nativeObjectTemplate.templates[element.templateId]
      if (!definition) throw new Error(`${slide.id}: unknown native template ${element.templateId}`)
      contentRefs.push(...applyNativeTemplateObject(activeSlide, element, definition, slide, offset))
      nativeTemplateId = element.templateId
      continue
    }
    if (element.type === 'shape') {
      const shape = element as SpecShape
      const nativeShape = addElement(activeSlide, {
        kind: shape.shape,
        offset: offset(shape),
        ...(shape.fill ? { fillColor: cleanColor(shape.fill) } : {}),
        ...(shape.stroke
          ? { stroke: { color: cleanColor(shape.stroke.color), widthEmu: Math.round(shape.stroke.widthPt * EMU_PER_PT) } }
          : {}),
      })
      if (shape.gradient) {
        const gradient: GradientFillPatch = {
          stops: shape.gradient.stops.map((stop) => ({ pos: stop.pos, color: cleanColor(stop.color) })),
          ...(shape.gradient.angle === undefined ? {} : { angle: shape.gradient.angle }),
        }
        if (!setElementFill(opened, activeSlide, nativeShape.id, gradient)) {
          throw new Error(`${slide.id}: failed to apply gradient fill to ${shape.shape}`)
        }
      }
      if (shape.adjust && !setShapeAdjustValues(activeSlide, nativeShape.id, shape.adjust)) {
        throw new Error(`${slide.id}: failed to apply geometry adjustments to ${shape.shape}`)
      }
      if (shape.shadow) {
        const applied = setElementEffects(activeSlide, nativeShape.id, {
          shadow: {
            color: cleanColor(shape.shadow.color),
            blurRad: Math.round(shape.shadow.blurPt * EMU_PER_PT),
            dist: Math.round(shape.shadow.distancePt * EMU_PER_PT),
            dirDeg: shape.shadow.angleDeg,
            ...(shape.shadow.scaleX === undefined ? {} : { sx: shape.shadow.scaleX }),
            ...(shape.shadow.scaleY === undefined ? {} : { sy: shape.shadow.scaleY }),
            ...(shape.shadow.align === undefined ? {} : { algn: shape.shadow.align }),
          },
        })
        if (!applied) throw new Error(`${slide.id}: failed to apply shadow to ${shape.shape}`)
      }
      continue
    }

    if (element.type === 'text') {
      const textElement = element as SpecText
      const value = resolveContentRef(slide, textElement.contentRef)
      if (value === undefined) throw new Error(`${slide.id}: unknown contentRef ${textElement.contentRef}`)
      const renderedTextElement: SpecText = {
        ...textElement,
        styleRole: rendererTextRole(slide, textElement.contentRef),
      }
      const nativeText = addElement(activeSlide, {
        kind: 'textbox',
        offset: offset(textElement),
        paragraphs: toParagraph(value, renderedTextElement, style, slide),
        bodyPr: {
          wrap: 'square',
          anchor: anchor(textElement.valign),
          insetsEmu: textElement.insetsPt
            ? {
                l: Math.round(textElement.insetsPt.l * EMU_PER_PT),
                t: Math.round(textElement.insetsPt.t * EMU_PER_PT),
                r: Math.round(textElement.insetsPt.r * EMU_PER_PT),
                b: Math.round(textElement.insetsPt.b * EMU_PER_PT),
              }
            : zeroInsets,
        },
      })
      if (textElement.textDirection) {
        const vert = textElement.textDirection === 'east-asian-vertical'
          ? 'eaVert'
          : textElement.textDirection === 'rotate-270'
            ? 'vert270'
            : 'horz'
        if (!setElementTextBodyProps(activeSlide, nativeText.id, { vert })) {
          throw new Error(`${slide.id}: failed to apply ${textElement.textDirection} text direction`)
        }
      }
      contentRefs.push(textElement.contentRef)
      for (const emphasis of emphasisFor(slide, textElement.contentRef)) {
        if (emphasis.kind === 'inline' && emphasis.runRef) contentRefs.push(emphasis.runRef)
      }
      continue
    }

    if (element.type === 'image') {
      const imageElement = element as SpecImage
      const asset = deck.assets[imageElement.assetId]
      if (!asset) throw new Error(`${slide.id}: unknown assetId ${imageElement.assetId}`)
      const outlinedText = imageElement.contentRef
        ? resolveContentRef(slide, imageElement.contentRef)
        : undefined
      if (imageElement.contentRef && outlinedText === undefined) {
        throw new Error(`${slide.id}: unknown outlined contentRef ${imageElement.contentRef}`)
      }
      let pending = assetCache.get(asset.id)
      if (!pending) {
        pending = loadAsset(asset, assetOptions)
        assetCache.set(asset.id, pending)
      }
      const loaded = await pending
      if (loaded.ext === 'svg') throw new Error(`${slide.id}: SVG asset ${asset.id} must be rasterized before PPTX insertion`)
      const naturalWidth = loaded.width || asset.width || imageElement.w
      const naturalHeight = loaded.height || asset.height || imageElement.h
      const box = imageElement.fit === 'contain' || imageElement.fit === undefined
        ? fitContain(imageElement, naturalWidth, naturalHeight)
        : imageElement
      const picture = addPicture(opened, activeSlide, {
        bytes: loaded.bytes,
        ext: loaded.ext,
        offset: offset(box),
        name: imageElement.contentRef
          ? `Outlined template text ${imageElement.contentRef}`
          : asset.origin === 'generated-illustration'
          ? `AI supporting illustration ${asset.id}`
          : asset.origin === 'brand'
            ? `Brand logo ${asset.id}`
            : `Paper figure ${asset.id}`,
        descr: outlinedText || asset.alt || asset.caption,
      })
      if (!picture) throw new Error(`${slide.id}: pptx-engine rejected image ${asset.id} (${loaded.ext})`)
      if (imageElement.srcRect) {
        editPictureSrcRect(activeSlide, picture.id, imageElement.srcRect)
      } else if (imageElement.fit === 'cover') {
        const crop = coverCrop(naturalWidth, naturalHeight, imageElement.w, imageElement.h)
        if (crop) editPictureSrcRect(activeSlide, picture.id, crop)
      }
      assetIds.push(asset.id)
      if (imageElement.contentRef) {
        contentRefs.push(imageElement.contentRef)
        outlinedContentRefs.push(imageElement.contentRef)
      }
      continue
    }

    if (element.type === 'chart') {
      const chartElement = element as SpecChart
      const block = getSlideBlock(slide, chartElement.blockRef)
      if (!block || block.kind !== 'chart') throw new Error(`${slide.id}: invalid chart block ${chartElement.blockRef}`)
      if (block.labels.length === 0 || block.series.length === 0) throw new Error(`${slide.id}: chart ${block.id} has no data`)
      const mapped = chartKind(block.chartType)
      const result = addChart(opened, slideIndex, {
        kind: mapped.kind,
        ...(mapped.barDir ? { barDir: mapped.barDir } : {}),
        title: block.titleRef ? resolveContentRef(slide, block.titleRef) : undefined,
        categories: block.labels,
        series: block.series.map((series) => ({ name: series.name, values: series.data })),
        offset: offset(chartElement),
        legendPos: block.series.length > 1 ? 'b' : 'none',
        gridlines: block.chartType !== 'pie' && block.chartType !== 'ring',
        backgroundColor: cleanColor(chartCanvasColor(style)),
      })
      if (!result) throw new Error(`${slide.id}: pptx-engine failed to add chart ${block.id}`)
      activeSlide = result.slide
      blockRefs.push(block.id)
      warnings.push(`${block.id}: native chart is editable as an object, but GenOffice does not attach an embedded workbook; PowerPoint Edit Data is unavailable`)
      continue
    }

    if (element.type === 'table') {
      const tableElement = element as SpecTable
      const block = getSlideBlock(slide, tableElement.blockRef)
      if (!block || block.kind !== 'table') throw new Error(`${slide.id}: invalid table block ${tableElement.blockRef}`)
      const grid = nativeTableGrid(slide, block, tableElement, style, emu, spec.draftOverflow === true)
      if (grid.fontScale < 1) {
        warnings.push(`${block.id}: native table text uniformly scaled to ${Math.round(grid.fontScale * 100)}%${grid.overflow ? '; editable draft may expand beyond the frame' : ' to preserve all rows within the frame'}`)
      }
      if (grid.overflow) warnings.push(`${block.id}: all table cells retained in editable draft; adjust overflow manually in PowerPoint`)
      const xml = buildTableGridXml(activeSlide, {
        offset: offset(tableElement),
        colWidthsEmu: grid.colWidthsEmu,
        rowHeightsEmu: grid.rowHeightsEmu,
        cells: grid.cells,
        border: {
          color: mixColor(style.mutedText, style.surface, 0.32),
          widthEmu: Math.round(0.5 * EMU_PER_PT),
          scope: 'all',
        },
      })
      const result = appendRawElements(opened, slideIndex, [xml])
      if (!result) throw new Error(`${slide.id}: pptx-engine failed to add table ${block.id}`)
      activeSlide = result.slide
      blockRefs.push(block.id)
      contentRefs.push(...grid.contentRefs)
      continue
    }

    throw new Error(`${slide.id}: unsupported PageSpec element`)
  }

  if (!nativeTemplate) {
    promoteSlideBackground(activeSlide, opened.deck.size)
  } else {
    const definition = nativeObjectTemplate?.templates[nativeTemplate.templateId]
    if (!definition) throw new Error(`${slide.id}: native template source is unavailable during z-order finalization`)
    if (!nativeTemplate.templateId.startsWith('agent-')) promoteRetainedNativeShell(activeSlide, definition)
  }
  return {
    slideId: slide.id,
    sourceIndex: slide.sourceIndex,
    contentRefs: [...new Set(contentRefs)],
    outlinedContentRefs: [...new Set(outlinedContentRefs)],
    blockRefs: [...new Set(blockRefs)],
    assetIds: [...new Set(assetIds)],
    warnings: [...new Set(warnings)],
    ...(nativeTemplateId ? { nativeTemplateId } : {}),
  }
}

export async function buildEditablePptx(
  deck: NormalizedDeckPlan,
  pageSpecs: PageSpecV2[],
  options: BuildDeckOptions,
): Promise<BuildDeckResult> {
  if (pageSpecs.length !== deck.slides.length) {
    throw new Error(`PageSpec count ${pageSpecs.length} does not match SlidePlan count ${deck.slides.length}`)
  }
  if (options.pageLayouts && options.pageLayouts.length !== deck.slides.length) {
    throw new Error(`layout metadata count ${options.pageLayouts.length} does not match SlidePlan count ${deck.slides.length}`)
  }
  const assetCache = new Map<string, Promise<LoadedAsset>>()
  const manifestSlides: BuildManifestSlide[] = []
  const assetOptions = options.assetOptions ?? {}
  const hasNativeTemplates = pageSpecs.some((spec) => Boolean(nativeTemplateElement(spec)))
  if (hasNativeTemplates && !options.nativeObjectTemplate) {
    throw new Error('PageSpec requires a native object template source, but none was provided')
  }
  const assembled = hasNativeTemplates
    ? await createTemplateBackedDeck(pageSpecs, options.nativeObjectTemplate!, deck)
    : await openPptx(await createBlankPptx())
  if (!hasNativeTemplates) {
    for (let index = 1; index < deck.slides.length; index++) {
      if (!insertBlankSlide(assembled, index - 1)) throw new Error(`could not create target slide ${index + 1}`)
    }
  }

  for (let index = 0; index < deck.slides.length; index++) {
    const slide = deck.slides[index]!
    options.onProgress?.({ page: index + 1, total: deck.slides.length, slideId: slide.id })
    const targetSlide = assembled.deck.slides[index]
    if (!targetSlide) throw new Error(`target slide ${index + 1} is missing`)
    const manifestSlide = await buildSinglePage(
        assembled,
        targetSlide,
        index,
        deck,
        slide,
        pageSpecs[index]!,
        options.style,
        assetCache,
        assetOptions,
        options.nativeObjectTemplate,
      )
    const layoutWarnings = (options.layoutWarnings ?? []).filter((warning) => warning.startsWith(`${slide.id}:`))
    manifestSlide.warnings = [...new Set([...manifestSlide.warnings, ...layoutWarnings])]
    const pageLayout = options.pageLayouts?.[index]
    if (pageLayout) {
      if (pageLayout.slideId !== slide.id) throw new Error(`layout metadata slideId ${pageLayout.slideId} does not match ${slide.id}`)
      manifestSlide.layoutId = pageLayout.layoutId
      manifestSlide.layoutVariant = pageLayout.variant
      manifestSlide.selectorMode = pageLayout.selectorMode
    }
    manifestSlides.push(manifestSlide)
  }

  for (let index = 0; index < deck.slides.length; index++) {
    const notes = sourceNotes(deck, deck.slides[index]!)
    if (notes) setSlideNotes(assembled, index, notes)
  }
  for (let index = 0; index < assembled.deck.slides.length; index++) {
    if (!nativeTemplateElement(pageSpecs[index]!)) promoteSlideBackground(assembled.deck.slides[index]!, assembled.deck.size)
  }
  const bytes = await savePptx(assembled)
  return {
    bytes,
    manifest: {
      engine: 'genoffice-pptx-engine',
      upstreamCommit: UPSTREAM_COMMIT,
      generatedAt: new Date().toISOString(),
      ...(options.theme ? { theme: { ...options.theme } } : {}),
      ...(options.layoutStrategy ? { layoutStrategy: options.layoutStrategy } : {}),
      slides: manifestSlides,
    },
  }
}
