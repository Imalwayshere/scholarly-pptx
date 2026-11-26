import {
  CANVAS_WIDTH,
  resolveContentRef,
  type ElementBox,
  type MetricBlock,
  type NormalizedBlock,
  type NormalizedSlide,
  type SpecShape,
  type TableBlock,
  type TextStyleRole,
} from '../contracts.ts'
import { DEFAULT_ACADEMIC_STYLE, rendererTextRole, resolveTextStyle } from '../style.ts'
import { peerTypographySlide } from './peer-typography.ts'
import type { ThemeGeometry, ThemePack } from '../theme/contracts.ts'
import type { AcademicLayoutPattern, LayoutDefinition } from './contracts.ts'
import { isSupportingTextBlock, isVisualBlock, weightedTextUnits } from './features.ts'
import { englishRoleHeight, fitEnglishFont, fitEnglishSlideTitle, hasEnglishTypography } from '../theme/english-typography.ts'

const FALLBACK_GEOMETRY: ThemeGeometry = {
  outerMarginX: 72,
  outerMarginTop: 36,
  outerMarginBottom: 36,
  titleZone: { x: 72, y: 36, w: 1136, h: 64 },
  titleRuleGap: 12,
  titleToContentGap: 28,
  contentBottomY: 654,
  gutter: 32,
  gridSize: 4,
  safeArea: { x: 48, y: 24, w: 1184, h: 672 },
}

/**
 * Clean-room measurements of the H175 special-page system, converted from the
 * reference deck's 960x540pt canvas to this renderer's 1280x720 canvas. These
 * values are shared by measurement and compilation so title, rule, and rail
 * anchors cannot drift independently.
 */
export const FORMAL_DEFENSE_REFERENCE_GEOMETRY = {
  bottomStrip: { x: 0, y: 699, w: 1280, h: 21 },
  rail: { x: 78, y: 0, w: 278, h: 481 },
  railRules: [
    { x: 78, y: 421, w: 278, h: 6 },
    { x: 78, y: 436, w: 278, h: 6 },
  ],
  cover: {
    title: { x: 33, y: 203, w: 1215, h: 81 },
    titleRule: { x: 96, y: 311, w: 1088, h: 2 },
    subtitle: { x: 254, y: 331, w: 771, h: 39 },
    logoLockup: { x: 522, y: 67, w: 236, h: 70 },
    logoEmblem: { x: 522, y: 67, w: 70, h: 70 },
    institution: { x: 600, y: 73, w: 158, h: 58 },
    presenterIcon: { x: 472, y: 452, w: 32, h: 34 },
    supervisorIcon: { x: 472, y: 516, w: 32, h: 29 },
    defenseDateIcon: { x: 472, y: 578, w: 32, h: 29 },
    presenter: { x: 557, y: 449, w: 304, h: 39 },
    supervisor: { x: 557, y: 511, w: 304, h: 39 },
    defenseDate: { x: 557, y: 573, w: 304, h: 39 },
  },
  contents: {
    title: { x: 92, y: 136, w: 250, h: 126 },
    subtitle: { x: 112, y: 286, w: 210, h: 39 },
    rowCenterY: 346.5,
    rowStep: 118,
    rowHeight: 97,
    indexX: 578,
    indexW: 84,
    textX: 696,
    // The source boxes end earlier, but the right side is visually empty. A
    // wider invisible text measure preserves the same left anchor while keeping
    // long academic English chapter subtitles on one line.
    textW: 520,
  },
  section: {
    // Keep the source left edge and visual baseline; the extra invisible
    // width uses the otherwise empty right side for dynamic chapter names.
    title: { x: 651, y: 179, w: 610, h: 87 },
    rule: { x: 651, y: 277, w: 345, h: 4 },
    // GenOffice uses zero text insets while the source box uses Office's
    // internal vertical padding. The compensated y anchor aligns the visible
    // number glyph; the declared overlap group keeps the adjacent Part label
    // from producing a false geometric warning.
    index: { x: 85, y: 90, w: 263, h: 220 },
    // Keep the same visual center as the reference while giving the tracked
    // English label enough invisible measure for "Part Three" and longer
    // section numbers to remain on a single line.
    label: { x: 100, y: 295, w: 232, h: 39 },
    optionalSubtitle: { x: 771, y: 286, w: 413, h: 26 },
    agendaX: 771,
    agendaW: 413,
    agendaY: 308,
    agendaYWithSubtitle: 330,
    agendaHeight: 43,
    agendaStep: 54,
  },
} as const

/**
 * Renderer-owned signature geometry calibrated object-by-object from the
 * authorized 960x540pt institutional funding reference. PowerPoint points are
 * mapped to the canonical 1280x720 canvas and rounded to one logical pixel.
 */
export const INSTITUTIONAL_REPORT_GEOMETRY = {
  cover: {
    scenic: { x: 0, y: 203, w: 1280, h: 517 },
    topTexture: { x: 0, y: 0, w: 1280, h: 297 },
    topBand: { x: 0, y: 56, w: 1280, h: 48 },
    topRule: { x: 0, y: 140, w: 1280, h: 1 },
    titleBand: { x: 0, y: 144, w: 1280, h: 305 },
    bottomStrip: { x: 0, y: 713, w: 1280, h: 7 },
    title: { x: 65, y: 181, w: 1150, h: 235 },
    subtitle: { x: 46, y: 59, w: 712, h: 42 },
    guideLabel: { x: 46, y: 59, w: 143, h: 42 },
    guideText: { x: 189, y: 59, w: 569, h: 42 },
    logoLockup: { x: 1069, y: 53, w: 178, h: 52 },
    logoEmblem: { x: 1069, y: 53, w: 52, h: 52 },
    presenter: { x: 396, y: 472, w: 488, h: 48 },
    presenterLeftRule: { x: 290, y: 495, w: 100, h: 1 },
    presenterRightRule: { x: 889, y: 495, w: 100, h: 1 },
    institution: { x: 240, y: 531, w: 800, h: 46 },
    supervisor: { x: 348, y: 578, w: 585, h: 46 },
    defenseDate: { x: 558, y: 634, w: 164, h: 46 },
    fadeTrapezoid: { x: 51, y: 379, w: 1177, h: 63 },
    separator: { x: 0, y: 441, w: 1280, h: 8 },
  },
  navigator: {
    rail: { x: 0, y: 0, w: 404, h: 720 },
    card: { x: 404, y: 86, w: 780, h: 564 },
    heading: { x: 192, y: 149, w: 89, h: 437 },
    englishLabel: { x: 123, y: 317, w: 58, h: 275 },
    rowRegion: { x: 559, y: 118, w: 500, h: 501 },
    rowHeight: 62,
    indexX: 559,
    indexWidth: 62,
    panelX: 600,
    panelWidth: 429,
    textX: 642,
    textWidth: 361,
  },
  body: {
    index: { x: 52, y: 12, w: 95, h: 63 },
    title: { x: 147, y: 12, w: 820, h: 63 },
    logoLockup: { x: 1036, y: 15, w: 178, h: 52 },
    brandEmblem: { x: 1036, y: 15, w: 52, h: 52 },
    brandText: { x: 1096, y: 16, w: 140, h: 44 },
    rulePlate: { x: 51, y: 79, w: 1177, h: 11 },
    ruleMuted: { x: 53, y: 78, w: 94, h: 1 },
    rulePrimary: { x: 154, y: 78, w: 1075, h: 1 },
    rule: { x: 51, y: 78, w: 1177, h: 13 },
    bottomStrip: { x: 0, y: 713, w: 1280, h: 7 },
  },
  end: {
    title: { x: 199, y: 164, w: 881, h: 268 },
    subtitle: { x: 396, y: 472, w: 488, h: 48 },
  },
} as const

// 201's source chapter pages use rectangular numbered bands, not 101's circles.
// These bounds are for English count fallback; native five-row pages stay copied.
export const FORUM_ENGLISH_NAVIGATOR = {
  rowRegion: { x: 511, y: 148, w: 566, h: 470 },
  rowHeight: 68,
  indexX: 542,
  indexWidth: 90,
  textX: 659,
  textWidth: 402,
} as const

function institutionalNavigatorRows(count: number): Array<{ index: ElementBox; text: ElementBox }> {
  const reference = INSTITUTIONAL_REPORT_GEOMETRY.navigator
  const safeCount = Math.max(1, count)
  const step = safeCount === 1
    ? 0
    : Math.min(96, (reference.rowRegion.h - reference.rowHeight) / (safeCount - 1))
  const totalHeight = reference.rowHeight + step * (safeCount - 1)
  const startY = Math.round(reference.rowRegion.y + (reference.rowRegion.h - totalHeight) / 2)
  return Array.from({ length: safeCount }, (_, index) => {
    const y = Math.round(startY + index * step)
    return {
      index: { x: reference.indexX, y, w: reference.indexWidth, h: reference.rowHeight },
      text: { x: reference.textX, y: y + 4, w: reference.textWidth, h: 56 },
    }
  })
}

export interface MeasuredMediaFrame {
  blockId: string
  box: ElementBox
  headingBox?: ElementBox
  captionBox?: ElementBox
}

export interface LayoutMeasurement {
  titleBox?: ElementBox
  titleFontSizePt?: number
  contentBox?: ElementBox
  specialTitleBox?: ElementBox
  specialTitleFontSizePt?: number
  specialTitleAllowMultiLine?: boolean
  specialAgendaFontSizePt?: number
  subtitleBox?: ElementBox
  specialRuleBox?: ElementBox
  specialIndexBox?: ElementBox
  auxiliaryTextBoxes?: Record<string, ElementBox>
  navigationIndexBoxes?: ElementBox[]
  surfaceBand?: ElementBox
  textFrames: ElementBox[]
  mediaFrames: MeasuredMediaFrame[]
  academic?: AcademicMeasurement
}

export type AcademicColorRole = 'primary' | 'secondary' | 'surface' | 'rule'

export interface AcademicTextSlot {
  kind: 'text'
  contentRef: string
  box: ElementBox
  styleRole: TextStyleRole
  fontSizePt?: number
  align?: 'left' | 'center' | 'right'
  valign?: 'top' | 'middle' | 'bottom'
  listMarker?: { type: 'number'; startAt: number }
}

export interface AcademicMediaSlot {
  kind: 'media'
  blockId: string
  box: ElementBox
}

export interface AcademicTableSlot {
  kind: 'table'
  blockId: string
  box: ElementBox
}

export interface AcademicGuideSlot {
  kind: 'guide'
  box: ElementBox
  shape: SpecShape['shape']
  fillRole: AcademicColorRole
  /** Semantic connectors remain editable foreground shapes and do not consume decoration budget. */
  semantic?: boolean
  /** Card/container outline intentionally surrounds, but does not obscure, its content. */
  contentContainer?: boolean
  strokeRole?: AcademicColorRole
}

export type AcademicMeasuredSlot = AcademicTextSlot | AcademicMediaSlot | AcademicTableSlot | AcademicGuideSlot

export interface AcademicMeasurement {
  pattern: AcademicLayoutPattern
  slots: AcademicMeasuredSlot[]
}

export function snap(value: number, grid: number): number {
  return Math.round(value / grid) * grid
}

export function snapUp(value: number, grid: number): number {
  return Math.ceil(value / grid) * grid
}

export function snapDown(value: number, grid: number): number {
  return Math.floor(value / grid) * grid
}

function geometryFor(theme: ThemePack | undefined): ThemeGeometry {
  return theme?.tokens.geometry ?? FALLBACK_GEOMETRY
}

export function estimatedTextHeight(
  value: string | undefined,
  role: TextStyleRole,
  width: number,
  theme?: ThemePack,
  fontSizePt?: number,
  capacityFactor = 1,
): number {
  if (!value) return 0
  if (hasEnglishTypography(theme)) return englishRoleHeight(value, role, width * capacityFactor, theme!, fontSizePt)
  const resolved = resolveTextStyle(role, theme?.style ?? DEFAULT_ACADEMIC_STYLE)
  const pixelsPerEm = (fontSizePt ?? resolved.fontSizePt) * (96 / 72)
  const capacityPerLine = Math.max(1, width / pixelsPerEm * capacityFactor)
  const explicitLines = Math.max(1, value.split(/\r?\n/).length)
  const lines = Math.max(explicitLines, Math.ceil(weightedTextUnits(value) / capacityPerLine))
  const lineHeight = ['deckTitle', 'slideTitle', 'sectionTitle'].includes(role)
    ? Math.max(1.05, resolved.lineHeight / 100)
    : Math.max(1.1, resolved.lineHeight / 100)
  return Math.ceil(lines * pixelsPerEm * lineHeight + 4)
}

export function measureTitleBox(layout: LayoutDefinition, theme?: ThemePack): ElementBox {
  const geometry = geometryFor(theme)
  if (hasEnglishTypography(theme)) return { ...geometry.titleZone }
  const multiplier = layout.recipe.titleLines === 2 ? 2.125 : 1
  return {
    ...geometry.titleZone,
    h: snapUp(geometry.titleZone.h * multiplier, geometry.gridSize),
  }
}

export interface SlideTitleFitMeasurement {
  fontSizePt: number
  fits: boolean
}

const INSTITUTIONAL_BODY_TITLE_HORIZONTAL_INSET_PX = 24

function slideTitleMeasureWidth(box: ElementBox, theme?: ThemePack): number {
  const institutional = theme?.manifest.capabilities?.includes('institutional-report') ?? false
  return Math.max(1, box.w - (institutional ? INSTITUTIONAL_BODY_TITLE_HORIZONTAL_INSET_PX : 0))
}

/**
 * Resolve a deterministic, renderer-owned title size. A small glyph-overhang
 * reserve and a conservative bold-font width factor keep long mixed CJK/Latin
 * titles inside the shared one-line title zone without changing its alignment
 * or exposing arbitrary geometry to the layout model.
 */
export function measureSlideTitleFit(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  theme?: ThemePack,
): SlideTitleFitMeasurement {
  const box = measureTitleBox(layout, theme)
  const style = theme?.style ?? DEFAULT_ACADEMIC_STYLE
  const base = resolveTextStyle('slideTitle', style).fontSizePt
  const value = slide.titleRef ? resolveContentRef(slide, slide.titleRef) : undefined
  if (!value) return { fontSizePt: base, fits: true }
  if (hasEnglishTypography(theme)) {
    return fitEnglishSlideTitle(value, box, base)
  }
  if (theme?.manifest.capabilities?.includes('institutional-report')) {
    return { fontSizePt: base, fits: estimatedTextHeight(value, 'slideTitle', slideTitleMeasureWidth(box, theme), theme, base) <= box.h }
  }
  const measureWidth = slideTitleMeasureWidth(box, theme)
  if (layout.recipe.titleLines === 2) {
    return {
      fontSizePt: base,
      fits: estimatedTextHeight(value, 'slideTitle', measureWidth, theme, base) <= box.h,
    }
  }

  const geometry = geometryFor(theme)
  const availableWidth = Math.max(1, measureWidth - geometry.gridSize * 2)
  const units = Math.max(1, weightedTextUnits(value))
  // The copied H175 title zone has zero native textbox insets. Its 28 pt
  // Microsoft YaHei headings were verified in PowerPoint: the general 18%
  // overhang reserve rejects titles that actually fit at 26-28 pt and then
  // needlessly lowers them into a two-line title band.
  const formalDefense = theme?.manifest.capabilities?.includes('formal-defense') ?? false
  const conservativeWidthFactor = formalDefense ? 1.04 : 1.18
  const safeRaw = availableWidth / (units * (96 / 72) * conservativeWidthFactor)
  const safe = formalDefense ? Math.round(safeRaw) : Math.floor(safeRaw)
  const bodyTitle = resolveTextStyle('bodyTitle', style).fontSizePt
  const institutional = theme?.manifest.capabilities?.includes('institutional-report') ?? false
  const minimum = base >= 35 ? 35 : Math.max(bodyTitle + 2, base - (institutional ? 3 : 2))
  const fontSizePt = Math.min(base, Math.max(minimum, safe))
  const measuredFit = estimatedTextHeight(value, 'slideTitle', measureWidth, theme, fontSizePt) <= box.h
  return {
    fontSizePt,
    // General academic themes honor the conservative bold-width preflight:
    // when it falls below the minimum readable size, the two-line sibling is
    // required. The institutional report is the sole calibrated exception;
    // its real PowerPoint title zone and 29pt floor were measured together.
    fits: measuredFit && (institutional || safe >= minimum),
  }
}

export function measureContentArea(
  layout: LayoutDefinition,
  theme: ThemePack | undefined,
  hasTitle: boolean,
): ElementBox {
  const geometry = geometryFor(theme)
  if (!hasTitle) {
    const y = snap(geometry.outerMarginTop + 64, geometry.gridSize)
    return {
      x: geometry.outerMarginX,
      y,
      w: CANVAS_WIDTH - geometry.outerMarginX * 2,
      h: snapDown(geometry.contentBottomY - y, geometry.gridSize),
    }
  }
  const title = measureTitleBox(layout, theme)
  const y = snap(title.y + title.h + geometry.titleRuleGap + geometry.titleToContentGap, geometry.gridSize)
  return {
    x: geometry.outerMarginX,
    y,
    w: CANVAS_WIDTH - geometry.outerMarginX * 2,
    h: snapDown(geometry.contentBottomY - y, geometry.gridSize),
  }
}

function mediaCaptionGap(theme: ThemePack | undefined): number {
  const geometry = geometryFor(theme)
  return snap(theme?.tokens.media.captionGap ?? 12, geometry.gridSize)
}

export function measureMediaCaptionHeight(
  slide: NormalizedSlide,
  block: NormalizedBlock,
  width: number,
  theme?: ThemePack,
): number {
  if (block.kind !== 'image' && block.kind !== 'chart') return 0
  const grid = geometryFor(theme).gridSize
  const gap = mediaCaptionGap(theme)
  let height = 0
  if (block.titleRef) {
    height += Math.max(28, snapUp(estimatedTextHeight(resolveContentRef(slide, block.titleRef), 'bodyTitle', width, theme), grid))
  }
  if (block.titleRef && block.bodyRef) height += gap
  if (block.bodyRef) {
    height += Math.max(20, snapUp(estimatedTextHeight(resolveContentRef(slide, block.bodyRef), 'caption', width, theme), grid))
  }
  return height
}

function gridFrames(area: ElementBox, count: number, columns: number, rowGap: number, columnGap: number, grid: number): ElementBox[] {
  if (count <= 0) return []
  const rows = Math.ceil(count / columns)
  const columnWidth = snapDown((area.w - columnGap * (columns - 1)) / columns, grid)
  const rowHeight = snapDown((area.h - rowGap * Math.max(0, rows - 1)) / rows, grid)
  return Array.from({ length: count }, (_, index) => {
    const column = index % columns
    const row = Math.floor(index / columns)
    const width = column === columns - 1 ? area.w - (columnWidth + columnGap) * (columns - 1) : columnWidth
    return {
      x: area.x + column * (columnWidth + columnGap),
      y: area.y + row * (rowHeight + rowGap),
      w: width,
      h: rowHeight,
    }
  })
}

function threePointFrames(
  area: ElementBox,
  arrangement: NonNullable<LayoutDefinition['recipe']['trioArrangement']>,
  geometry: ThemeGeometry,
): ElementBox[] {
  const grid = geometry.gridSize
  const gap = snap(geometry.gutter, grid)
  if (arrangement === 'signature-side') {
    const firstY = snap(Math.max(184, area.y + 16), grid)
    const rowGap = snap(30, grid)
    const rowH = snapDown(Math.min(124, (area.y + area.h - firstY - rowGap * 2) / 3), grid)
    const frameX = snap(area.x + 56, grid)
    const frameW = snapDown(area.w * 0.72, grid)
    return Array.from({ length: 3 }, (_, index) => ({
      x: frameX,
      y: firstY + index * (rowH + rowGap),
      w: frameW,
      h: rowH,
    }))
  }
  if (arrangement === 'label-rows') return gridFrames(area, 3, 1, snap(20, grid), 0, grid)

  if (arrangement === 'feature-top') {
    const topHeight = snapDown(area.h * 0.38, grid)
    const bottom = { x: area.x, y: area.y + topHeight + gap, w: area.w, h: area.h - topHeight - gap }
    return [
      { x: area.x, y: area.y, w: area.w, h: topHeight },
      ...gridFrames(bottom, 2, 2, 0, gap, grid),
    ]
  }

  const mainWidth = snapDown(area.w * 0.52, grid)
  const sideWidth = area.w - mainWidth - gap
  const sideX = arrangement === 'feature-left' ? area.x + mainWidth + gap : area.x
  const side = { x: sideX, y: area.y, w: sideWidth, h: area.h }
  const main = {
    x: arrangement === 'feature-left' ? area.x : area.x + sideWidth + gap,
    y: area.y, w: mainWidth, h: area.h,
  }
  return [main, ...gridFrames(side, 2, 1, gap, 0, grid)]
}

function measureTextRecipe(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): Pick<LayoutMeasurement, 'surfaceBand' | 'textFrames'> {
  const geometry = geometryFor(theme)
  const blocks = slide.blocks.filter(isSupportingTextBlock)
  if (layout.recipe.trioArrangement) {
    return { textFrames: threePointFrames(content, layout.recipe.trioArrangement, geometry) }
  }
  if (layout.recipe.surfaceBand) {
    const insetY = snap(layout.recipe.surfaceBand.insetY, geometry.gridSize)
    const padding = snap(layout.recipe.surfaceBand.padding, geometry.gridSize)
    const surfaceBand = {
      x: content.x,
      y: content.y + insetY,
      w: content.w,
      h: content.h - insetY * 2,
    }
    const inner = {
      x: surfaceBand.x + padding,
      y: surfaceBand.y + padding,
      w: surfaceBand.w - padding * 2,
      h: surfaceBand.h - padding * 2,
    }
    return {
      surfaceBand,
      textFrames: gridFrames(
        inner,
        blocks.length,
        layout.recipe.columns ?? 1,
        0,
        geometry.gutter,
        geometry.gridSize,
      ),
    }
  }

  if (layout.recipe.kind === 'text-list') {
    const gap = snap(24, geometry.gridSize)
    const frames = gridFrames(content, blocks.length, 1, gap, 0, geometry.gridSize)
    return { textFrames: frames.map((frame) => ({ ...frame, x: frame.x + 12, w: frame.w - 12 })) }
  }

  return {
    textFrames: gridFrames(
      content,
      blocks.length,
      layout.recipe.columns ?? 1,
      28,
      geometry.gutter,
      geometry.gridSize,
    ),
  }
}

function measurePackedTextBlockHeight(
  slide: NormalizedSlide,
  block: Extract<NormalizedBlock, { kind: 'text' }>,
  width: number,
  theme: ThemePack | undefined,
  withMarker: boolean,
): number {
  const geometry = geometryFor(theme)
  const gap = snap(16, geometry.gridSize)
  const bodyWidth = Math.max(geometry.gridSize, width - (withMarker && block.titleRef ? snap(24, geometry.gridSize) : 0))
  const titleRole = block.titleRef ? rendererTextRole(slide, block.titleRef) : undefined
  const bodyRole = block.bodyRef ? rendererTextRole(slide, block.bodyRef) : undefined
  const titleHeight = block.titleRef
    ? Math.max(
      snap(44, geometry.gridSize),
      snapUp(estimatedTextHeight(resolveContentRef(slide, block.titleRef), titleRole!, width, theme) + 8, geometry.gridSize),
    )
    : 0
  const bodyHeight = block.bodyRef
    ? Math.max(
      snap(32, geometry.gridSize),
      snapUp(estimatedTextHeight(
        resolveContentRef(slide, block.bodyRef),
        bodyRole!,
        bodyWidth,
        theme,
        undefined,
        SUPPORTING_PACKED_BODY_CAPACITY_FACTOR,
      ) + 8, geometry.gridSize),
    )
    : 0
  return titleHeight + bodyHeight + (block.titleRef && block.bodyRef ? gap : 0)
}

const SUPPORTING_SIDE_TEXT_WIDTH_RATIO = 0.64
const SUPPORTING_SIDE_MEDIA_WIDTH_RATIO = 0.32
const SUPPORTING_SIDE_EDGE_INSET = 24
const SUPPORTING_SIDE_MINIMUM_GAP = 20
export const SUPPORTING_PACKED_BODY_CAPACITY_FACTOR = 0.94
const SUPPORTING_ROW_MEDIA_WIDTH_RATIO = 0.72
const SUPPORTING_ROW_MEDIA_MAX_HEIGHT_RATIO = 0.6
const SUPPORTING_ROW_MEDIA_ASPECT_RATIO = 2.5
const SUPPORTING_ROW_BAND_GAP = 32

function measureSupportingIllustration(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): Pick<LayoutMeasurement, 'textFrames' | 'mediaFrames'> {
  const geometry = geometryFor(theme)
  const recipe = layout.recipe.supportingIllustration
  const textBlocks = slide.blocks.filter((block): block is Extract<NormalizedBlock, { kind: 'text' }> => block.kind === 'text')
  const illustration = slide.blocks.find(
    (block) => block.kind === 'image' && block.visualRole === 'supporting-illustration',
  )
  if (!recipe || !illustration || textBlocks.length < 2 || textBlocks.length > 3) {
    return { textFrames: [], mediaFrames: [] }
  }

  if (recipe.variant === 'right-third' || recipe.variant === 'left-third') {
    if (recipe.textPacking !== 'distributed-vertical') return { textFrames: [], mediaFrames: [] }

    // The semantic variant owns fixed proportions: 64% text, 32% media, and
    // the remaining 4% as a gutter. No theme or model may override geometry.
    const textWidth = snapDown(content.w * SUPPORTING_SIDE_TEXT_WIDTH_RATIO, geometry.gridSize)
    const mediaWidth = snapDown(content.w * SUPPORTING_SIDE_MEDIA_WIDTH_RATIO, geometry.gridSize)
    const mediaBox: ElementBox = {
      x: recipe.variant === 'right-third' ? content.x + content.w - mediaWidth : content.x,
      y: content.y,
      w: mediaWidth,
      h: content.h,
    }
    const heights = textBlocks.map((block) =>
      measurePackedTextBlockHeight(slide, block, textWidth, theme, Boolean(layout.recipe.listStyle)))
    const edgeInset = snap(SUPPORTING_SIDE_EDGE_INSET, geometry.gridSize)
    const minimumGap = snap(SUPPORTING_SIDE_MINIMUM_GAP, geometry.gridSize)
    const availableGap = content.h - edgeInset * 2 - heights.reduce((sum, height) => sum + height, 0)
    if (availableGap < minimumGap * Math.max(0, heights.length - 1)) {
      return { textFrames: [], mediaFrames: [{ blockId: illustration.id, box: mediaBox }] }
    }
    const distributedGap = heights.length > 1
      ? snapDown(availableGap / (heights.length - 1), geometry.gridSize)
      : 0
    let y = content.y + edgeInset
    const textX = recipe.variant === 'right-third' ? content.x : content.x + content.w - textWidth
    const textFrames = heights.map((height) => {
      const frame = { x: textX, y, w: textWidth, h: height }
      y += height + distributedGap
      return frame
    })
    return {
      textFrames,
      mediaFrames: [{ blockId: illustration.id, box: mediaBox }],
    }
  }

  if (recipe.textPacking !== 'horizontal-row') return { textFrames: [], mediaFrames: [] }

  // Row variants reserve a centered 2.5:1 illustration band and a full-width
  // text row. Ratios are renderer-owned semantic constants; only the theme's
  // grid and gutter tokens participate in the resolved coordinates.
  const mediaWidth = snapDown(content.w * SUPPORTING_ROW_MEDIA_WIDTH_RATIO, geometry.gridSize)
  const bandGap = snap(SUPPORTING_ROW_BAND_GAP, geometry.gridSize)
  const columnGap = snap(geometry.gutter, geometry.gridSize)
  const columnWidth = snapDown(
    (content.w - columnGap * (textBlocks.length - 1)) / textBlocks.length,
    geometry.gridSize,
  )
  const measuredHeights = textBlocks.map((block) =>
    measurePackedTextBlockHeight(slide, block, columnWidth, theme, Boolean(layout.recipe.listStyle)))
  const requiredTextRowHeight = Math.max(...measuredHeights)
  const desiredMediaHeight = Math.min(
    content.h * SUPPORTING_ROW_MEDIA_MAX_HEIGHT_RATIO,
    mediaWidth / SUPPORTING_ROW_MEDIA_ASPECT_RATIO,
  )
  // A two-line page title reduces the content height. Preserve the full text
  // row first and shrink only the decorative band when necessary; this keeps
  // real two-item arguments eligible without reducing or rewriting source
  // text. The candidate QA gate still enforces the minimum useful media size.
  const mediaHeight = snapDown(
    Math.min(desiredMediaHeight, content.h - bandGap - requiredTextRowHeight),
    geometry.gridSize,
  )
  const textRowHeight = snapDown(content.h - mediaHeight - bandGap, geometry.gridSize)
  const textFrames = textBlocks.map((_block, index) => ({
    x: content.x + index * (columnWidth + columnGap),
    y: recipe.variant === 'top-band' ? content.y + mediaHeight + bandGap : content.y,
    w: index === textBlocks.length - 1
      ? content.w - (columnWidth + columnGap) * (textBlocks.length - 1)
      : columnWidth,
    h: textRowHeight,
  }))
  const mediaBox: ElementBox = {
    x: snap(content.x + (content.w - mediaWidth) / 2, geometry.gridSize),
    y: recipe.variant === 'top-band' ? content.y : content.y + textRowHeight + bandGap,
    w: mediaWidth,
    h: mediaHeight,
  }
  if (mediaHeight <= 0 || textRowHeight <= 0 || measuredHeights.some((height) => height > textRowHeight)) {
    return { textFrames: [], mediaFrames: [{ blockId: illustration.id, box: mediaBox }] }
  }
  return { textFrames, mediaFrames: [{ blockId: illustration.id, box: mediaBox }] }
}

function measureContentsOrReferences(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): ElementBox[] {
  const geometry = geometryFor(theme)
  const blocks = layout.recipe.kind === 'references'
    ? slide.blocks.filter((block) => block.kind === 'reference')
    : slide.blocks.filter(isSupportingTextBlock)
  if (layout.recipe.kind === 'references') {
    const columns = layout.recipe.columns ?? 1
    return gridFrames(
      content,
      blocks.length,
      columns,
      columns > 1 ? 8 : 12,
      columns > 1 ? geometry.gutter : 0,
      geometry.gridSize,
    )
  }
  const gap = snap(22, geometry.gridSize)
  const rowHeight = snapDown(
    Math.max(44, Math.min(72, (content.h - Math.max(0, blocks.length - 1) * gap) / Math.max(1, blocks.length))),
    geometry.gridSize,
  )
  return blocks.map((_block, index) => ({
    x: content.x + 20,
    y: content.y + index * (rowHeight + gap),
    w: content.w - 80,
    h: rowHeight,
  }))
}

function measureMediaFull(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): Pick<LayoutMeasurement, 'textFrames' | 'mediaFrames'> {
  const geometry = geometryFor(theme)
  const media = slide.blocks.filter(isVisualBlock)[0]
  if (!media) return { textFrames: [], mediaFrames: [] }
  const textBlocks = slide.blocks.filter(isSupportingTextBlock)
  const headerHeight = (media.kind === 'image' || media.kind === 'chart') && media.titleRef
    ? Math.max(28, snapUp(estimatedTextHeight(resolveContentRef(slide, media.titleRef), 'bodyTitle', content.w, theme), geometry.gridSize))
    : 0
  const captionRef = (media.kind === 'image' || media.kind === 'chart') ? media.bodyRef : undefined
  const captionHeight = captionRef
    ? Math.max(20, snapUp(estimatedTextHeight(resolveContentRef(slide, captionRef), 'caption', content.w, theme), geometry.gridSize))
    : 0
  const gap = mediaCaptionGap(theme)
  const notes = layout.recipe.notes
  const notesGap = notes && textBlocks.length ? snap(16, geometry.gridSize) : 0
  let notesHeight = notes && textBlocks.length
    ? snapDown(Math.min(notes.maxHeight, Math.max(notes.minHeight, textBlocks.length * notes.heightPerBlock)), geometry.gridSize)
    : 0
  if (hasEnglishTypography(theme) && notes && textBlocks.length) {
    const columns = Math.min(notes.maxColumns, textBlocks.length)
    const width = Math.floor((content.w - geometry.gutter * (columns - 1)) / columns)
    const heights = textBlocks.map((block) => {
      const titleRef = block.kind === 'text' ? block.titleRef : undefined
      const bodyRef = block.bodyRef
      const heading = titleRef ? Math.max(32, estimatedTextHeight(resolveContentRef(slide, titleRef), 'bodyTitle', width, theme)) : 0
      const body = bodyRef ? estimatedTextHeight(resolveContentRef(slide, bodyRef), block.kind === 'reference' ? 'reference' : 'body', width, theme) : 0
      return heading + body + (heading && body ? 8 : 0) + 12
    })
    notesHeight = Math.max(notesHeight, Math.max(...heights) * Math.ceil(textBlocks.length / columns))
  }
  const mediaY = content.y + headerHeight + (headerHeight ? gap : 0)
  const mediaHeight = snapDown(
    content.h - headerHeight - (headerHeight ? gap : 0) - captionHeight - (captionHeight ? gap : 0) - notesHeight - notesGap,
    geometry.gridSize,
  )
  const mediaBox = { x: content.x, y: mediaY, w: content.w, h: mediaHeight }
  const headingBox = headerHeight ? { x: content.x, y: content.y, w: content.w, h: headerHeight } : undefined
  const captionBox = captionHeight
    ? { x: content.x, y: mediaBox.y + mediaBox.h + gap, w: content.w, h: captionHeight }
    : undefined
  const notesY = mediaBox.y + mediaBox.h + (captionHeight ? gap + captionHeight : 0) + notesGap
  const textFrames = notes && textBlocks.length
    ? gridFrames(
      { x: content.x, y: notesY, w: content.w, h: notesHeight },
      textBlocks.length,
      Math.min(notes.maxColumns, textBlocks.length),
      0,
      geometry.gutter,
      geometry.gridSize,
    )
    : []
  return {
    textFrames,
    mediaFrames: [{ blockId: media.id, box: mediaBox, ...(headingBox ? { headingBox } : {}), ...(captionBox ? { captionBox } : {}) }],
  }
}

function measureMediaSide(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): Pick<LayoutMeasurement, 'textFrames' | 'mediaFrames'> {
  const geometry = geometryFor(theme)
  const media = slide.blocks.filter(isVisualBlock)[0]
  if (!media) return { textFrames: [], mediaFrames: [] }
  const textBlocks = slide.blocks.filter(isSupportingTextBlock)
  const leftWidth = snapDown((content.w - geometry.gutter) * 0.48, geometry.gridSize)
  const rightWidth = content.w - geometry.gutter - leftWidth
  const mediaOnLeft = layout.recipe.mediaPosition === 'left'
  const mediaWidth = mediaOnLeft ? leftWidth : rightWidth
  const captionHeight = measureMediaCaptionHeight(slide, media, mediaWidth, theme)
  const captionGap = captionHeight ? mediaCaptionGap(theme) : 0
  const mediaHeight = snapDown(content.h - captionHeight - captionGap, geometry.gridSize)
  const mediaBox = mediaOnLeft
    ? { x: content.x, y: content.y, w: leftWidth, h: mediaHeight }
    : { x: content.x + leftWidth + geometry.gutter, y: content.y, w: rightWidth, h: mediaHeight }
  const textBox = mediaOnLeft
    ? { x: content.x + leftWidth + geometry.gutter, y: content.y, w: rightWidth, h: content.h }
    : { x: content.x, y: content.y, w: leftWidth, h: content.h }
  const captionBox = captionHeight
    ? { x: mediaBox.x, y: mediaBox.y + mediaBox.h + captionGap, w: mediaBox.w, h: captionHeight }
    : undefined
  const rowGap = snap(hasEnglishTypography(theme) ? 16 : 22, geometry.gridSize)
  let textFrames = gridFrames(textBox, textBlocks.length, 1, rowGap, 0, geometry.gridSize)
  if (hasEnglishTypography(theme) && textBlocks.length > 1) {
    // English explanations often differ substantially in length. Reserving an
    // equal half-column for each wastes space while the longer peer overflows.
    // Keep peer fonts identical and distribute the available height instead.
    const heights = textBlocks.map((block) => {
      const titleRef = block.kind === 'text' ? block.titleRef : undefined
      const heading = titleRef ? Math.max(32, snapUp(estimatedTextHeight(
        resolveContentRef(slide, titleRef), rendererTextRole(slide, titleRef), textBox.w, theme,
      ), geometry.gridSize)) : 0
      const body = block.bodyRef ? snapUp(estimatedTextHeight(
        resolveContentRef(slide, block.bodyRef), rendererTextRole(slide, block.bodyRef), textBox.w, theme,
      ), geometry.gridSize) : 0
      return heading + body + (heading && body ? 8 : 0) + 4
    })
    const spare = textBox.h - rowGap * (textBlocks.length - 1) - heights.reduce((sum, h) => sum + h, 0)
    if (spare >= 0) {
      let y = textBox.y
      textFrames = heights.map((height, index) => {
        const h = index === heights.length - 1 ? textBox.y + textBox.h - y
          : height + snapDown(spare / heights.length, geometry.gridSize)
        const frame = { x: textBox.x, y, w: textBox.w, h }
        y += h + rowGap
        return frame
      })
    }
  }
  return {
    textFrames,
    mediaFrames: [{ blockId: media.id, box: mediaBox, ...(captionBox ? { captionBox } : {}) }],
  }
}

function measureMediaGrid(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): MeasuredMediaFrame[] {
  const geometry = geometryFor(theme)
  const media = slide.blocks.filter(isVisualBlock)
  const cells = gridFrames(
    content,
    media.length,
    layout.recipe.columns ?? 2,
    geometry.gutter,
    geometry.gutter,
    geometry.gridSize,
  )
  return media.map((block, index) => {
    const cell = cells[index]!
    const captionHeight = measureMediaCaptionHeight(slide, block, cell.w, theme)
    const captionGap = captionHeight ? mediaCaptionGap(theme) : 0
    const mediaHeight = snapDown(cell.h - captionHeight - captionGap, geometry.gridSize)
    const box = { x: cell.x, y: cell.y, w: cell.w, h: mediaHeight }
    const captionBox = captionHeight
      ? { x: cell.x, y: box.y + box.h + captionGap, w: cell.w, h: captionHeight }
      : undefined
    return { blockId: block.id, box, ...(captionBox ? { captionBox } : {}) }
  })
}

type AcademicTextBlock = Extract<NormalizedBlock, { kind: 'text' | 'reference' }>

interface AcademicTextOptions {
  align?: 'left' | 'center' | 'right'
  vertical?: 'top' | 'center' | 'bottom'
  marker?: number
  gap?: number
}

function insetBox(box: ElementBox, x: number, y = x): ElementBox {
  return { x: box.x + x, y: box.y + y, w: box.w - x * 2, h: box.h - y * 2 }
}

function snappedBox(box: ElementBox, grid = 4): ElementBox {
  return {
    x: snap(box.x, grid),
    y: snap(box.y, grid),
    w: Math.max(grid, snap(box.w, grid)),
    h: Math.max(grid, snap(box.h, grid)),
  }
}

function textRefs(block: AcademicTextBlock): { titleRef?: string; bodyRef?: string } {
  if (block.kind === 'reference') return { bodyRef: block.bodyRef }
  return { titleRef: block.titleRef, bodyRef: block.bodyRef }
}

function academicTextSlots(
  slide: NormalizedSlide,
  block: AcademicTextBlock,
  box: ElementBox,
  theme: ThemePack | undefined,
  options: AcademicTextOptions = {},
): AcademicTextSlot[] {
  const refs = textRefs(block)
  const grid = geometryFor(theme).gridSize
  const gap = snap(options.gap ?? 12, grid)
  const align = options.align ?? 'left'
  const marker = options.marker === undefined ? undefined : { type: 'number' as const, startAt: options.marker }
  const titleRole = refs.titleRef ? rendererTextRole(slide, refs.titleRef) : undefined
  const bodyRole = refs.bodyRef ? rendererTextRole(slide, refs.bodyRef) : undefined
  const bodyMeasureWidth = Math.max(grid, box.w - (marker && refs.titleRef ? 20 : 0))
  const titleNeed = refs.titleRef && titleRole
    ? Math.max(snap(36, grid), snapUp(estimatedTextHeight(resolveContentRef(slide, refs.titleRef), titleRole, box.w, theme) + 8, grid))
    : 0
  const bodyNeed = refs.bodyRef && bodyRole
    ? Math.max(snap(28, grid), snapUp(estimatedTextHeight(resolveContentRef(slide, refs.bodyRef), bodyRole, bodyMeasureWidth, theme) + 8, grid))
    : 0
  const pairGap = refs.titleRef && refs.bodyRef ? gap : 0
  const groupHeight = titleNeed + bodyNeed + pairGap
  const vertical = options.vertical ?? 'center'
  const free = Math.max(0, box.h - groupHeight)
  let y = box.y + (vertical === 'center' ? snapDown(free / 2, grid) : vertical === 'bottom' ? snapDown(free, grid) : 0)
  const slots: AcademicTextSlot[] = []
  if (refs.titleRef && titleRole) {
    const h = Math.min(titleNeed, Math.max(grid, box.y + box.h - y - (refs.bodyRef ? gap + Math.min(bodyNeed, box.h) : 0)))
    slots.push({
      kind: 'text', contentRef: refs.titleRef, styleRole: titleRole,
      box: { x: box.x, y, w: box.w, h }, align, valign: 'middle',
      ...(marker ? { listMarker: marker } : {}),
    })
    y += h + (refs.bodyRef ? gap : 0)
  }
  if (refs.bodyRef && bodyRole) {
    const h = Math.max(grid, Math.min(bodyNeed, box.y + box.h - y))
    slots.push({
      kind: 'text', contentRef: refs.bodyRef, styleRole: bodyRole,
      box: { x: box.x + (marker && refs.titleRef ? 20 : 0), y, w: box.w - (marker && refs.titleRef ? 20 : 0), h },
      align, valign: 'middle', ...(!refs.titleRef && marker ? { listMarker: marker } : {}),
    })
  }
  return slots
}

function academicMetricSlots(
  metric: MetricBlock,
  area: ElementBox,
  mode: 'focus' | 'delta' | 'compact' | 'micro' | 'micro-tall',
): AcademicTextSlot[] {
  const slots: AcademicTextSlot[] = []
  const add = (
    ref: string | undefined,
    styleRole: TextStyleRole,
    box: ElementBox,
    align: AcademicTextSlot['align'] = 'left',
  ) => {
    if (ref) slots.push({ kind: 'text', contentRef: ref, styleRole, box: snappedBox(box), align, valign: 'middle' })
  }
  if (mode === 'focus') {
    add(metric.labelRef, 'metricLabel', { x: area.x + 80, y: area.y + 20, w: area.w - 160, h: 52 }, 'center')
    const row = { x: area.x + 88, y: area.y + 84, w: area.w - 176, h: 132 }
    const unitW = metric.unitRef ? Math.min(164, Math.max(96, snapDown(row.w * 0.22, 4))) : 0
    add(metric.valueRef, 'metricValue', { x: row.x, y: row.y, w: row.w - unitW, h: row.h }, metric.unitRef ? 'right' : 'center')
    if (metric.unitRef) add(metric.unitRef, 'metricLabel', { x: row.x + row.w - unitW + 8, y: row.y + 36, w: unitW - 8, h: 72 })
    add(metric.comparisonRef, 'metricLabel', { x: area.x + 120, y: area.y + 236, w: area.w - 240, h: 48 }, 'center')
    add(metric.contextRef, 'body', { x: area.x + 128, y: area.y + 308, w: area.w - 256, h: 88 }, 'center')
    return slots
  }
  if (mode === 'delta') {
    add(metric.labelRef, 'metricLabel', { x: area.x + 28, y: area.y + 24, w: area.w * 0.58, h: 48 })
    const valueW = snapDown(area.w * 0.55, 4)
    const unitW = metric.unitRef ? 116 : 0
    add(metric.valueRef, 'metricValue', { x: area.x + 28, y: area.y + 92, w: valueW - unitW, h: 140 }, metric.unitRef ? 'right' : 'left')
    if (metric.unitRef) add(metric.unitRef, 'metricLabel', { x: area.x + valueW - unitW + 40, y: area.y + 132, w: unitW - 12, h: 64 })
    add(metric.comparisonRef, 'metricLabel', { x: area.x + area.w * 0.66, y: area.y + 104, w: area.w * 0.3, h: 104 }, 'center')
    add(metric.contextRef, 'body', { x: area.x + 28, y: area.y + area.h - 116, w: area.w - 56, h: 84 })
    return slots
  }
  if (mode === 'micro' || mode === 'micro-tall') {
    const labelHeight = mode === 'micro-tall' ? 64 : 36
    const offset = labelHeight - 36
    add(metric.labelRef, 'metricLabel', { x: area.x + 12, y: area.y + 4, w: area.w - 24, h: labelHeight }, 'center')
    const valueRow = { x: area.x + 12, y: area.y + 42 + offset, w: area.w - 24, h: 96 }
    if (metric.unitRef) {
      // A 220px group made ordinary sourced values such as "95.2" wrap at
      // the theme-owned 64pt metric size once a unit was present. Keep the
      // value and unit as one centered group, but allocate enough width for a
      // readable single-line value instead of shrinking typography.
      const groupW = Math.min(valueRow.w, 320)
      const unitW = Math.min(72, Math.max(48, snapDown(groupW * 0.23, 4)))
      const valueW = groupW - unitW - 8
      const groupX = valueRow.x + (valueRow.w - groupW) / 2
      add(metric.valueRef, 'metricValue', { x: groupX, y: valueRow.y, w: valueW, h: valueRow.h }, 'right')
      add(metric.unitRef, 'metricLabel', { x: groupX + valueW + 8, y: valueRow.y, w: unitW, h: valueRow.h })
    } else {
      add(metric.valueRef, 'metricValue', valueRow, 'center')
    }
    add(metric.comparisonRef, 'metricLabel', { x: area.x + 16, y: area.y + 140 + offset, w: area.w - 32, h: 32 }, 'center')
    add(metric.contextRef, 'body', { x: area.x + 16, y: area.y + 174 + offset, w: area.w - 32, h: Math.max(30, area.h - 174 - offset) }, 'center')
    return slots
  }
  add(metric.labelRef, 'metricLabel', { x: area.x + 20, y: area.y + 12, w: area.w - 40, h: 44 })
  const compactValueRow = { x: area.x + 20, y: area.y + 64, w: area.w - 40, h: 116 }
  if (metric.unitRef) {
    const groupW = Math.min(compactValueRow.w, 360)
    const unitW = Math.min(88, Math.max(56, snapDown(groupW * 0.24, 4)))
    const valueW = groupW - unitW - 8
    const groupX = compactValueRow.x + (compactValueRow.w - groupW) / 2
    add(metric.valueRef, 'metricValue', { x: groupX, y: compactValueRow.y, w: valueW, h: compactValueRow.h }, 'right')
    add(metric.unitRef, 'metricLabel', { x: groupX + valueW + 8, y: compactValueRow.y, w: unitW, h: compactValueRow.h })
  } else {
    add(metric.valueRef, 'metricValue', compactValueRow, 'center')
  }
  add(metric.comparisonRef, 'metricLabel', { x: area.x + 24, y: area.y + 196, w: area.w - 48, h: 48 })
  add(metric.contextRef, 'body', { x: area.x + 24, y: area.y + 264, w: area.w - 48, h: Math.max(60, area.h - 288) })
  return slots
}

/** Real English copy, not compact projection text, controls the shared rows. */
export function measureEnglishMetricMultiples(
  slide: NormalizedSlide,
  metrics: MetricBlock[],
  content: ElementBox,
  theme: ThemePack,
): AcademicMeasurement {
  const grid = geometryFor(theme).gridSize
  const columns = Math.max(1, metrics.length <= 3 ? metrics.length : 2)
  const rows = Math.ceil(metrics.length / columns)
  const width = snapDown((content.w - 40 - 24 * (columns - 1)) / columns, grid)
  const valueWidth = (metric: MetricBlock) => {
    const groupW = Math.min(width - 24, 320)
    const unitW = Math.min(72, Math.max(48, snapDown(groupW * 0.23, grid)))
    return metric.unitRef ? groupW - unitW - 8 : width - 24
  }
  const valueStyle = resolveTextStyle('metricValue', theme.style)
  const valueSize = Math.min(valueStyle.fontSizePt, ...metrics.map(metric => {
    const value = resolveContentRef(slide, metric.valueRef)
    const floor = Math.min(valueStyle.fontSizePt, 48)
    const oneLineSize = Math.max(floor, Math.floor(valueWidth(metric) / (Math.max(1, weightedTextUnits(value)) * 96 / 72)))
    return Math.min(oneLineSize, fitEnglishFont(value, { x: 0, y: 0, w: valueWidth(metric), h: 128 },
      valueStyle.fontSizePt, floor, valueStyle.lineHeight, 0, valueStyle.bold))
  }))
  const maxHeight = (ref: (metric: MetricBlock) => string | undefined, role: TextStyleRole, w: number, size?: number) =>
    Math.max(0, ...metrics.map(metric => {
      const contentRef = ref(metric)
      return snapUp(estimatedTextHeight(contentRef ? resolveContentRef(slide, contentRef) : undefined, role, w, theme, size), grid)
    }))
  let labelSize = resolveTextStyle('metricLabel', theme.style).fontSizePt
  let contextSize = resolveTextStyle('body', theme.style).fontSizePt
  let labelH = Math.max(36, maxHeight(m => m.labelRef, 'metricLabel', width - 24, labelSize) + 8)
  const availableH = snapDown((content.h - 24 - (rows - 1) * 20) / rows, grid)
  const valueH = Math.min(160, Math.max(96, ...metrics.map(metric => snapUp(estimatedTextHeight(
    resolveContentRef(slide, metric.valueRef), 'metricValue', valueWidth(metric), theme, valueSize,
  ) + 8, grid)), maxHeight(m => m.unitRef, 'metricLabel', 48) + 8))
  let comparisonH = maxHeight(m => m.comparisonRef, 'metricLabel', width - 32, labelSize)
  let contextH = maxHeight(m => m.contextRef, 'body', width - 32, contextSize)
  const gap = 8
  const neededHeight = () => 24 + labelH + gap + valueH + (comparisonH ? gap + comparisonH : 0) + (contextH ? gap + contextH : 0)
  if (neededHeight() > availableH && labelSize > 17) {
    labelSize = 17
    labelH = Math.max(36, maxHeight(m => m.labelRef, 'metricLabel', width - 24, labelSize) + 8)
    comparisonH = maxHeight(m => m.comparisonRef, 'metricLabel', width - 32, labelSize)
  }
  if (neededHeight() > availableH && contextSize > 16) {
    contextSize = 16
    contextH = maxHeight(m => m.contextRef, 'body', width - 32, contextSize)
  }
  const naturalH = neededHeight()
  // Grow the surface before shrinking any body copy. Extremely long content
  // still reaches the existing draft path, without truncation or a new gate.
  const frameH = snapDown(Math.min(availableH, Math.max(naturalH, rows === 1 ? 348 : 0)), grid)
  if (naturalH > frameH) {
    // Keep valid on-canvas boxes for the editable draft. Strict compilation
    // still detects over-capacity copy, while draft delivery keeps it intact.
    const budget = frameH - 24 - valueH - gap * (1 + Number(comparisonH > 0) + Number(contextH > 0))
    const minimums = [36, comparisonH ? 28 : 0, contextH ? 28 : 0]
    const needs = [labelH, comparisonH, contextH]
    const spare = Math.max(0, budget - minimums.reduce((sum, h) => sum + h, 0))
    const total = needs.reduce((sum, h, i) => sum + Math.max(0, h - minimums[i]!), 0)
    const allocated = needs.map((h, i) => minimums[i]! + snapDown(spare * Math.max(0, h - minimums[i]!) / Math.max(1, total), grid))
    ;[labelH, comparisonH, contextH] = allocated as [number, number, number]
  }
  const height = snapUp(frameH * rows + (rows - 1) * 20, grid)
  const inner = { x: content.x + 20, y: snap(content.y + Math.max(12, (content.h - height) / 2), grid),
    w: content.w - 40, h: height }
  const frames = gridFrames(inner, metrics.length, columns, 20, 24, grid)
  const slots: AcademicMeasuredSlot[] = [{ kind: 'guide', box: inner, shape: 'rect', fillRole: 'surface' }]
  for (const [index, metric] of metrics.entries()) {
    const area = frames[index]!
    const add = (ref: string | undefined, role: TextStyleRole, box: ElementBox,
      align: AcademicTextSlot['align'] = 'center', valign: AcademicTextSlot['valign'] = 'top', fontSizePt?: number) => {
      if (ref) slots.push({ kind: 'text', contentRef: ref, styleRole: role, box: snappedBox(box, grid), align, valign,
        ...(fontSizePt === undefined ? {} : { fontSizePt }) })
    }
    let y = area.y + 12
    add(metric.labelRef, 'metricLabel', { x: area.x + 12, y, w: area.w - 24, h: labelH }, 'center', 'bottom', labelSize)
    y += labelH + gap
    const row = { x: area.x + 12, y, w: area.w - 24, h: valueH }
    if (metric.unitRef) {
      const groupW = Math.min(row.w, 320)
      const unitW = Math.min(72, Math.max(48, snapDown(groupW * 0.23, grid)))
      const valueW = groupW - unitW - 8
      const x = row.x + (row.w - groupW) / 2
      add(metric.valueRef, 'metricValue', { x, y, w: valueW, h: valueH }, 'right', 'middle', valueSize)
      add(metric.unitRef, 'metricLabel', { x: x + valueW + 8, y, w: unitW, h: valueH }, 'left', 'middle', labelSize)
    } else add(metric.valueRef, 'metricValue', row, 'center', 'middle', valueSize)
    y += valueH
    if (comparisonH) {
      y += gap
      add(metric.comparisonRef, 'metricLabel', { x: area.x + 16, y, w: area.w - 32, h: comparisonH }, 'center', 'top', labelSize)
      y += comparisonH
    }
    if (contextH) add(metric.contextRef, 'body', { x: area.x + 16, y: y + gap, w: area.w - 32, h: contextH }, 'center', 'top', contextSize)
  }
  return { pattern: 'metric-small-multiples', slots }
}

function academicMediaExplanationSlots(
  slide: NormalizedSlide,
  block: Extract<NormalizedBlock, { kind: 'image' | 'chart' }>,
  mediaBox: ElementBox,
  explanationBox: ElementBox,
  theme: ThemePack | undefined,
): AcademicMeasuredSlot[] {
  const grid = geometryFor(theme).gridSize
  const gap = snap(8, grid)
  const titleRole = block.titleRef ? rendererTextRole(slide, block.titleRef) : undefined
  const bodyRole = block.bodyRef ? rendererTextRole(slide, block.bodyRef) : undefined
  const slots: AcademicMeasuredSlot[] = [{ kind: 'media', blockId: block.id, box: snappedBox(mediaBox, grid) }]
  let y = explanationBox.y
  if (block.titleRef && titleRole) {
    const h = Math.max(32, snapUp(estimatedTextHeight(resolveContentRef(slide, block.titleRef), titleRole, explanationBox.w, theme) + 4, grid))
    slots.push({ kind: 'text', contentRef: block.titleRef, styleRole: titleRole, box: snappedBox({ x: explanationBox.x, y, w: explanationBox.w, h }, grid), valign: 'middle' })
    y += h + (block.bodyRef ? gap : 0)
  }
  if (block.bodyRef && bodyRole) {
    slots.push({
      kind: 'text', contentRef: block.bodyRef, styleRole: bodyRole,
      box: snappedBox({ x: explanationBox.x, y, w: explanationBox.w, h: Math.max(grid, explanationBox.y + explanationBox.h - y) }, grid),
      valign: 'middle',
    })
  }
  return slots
}

function academicMediaSlots(
  slide: NormalizedSlide,
  block: Extract<NormalizedBlock, { kind: 'image' | 'chart' }>,
  area: ElementBox,
  theme: ThemePack | undefined,
): AcademicMeasuredSlot[] {
  const grid = geometryFor(theme).gridSize
  const gap = snap(8, grid)
  const titleRole = block.titleRef ? rendererTextRole(slide, block.titleRef) : undefined
  const bodyRole = block.bodyRef ? rendererTextRole(slide, block.bodyRef) : undefined
  const titleH = block.titleRef && titleRole
    ? Math.max(32, snapUp(estimatedTextHeight(resolveContentRef(slide, block.titleRef), titleRole, area.w, theme) + 4, grid))
    : 0
  const bodyH = block.bodyRef && bodyRole
    ? Math.max(24, snapUp(estimatedTextHeight(resolveContentRef(slide, block.bodyRef), bodyRole, area.w, theme) + 4, grid))
    : 0
  const mediaY = area.y + titleH + (titleH ? gap : 0)
  const mediaH = snapDown(area.h - titleH - bodyH - (titleH ? gap : 0) - (bodyH ? gap : 0), grid)
  const slots: AcademicMeasuredSlot[] = []
  if (block.titleRef && titleRole) {
    slots.push({ kind: 'text', contentRef: block.titleRef, styleRole: titleRole, box: { x: area.x, y: area.y, w: area.w, h: titleH }, valign: 'middle' })
  }
  slots.push({ kind: 'media', blockId: block.id, box: { x: area.x, y: mediaY, w: area.w, h: mediaH } })
  if (block.bodyRef && bodyRole) {
    slots.push({
      kind: 'text', contentRef: block.bodyRef, styleRole: bodyRole,
      box: { x: area.x, y: mediaY + mediaH + gap, w: area.w, h: bodyH }, valign: 'middle',
    })
  }
  return slots
}

function academicHorizontalTextSlots(
  slide: NormalizedSlide,
  block: AcademicTextBlock,
  area: ElementBox,
  theme: ThemePack | undefined,
): AcademicTextSlot[] {
  const refs = textRefs(block)
  const grid = geometryFor(theme).gridSize
  if (!refs.titleRef || !refs.bodyRef) return academicTextSlots(slide, block, area, theme, { vertical: 'center' })
  const gap = snap(24, grid)
  const titleW = snapDown(Math.min(320, area.w * 0.28), grid)
  return [
    {
      kind: 'text', contentRef: refs.titleRef, styleRole: 'bodyTitle',
      box: { x: area.x, y: area.y, w: titleW, h: area.h }, valign: 'middle',
    },
    {
      kind: 'text', contentRef: refs.bodyRef, styleRole: rendererTextRole(slide, refs.bodyRef),
      box: { x: area.x + titleW + gap, y: area.y, w: area.w - titleW - gap, h: area.h }, valign: 'middle',
    },
  ]
}

function academicResult(pattern: AcademicLayoutPattern, slots: AcademicMeasuredSlot[]): AcademicMeasurement {
  return { pattern, slots }
}

function measureAcademic(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  content: ElementBox,
  theme: ThemePack | undefined,
): AcademicMeasurement {
  const pattern = layout.recipe.academic?.pattern
  if (!pattern) throw new Error(`${slide.id}: academic recipe is missing its typed pattern`)
  const texts = slide.blocks.filter(isSupportingTextBlock)
  const metrics = slide.blocks.filter((block): block is MetricBlock => block.kind === 'metric')
  const media = slide.blocks.filter(isVisualBlock)
  const tables = slide.blocks.filter((block): block is TableBlock => block.kind === 'table')
  const guide = (
    box: ElementBox,
    fillRole: AcademicColorRole = 'surface',
    shape: SpecShape['shape'] = 'rect',
    semantic = false,
    contentContainer = false,
  ): AcademicGuideSlot => ({
    kind: 'guide', box: snappedBox(box, geometryFor(theme).gridSize), fillRole, shape,
    ...(semantic ? { semantic: true, strokeRole: 'rule' as const } : {}),
    ...(contentContainer ? { contentContainer: true } : {}),
  })
  const text = (index: number, box: ElementBox, options?: AcademicTextOptions): AcademicMeasuredSlot[] => {
    const block = texts[index]
    return block ? academicTextSlots(slide, block, box, theme, options) : []
  }
  const textBlock = (block: AcademicTextBlock | undefined, box: ElementBox, options?: AcademicTextOptions): AcademicMeasuredSlot[] =>
    block ? academicTextSlots(slide, block, box, theme, options) : []
  const visual = (index: number, box: ElementBox): AcademicMeasuredSlot[] => {
    const block = media[index]
    return block ? academicMediaSlots(slide, block, box, theme) : []
  }
  const table = (index: number, box: ElementBox): AcademicMeasuredSlot[] => {
    const block = tables[index]
    return block ? [{ kind: 'table', blockId: block.id, box: snappedBox(box, geometryFor(theme).gridSize) }] : []
  }

  switch (pattern) {
    case 'statement-focus':
      return academicResult(pattern, [
        guide({ x: content.x + 16, y: content.y + 72, w: 8, h: content.h - 144 }, 'primary'),
        ...text(0, { x: content.x + 64, y: content.y + 52, w: content.w - 144, h: content.h - 104 }, { vertical: 'center' }),
      ])
    case 'metric-focus':
      return academicResult(pattern, metrics[0] ? academicMetricSlots(metrics[0], insetBox(content, 72, 36), 'focus') : [])
    case 'metric-delta':
      return academicResult(pattern, metrics[0] ? academicMetricSlots(metrics[0], insetBox(content, 48, 28), 'delta') : [])
    case 'quote-callout':
      return academicResult(pattern, [
        guide({ x: content.x + 96, y: content.y + 76, w: 8, h: content.h - 152 }, 'secondary'),
        ...text(0, { x: content.x + 148, y: content.y + 48, w: content.w - 244, h: content.h - 96 }, { vertical: 'center' }),
      ])
    case 'assertion-evidence': {
      const leftW = snapDown(content.w * 0.34, 4)
      return academicResult(pattern, [
        ...text(0, { x: content.x, y: content.y + 44, w: leftW, h: content.h - 88 }, { vertical: 'center' }),
        ...visual(0, { x: content.x + leftW + 36, y: content.y, w: content.w - leftW - 36, h: content.h }),
      ])
    }
    case 'claim-evidence-implication': {
      const claimH = 108
      const lowerY = content.y + claimH + 28
      const lowerH = content.h - claimH - 28
      const evidenceW = snapDown(content.w * 0.66, 4)
      return academicResult(pattern, [
        ...text(0, { x: content.x + 20, y: content.y, w: content.w - 40, h: claimH }, { vertical: 'center' }),
        ...visual(0, { x: content.x, y: lowerY, w: evidenceW, h: lowerH }),
        ...text(1, { x: content.x + evidenceW + 36, y: lowerY + 16, w: content.w - evidenceW - 36, h: lowerH - 32 }, { vertical: 'center' }),
      ])
    }
    case 'result-limitation-asymmetric': {
      const railW = snapDown(content.w * 0.31, 4)
      const railX = content.x + content.w - railW
      return academicResult(pattern, [
        guide({ x: railX, y: content.y + 12, w: railW, h: content.h - 24 }, 'surface'),
        ...(metrics[0] ? academicMetricSlots(metrics[0], { x: content.x + 16, y: content.y + 28, w: content.w - railW - 64, h: content.h - 56 }, 'compact') : []),
        ...text(0, { x: railX + 32, y: content.y + 52, w: railW - 64, h: content.h - 104 }, { vertical: 'center' }),
      ])
    }
    case 'definition-example':
      return academicResult(pattern, [
        guide({ x: content.x + 472, y: content.y + 232, w: content.w - 472, h: content.h - 244 }, 'surface'),
        ...text(0, { x: content.x + 20, y: content.y + 20, w: 672, h: 228 }, { vertical: 'center' }),
        ...text(1, { x: content.x + 520, y: content.y + 276, w: content.w - 568, h: content.h - 308 }, { vertical: 'center' }),
      ])
    case 'chart-hero-annotated': {
      const chartW = snapDown(content.w * 0.73, 4)
      return academicResult(pattern, [
        ...visual(0, { x: content.x, y: content.y, w: chartW, h: content.h }),
        ...text(0, { x: content.x + chartW + 40, y: content.y + 56, w: content.w - chartW - 40, h: content.h - 112 }, { vertical: 'center' }),
      ])
    }
    case 'chart-with-interpretation': {
      const chartH = snapDown(content.h * 0.63, 4)
      const interpretation = { x: content.x + 20, y: content.y + chartH + 24, w: content.w - 40, h: content.h - chartH - 24 }
      const frames = gridFrames(interpretation, texts.length, Math.min(2, Math.max(1, texts.length)), 0, 32, 4)
      return academicResult(pattern, [
        ...visual(0, { x: content.x, y: content.y, w: content.w, h: chartH }),
        ...texts.flatMap((_block, index) => text(index, frames[index]!, { vertical: 'center' })),
      ])
    }
    case 'chart-comparison-with-verdict': {
      const chartH = texts.length ? snapDown(content.h * 0.62, 4) : content.h
      const cells = gridFrames({ x: content.x, y: content.y, w: content.w, h: chartH }, 2, 2, 0, 32, 4)
      return academicResult(pattern, [
        ...visual(0, cells[0]!),
        ...visual(1, cells[1]!),
        ...text(0, { x: content.x + 64, y: content.y + chartH + 28, w: content.w - 128, h: content.h - chartH - 28 }, { align: 'center', vertical: 'center' }),
      ])
    }
    case 'two-visuals-with-verdict': {
      const grid = geometryFor(theme).gridSize
      const hasLabels = media.some((block) => Boolean(block.titleRef || block.bodyRef))
      const gap = snap(16, grid)
      const verdictBandH = snap(112, grid)
      const evidenceH = snapDown(content.h - verdictBandH - gap, grid)
      const verdictBox = { x: content.x, y: content.y + evidenceH + gap, w: content.w, h: verdictBandH }
      if (hasLabels) {
        const cells = gridFrames(
          { x: content.x, y: content.y, w: content.w, h: evidenceH },
          2,
          2,
          0,
          32,
          grid,
        )
        return academicResult(pattern, [
          ...media.flatMap((block, index) => academicMediaSlots(slide, block, cells[index]!, theme)),
          ...(texts[0] ? academicHorizontalTextSlots(slide, texts[0], verdictBox, theme) : []),
        ])
      }
      const rowGap = snap(8, grid)
      const imageH = snapDown((evidenceH - rowGap) / 2, grid)
      return academicResult(pattern, [
        ...(media[0] ? [{ kind: 'media' as const, blockId: media[0].id, box: { x: content.x, y: content.y, w: content.w, h: imageH } }] : []),
        ...(media[1] ? [{ kind: 'media' as const, blockId: media[1].id, box: { x: content.x, y: content.y + imageH + rowGap, w: content.w, h: imageH } }] : []),
        ...(texts[0] ? academicHorizontalTextSlots(slide, texts[0], verdictBox, theme) : []),
      ])
    }
    case 'process-four-to-six': {
      const count = texts.length
      const columns = count <= 4 ? count : 3
      const innerH = count <= 4 ? snapDown(Math.min(240, content.h - 96), 4) : snapDown(content.h - 96, 4)
      const inner = {
        x: content.x + 24,
        y: snap(content.y + (content.h - innerH) / 2, 4),
        w: content.w - 48,
        h: innerH,
      }
      const frames = gridFrames(inner, count, columns, 28, 24, 4)
      return academicResult(pattern, [
        guide({ x: content.x, y: content.y + 48, w: content.w, h: content.h - 96 }, 'surface'),
        ...frames.map((frame) => guide(frame, 'rule', 'roundRect', true, true)),
        ...texts.flatMap((_block, index) => text(index, frames[index]!, { vertical: 'center', marker: index + 1 })),
      ])
    }
    case 'timeline-milestones': {
      const rowGap = 12
      const rowH = snapDown((content.h - rowGap * Math.max(0, texts.length - 1)) / Math.max(1, texts.length), 4)
      const centerX = snap(content.x + content.w / 2, 4)
      const frames = texts.map((_block, index) => ({
        x: index % 2 === 0 ? content.x + 24 : centerX + 52,
        y: content.y + index * (rowH + rowGap),
        w: content.w / 2 - 76,
        h: rowH,
      }))
      return academicResult(pattern, [
        guide({ x: centerX - 2, y: content.y + 12, w: 4, h: content.h - 24 }, 'rule'),
        ...texts.flatMap((_block, index) => text(index, frames[index]!, { vertical: 'center', marker: index + 1 })),
      ])
    }
    case 'study-design-flow': {
      const innerH = snapDown(Math.min(240, content.h - 96), 4)
      const inner = {
        x: content.x + 24,
        y: snap(content.y + (content.h - innerH) / 2, 4),
        w: content.w - 48,
        h: innerH,
      }
      const frames = gridFrames(inner, texts.length, Math.max(1, texts.length), 0, 20, 4)
      return academicResult(pattern, [
        guide({ x: content.x + 8, y: inner.y - 28, w: content.w - 16, h: inner.h + 56 }, 'surface', 'rightArrow'),
        ...frames.map((frame) => guide(frame, 'rule', 'roundRect', true, true)),
        ...texts.flatMap((_block, index) => text(index, frames[index]!, { align: 'center', vertical: 'center', marker: index + 1 })),
      ])
    }
    case 'conceptual-framework': {
      const center = { x: content.x + 400, y: content.y + 156, w: 336, h: 188 }
      const satellites = [
        { x: content.x + 16, y: content.y + 16, w: 336, h: 168 },
        { x: content.x + content.w - 352, y: content.y + 16, w: 336, h: 168 },
        { x: content.x + 16, y: content.y + content.h - 184, w: 336, h: 168 },
        { x: content.x + content.w - 352, y: content.y + content.h - 184, w: 336, h: 168 },
      ]
      const activeSatellites = satellites.slice(0, Math.max(0, texts.length - 1))
      const connectors = activeSatellites.map((satellite, index) => {
        const onLeft = satellite.x < center.x
        const x1 = onLeft ? satellite.x + satellite.w : center.x + center.w
        const x2 = onLeft ? center.x : satellite.x
        const satelliteY = satellite.y + satellite.h / 2
        const centerY = center.y + center.h * (index < 2 ? 0.3 : 0.7)
        return guide({
          x: Math.min(x1, x2),
          y: Math.min(centerY, satelliteY),
          w: Math.max(4, Math.abs(x2 - x1)),
          h: Math.max(4, Math.abs(satelliteY - centerY)),
        }, 'rule', 'line', true)
      })
      return academicResult(pattern, [
        ...connectors,
        guide({ x: center.x - 24, y: center.y - 20, w: center.w + 48, h: center.h + 40 }, 'surface', 'ellipse'),
        ...text(0, center, { align: 'center', vertical: 'center', marker: 1 }),
        ...texts.slice(1).flatMap((_block, offset) => text(offset + 1, satellites[offset]!, { vertical: 'center', marker: offset + 2 })),
      ])
    }
    case 'paired-evidence-explained': {
      const grid = geometryFor(theme).gridSize
      if (layout.recipe.academic?.variant === 'vertical') {
        const rows = gridFrames(content, 2, 1, 20, 0, grid)
        return academicResult(pattern, media.flatMap((block, index) => {
          const row = rows[index]!
          const mediaW = snapDown(row.w * 0.54, grid)
          return academicMediaExplanationSlots(
            slide,
            block,
            { x: row.x, y: row.y, w: mediaW, h: row.h },
            { x: row.x + mediaW + 32, y: row.y + 16, w: row.w - mediaW - 32, h: row.h - 32 },
            theme,
          )
        }))
      }
      const cells = gridFrames(content, 2, 2, 0, 32, grid)
      return academicResult(pattern, media.flatMap((block, index) => {
        const cell = cells[index]!
        const mediaH = snapDown(cell.h * 0.66, grid)
        return academicMediaExplanationSlots(
          slide,
          block,
          { x: cell.x, y: cell.y, w: cell.w, h: mediaH },
          { x: cell.x + 8, y: cell.y + mediaH + 16, w: cell.w - 16, h: cell.h - mediaH - 16 },
          theme,
        )
      }))
    }
    case 'chart-metrics-summary': {
      const grid = geometryFor(theme).gridSize
      const metricBandH = snap(204, grid)
      const bandGap = snap(16, grid)
      const upperH = snapDown(content.h - metricBandH - bandGap, grid)
      const chartW = texts[0] ? snapDown(content.w * 0.73, grid) : content.w
      const metricArea = { x: content.x, y: content.y + upperH + bandGap, w: content.w, h: metricBandH }
      const metricFrames = gridFrames(metricArea, metrics.length, Math.max(1, metrics.length), 0, 20, grid)
      return academicResult(pattern, [
        ...visual(0, { x: content.x, y: content.y, w: chartW, h: upperH }),
        ...textBlock(texts[0], { x: content.x + chartW + 36, y: content.y + 24, w: content.w - chartW - 36, h: upperH - 48 }, { vertical: 'center' }),
        guide(metricArea, 'surface'),
        ...metrics.flatMap((metric, index) => academicMetricSlots(metric, metricFrames[index]!, 'micro')),
      ])
    }
    case 'metric-small-multiples': {
      if (hasEnglishTypography(theme)) return measureEnglishMetricMultiples(slide, metrics, content, theme!)
      const grid = geometryFor(theme).gridSize
      const columns = metrics.length <= 3 ? metrics.length : 2
      const needsTallLabels = metrics.length <= 3 && metrics.some((metric) => metric.labelRef &&
        estimatedTextHeight(resolveContentRef(slide, metric.labelRef), 'metricLabel',
          (content.w - 40 - 24 * Math.max(0, metrics.length - 1)) / Math.max(1, columns) - 24, theme) > 36)
      const innerH = metrics.length <= 3
        ? Math.min(needsTallLabels ? 420 : 348, content.h - 40)
        : content.h - 24
      const inner = {
        x: content.x + 20,
        y: snap(content.y + (content.h - innerH) / 2, grid),
        w: content.w - 40,
        h: snapDown(innerH, grid),
      }
      const frames = gridFrames(inner, metrics.length, Math.max(1, columns), 16, 24, grid)
      return academicResult(pattern, [
        guide(inner, 'surface'),
        ...metrics.flatMap((metric, index) => academicMetricSlots(metric, frames[index]!, needsTallLabels ? 'micro-tall' : 'micro')),
      ])
    }
    case 'findings-synthesis': {
      const statement = texts.find((block) => block.kind === 'text' && block.presentationRole === 'statement')
      const findings = texts.filter((block) => block !== statement)
      const verdictH = 120
      const gap = 20
      const findingsArea = { x: content.x, y: content.y, w: content.w, h: content.h - verdictH - gap }
      const frames = gridFrames(findingsArea, findings.length, Math.max(1, findings.length), 0, 28, geometryFor(theme).gridSize)
      const verdict = { x: content.x + 36, y: content.y + content.h - verdictH, w: content.w - 72, h: verdictH }
      return academicResult(pattern, [
        guide(findingsArea, 'surface'),
        ...findings.flatMap((block, index) => textBlock(block, insetBox(frames[index]!, 20, 16), { vertical: 'center', marker: index + 1 })),
        ...textBlock(statement, verdict, { align: 'center', vertical: 'center' }),
      ])
    }
    case 'visual-center-annotations': {
      const center = { x: content.x + 372, y: content.y + 80, w: 392, h: content.h - 160 }
      const annotations = [
        { x: content.x + 4, y: content.y + 8, w: 356, h: 184 },
        { x: content.x + content.w - 360, y: content.y + 8, w: 356, h: 184 },
        { x: content.x + 4, y: content.y + content.h - 192, w: 356, h: 184 },
        { x: content.x + content.w - 360, y: content.y + content.h - 192, w: 356, h: 184 },
      ]
      return academicResult(pattern, [
        ...visual(0, center),
        ...texts.flatMap((block, index) => textBlock(block, annotations[index]!, { vertical: 'center', marker: index + 1 })),
      ])
    }
    case 'table-full':
      return academicResult(pattern, table(0, content))
    case 'table-with-takeaway':
      return academicResult(pattern, table(0, {
        x: content.x + 8,
        y: content.y,
        w: content.w - 16,
        h: content.h,
      }))
    case 'ablation-table-delta':
      return academicResult(pattern, [
        guide({ x: content.x, y: content.y + 12, w: 8, h: content.h - 24 }, 'secondary'),
        ...table(0, {
          x: content.x + 32,
          y: content.y,
          w: content.w - 32,
          h: content.h,
        }),
      ])
  }
}

function measureSpecial(slide: NormalizedSlide, layout: LayoutDefinition, theme?: ThemePack): LayoutMeasurement {
  const visual = slide.blocks.filter(isVisualBlock)[0]
  const special = layout.recipe.special?.pattern
  if (special === 'formal-defense-cover') {
    const reference = FORMAL_DEFENSE_REFERENCE_GEOMETRY.cover
    const titleValue = slide.titleRef ? resolveContentRef(slide, slide.titleRef) : undefined
    const baseTitleFontSizePt = resolveTextStyle('deckTitle', theme?.style ?? DEFAULT_ACADEMIC_STYLE).fontSizePt
    const titleBottom = reference.title.y + reference.title.h
    const maxTitleHeight = titleBottom - (reference.logoLockup.y + reference.logoLockup.h + 16)
    let titleFontSizePt = baseTitleFontSizePt
    let requiredTitleHeight = estimatedTextHeight(titleValue, 'deckTitle', reference.title.w, theme, titleFontSizePt, 0.92)
    while (requiredTitleHeight > maxTitleHeight && titleFontSizePt > 34) {
      titleFontSizePt -= 2
      requiredTitleHeight = estimatedTextHeight(titleValue, 'deckTitle', reference.title.w, theme, titleFontSizePt, 0.92)
    }
    const titleHeight = Math.max(reference.title.h, Math.min(maxTitleHeight, snapUp(requiredTitleHeight, 4)))
    const subtitleValue = slide.subtitleRef ? resolveContentRef(slide, slide.subtitleRef) : undefined
    const maxSubtitleHeight = reference.presenterIcon.y - reference.subtitle.y - 20
    const subtitleHeight = Math.max(
      reference.subtitle.h,
      Math.min(maxSubtitleHeight, snapUp(estimatedTextHeight(subtitleValue, 'deckSubtitle', reference.subtitle.w, theme), 4)),
    )
    const visuals = slide.blocks.filter(isVisualBlock)
    const logoVisual = visuals.find((block) => (
      block.id === `${slide.id}.cover-logo` || block.id === `${slide.id}.cover-logo-lockup`
    ))
    const usesLogoLockup = logoVisual?.id === `${slide.id}.cover-logo-lockup`
    const mediaFrames: MeasuredMediaFrame[] = []
    if (logoVisual) {
      mediaFrames.push({
        blockId: logoVisual.id,
        box: { ...(usesLogoLockup ? reference.logoLockup : reference.logoEmblem) },
      })
    }
    const coverIconFrames = [
      { id: `${slide.id}.cover-presenter-icon`, box: reference.presenterIcon },
      { id: `${slide.id}.cover-supervisor-icon`, box: reference.supervisorIcon },
      { id: `${slide.id}.cover-defense-date-icon`, box: reference.defenseDateIcon },
    ]
    for (const icon of coverIconFrames) {
      if (visuals.some((block) => block.id === icon.id)) {
        mediaFrames.push({ blockId: icon.id, box: { ...icon.box } })
      }
    }
    return {
      specialTitleBox: { ...reference.title, y: titleBottom - titleHeight, h: titleHeight },
      specialTitleFontSizePt: titleFontSizePt,
      subtitleBox: { ...reference.subtitle, h: subtitleHeight },
      auxiliaryTextBoxes: {
        logoEmblem: { ...reference.logoEmblem },
        institution: { ...reference.institution },
        presenter: { ...reference.presenter },
        supervisor: { ...reference.supervisor },
        defenseDate: { ...reference.defenseDate },
      },
      textFrames: [],
      mediaFrames,
    }
  }
  if (special === 'institutional-band-cover') {
    const reference = INSTITUTIONAL_REPORT_GEOMETRY.cover
    const visuals = slide.blocks.filter(isVisualBlock)
    const logoVisual = visuals.find((block) => (
      block.id === `${slide.id}.cover-logo` || block.id === `${slide.id}.cover-logo-lockup`
    ))
    const usesLogoLockup = logoVisual?.id === `${slide.id}.cover-logo-lockup`
    const mediaFrames: MeasuredMediaFrame[] = []
    if (logoVisual) {
      mediaFrames.push({
        blockId: logoVisual.id,
        box: { ...(usesLogoLockup ? reference.logoLockup : reference.logoEmblem) },
      })
    }
    return {
      specialTitleBox: { ...reference.title },
      subtitleBox: { ...reference.subtitle },
      auxiliaryTextBoxes: {
        logoEmblem: { ...reference.logoEmblem },
        institution: { ...reference.institution },
        presenter: { ...reference.presenter },
        supervisor: { ...reference.supervisor },
        defenseDate: { ...reference.defenseDate },
      },
      textFrames: [],
      mediaFrames,
    }
  }
  if (special === 'numbered-rail-section') {
    const agenda = slide.blocks.filter(isSupportingTextBlock)
    const reference = FORMAL_DEFENSE_REFERENCE_GEOMETRY.section
    const compactAgenda = agenda.length > 4
    const titleValue = slide.titleRef ? resolveContentRef(slide, slide.titleRef) : undefined
    const baseTitleFontSizePt = resolveTextStyle('sectionTitle', theme?.style ?? DEFAULT_ACADEMIC_STYLE).fontSizePt
    // One fixed title size across the deck prevents a short last chapter from
    // looking larger than its siblings. Long names may use two lines at the
    // same size, expanding upward while preserving the source divider anchor.
    const titleFontSizePt = Math.min(baseTitleFontSizePt, 42)
    const requiredTitleHeight = snapUp(
      estimatedTextHeight(titleValue, 'sectionTitle', reference.title.w, theme, titleFontSizePt, 1 / 1.02),
      4,
    )
    const titleHeight = Math.max(reference.title.h, requiredTitleHeight)
    if (titleHeight > 160) throw new Error(`${slide.id}: formal section title needs more than two lines`)
    const agendaY = slide.subtitleRef ? reference.agendaYWithSubtitle : reference.agendaY
    const agendaTexts = agenda.map((block) => {
      const ref = block.kind === 'reference' ? block.bodyRef : block.titleRef || block.bodyRef
      return ref ? resolveContentRef(slide, ref) : undefined
    })
    const baseAgendaFontSizePt = compactAgenda ? 16 : 20
    const baseAgendaHeight = compactAgenda ? 34 : reference.agendaHeight
    const baseAgendaStep = compactAgenda ? 42 : reference.agendaStep
    let agendaFontSizePt = baseAgendaFontSizePt
    let agendaHeight = baseAgendaHeight
    let agendaStep = baseAgendaStep
    for (; agendaFontSizePt >= 14; agendaFontSizePt -= 2) {
      const needed = Math.max(0, ...agendaTexts.map((value) =>
        estimatedTextHeight(value, 'body', reference.agendaW, theme, agendaFontSizePt)))
      agendaHeight = Math.max(baseAgendaHeight, snapUp(needed, 4))
      agendaStep = Math.max(baseAgendaStep, agendaHeight + (compactAgenda ? 8 : 11))
      if (agendaY + Math.max(0, agenda.length - 1) * agendaStep + agendaHeight <= FORMAL_DEFENSE_REFERENCE_GEOMETRY.bottomStrip.y - 20) break
    }
    if (agendaFontSizePt < 14) throw new Error(`${slide.id}: formal section agenda cannot fit without clipping`)
    return {
      specialTitleBox: { ...reference.title, y: reference.title.y + reference.title.h - titleHeight, h: titleHeight },
      specialTitleFontSizePt: titleFontSizePt,
      specialTitleAllowMultiLine: titleHeight > reference.title.h,
      specialAgendaFontSizePt: agendaFontSizePt,
      ...(slide.subtitleRef ? { subtitleBox: { ...reference.optionalSubtitle } } : {}),
      specialRuleBox: { ...reference.rule },
      specialIndexBox: { ...reference.index },
      auxiliaryTextBoxes: {
        sectionLabel: { ...reference.label },
      },
      textFrames: agenda.map((_, index) => ({
        x: reference.agendaX,
        y: agendaY + index * agendaStep,
        w: reference.agendaW,
        h: agendaHeight,
      })),
      mediaFrames: [],
    }
  }
  if (special === 'sidebar-agenda-section') {
    const reference = INSTITUTIONAL_REPORT_GEOMETRY.navigator
    const count = Math.max(1, slide.navigationItemRefs?.length ?? 1)
    let rows = institutionalNavigatorRows(count)
    if (hasEnglishTypography(theme)) for (const row of rows) row.text = { ...row.text, y: row.index.y - 2, w: 488, h: 68 }
    if (hasEnglishTypography(theme) && theme?.manifest.capabilities?.includes('combined-title-band') && count !== 5) {
      const forum = FORUM_ENGLISH_NAVIGATOR
      const step = count === 1 ? 0 : Math.min(98, (forum.rowRegion.h - forum.rowHeight) / (count - 1))
      const startY = forum.rowRegion.y + (forum.rowRegion.h - forum.rowHeight - step * (count - 1)) / 2
      rows = Array.from({ length: count }, (_, index) => {
        const y = Math.round(startY + index * step)
        return {
          index: { x: forum.indexX, y, w: forum.indexWidth, h: forum.rowHeight },
          text: { x: forum.textX, y, w: forum.textWidth, h: forum.rowHeight },
        }
      })
    }
    const activeIndex = Math.max(0, Math.min(count - 1, slide.navigationActiveIndex ?? 0))
    const active = rows[activeIndex]!
    return {
      specialTitleBox: slide.subtitleRef && !hasEnglishTypography(theme)
        ? { x: active.text.x, y: active.text.y + 2, w: active.text.w, h: 37 }
        : { ...active.text },
      ...(slide.subtitleRef
        ? { subtitleBox: { x: active.text.x, y: active.text.y + 39, w: active.text.w, h: 22 } }
        : {}),
      specialIndexBox: { ...active.index },
      auxiliaryTextBoxes: {
        navigatorHeading: { ...reference.heading },
        navigatorLabel: { ...reference.englishLabel },
      },
      textFrames: rows.map((row) => ({ ...row.text })),
      navigationIndexBoxes: rows.map((row) => ({ ...row.index })),
      mediaFrames: [],
    }
  }
  if (special === 'formal-defense-end') {
    return {
      specialTitleBox: { x: 156, y: 232, w: 968, h: 120 },
      subtitleBox: { x: 228, y: 388, w: 824, h: 72 },
      textFrames: [],
      mediaFrames: [],
    }
  }
  if (special === 'institutional-band-end') {
    return {
      specialTitleBox: { ...INSTITUTIONAL_REPORT_GEOMETRY.end.title },
      subtitleBox: { ...INSTITUTIONAL_REPORT_GEOMETRY.end.subtitle },
      textFrames: [],
      mediaFrames: [],
    }
  }
  if (layout.recipe.kind === 'cover') {
    return {
      specialTitleBox: { x: 80, y: 176, w: visual ? 668 : 1032, h: 152 },
      subtitleBox: { x: 84, y: 364, w: visual ? 648 : 1000, h: 96 },
      textFrames: [],
      mediaFrames: visual ? [{ blockId: visual.id, box: { x: 812, y: 88, w: 388, h: 520 } }] : [],
    }
  }
  if (layout.recipe.kind === 'section') {
    return {
      specialTitleBox: { x: 92, y: 228, w: visual ? 780 : 948, h: 132 },
      subtitleBox: { x: 96, y: 384, w: visual ? 740 : 1120, h: 144 },
      textFrames: [],
      mediaFrames: visual ? [{ blockId: visual.id, box: { x: 932, y: 192, w: 248, h: 344 } }] : [],
    }
  }
  return {
    specialTitleBox: { x: 168, y: 260, w: 944, h: 120 },
    subtitleBox: { x: 228, y: 420, w: 824, h: 64 },
    textFrames: [],
    mediaFrames: [],
  }
}

function measureNumberedContents(slide: NormalizedSlide, layout: LayoutDefinition): LayoutMeasurement {
  const blocks = slide.blocks.filter(isSupportingTextBlock)
  const reference = FORMAL_DEFENSE_REFERENCE_GEOMETRY.contents
  const count = Math.max(1, blocks.length)
  const step = count <= 6 ? reference.rowStep : count === 7 ? 96 : 84
  const rowHeight = count <= 6 ? reference.rowHeight : step
  const groupHeight = rowHeight + step * (count - 1)
  const startY = Math.round(reference.rowCenterY - groupHeight / 2)
  const rows = blocks.map((_, index) => ({
    x: reference.indexX,
    y: startY + step * index,
    w: reference.indexW,
    h: rowHeight,
  }))
  const contentBox = {
    x: reference.indexX - 7,
    y: startY,
    w: 621,
    h: Math.max(groupHeight, 94 + step * (count - 1)),
  }
  return {
    titleBox: { ...reference.title },
    subtitleBox: { ...reference.subtitle },
    contentBox,
    textFrames: rows.map((row) => ({ x: reference.textX, y: row.y, w: reference.textW, h: row.h })),
    navigationIndexBoxes: rows,
    mediaFrames: [],
  }
}

function measureSidebarAgendaContents(slide: NormalizedSlide): LayoutMeasurement {
  const blocks = slide.blocks.filter(isSupportingTextBlock)
  const reference = INSTITUTIONAL_REPORT_GEOMETRY.navigator
  const rows = institutionalNavigatorRows(blocks.length)
  return {
    titleBox: { ...reference.heading },
    subtitleBox: { ...reference.englishLabel },
    contentBox: { ...reference.rowRegion },
    textFrames: rows.map((row) => ({ ...row.text })),
    navigationIndexBoxes: rows.map((row) => ({ ...row.index })),
    mediaFrames: [],
  }
}

/**
 * Single geometry authority used by both candidate preflight and compilation.
 * The function is pure: it never mutates the normalized SlidePlan or theme.
 */
export function measureLayout(
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  theme?: ThemePack,
): LayoutMeasurement {
  slide = peerTypographySlide(slide, layout)
  if (layout.recipe.kind === 'cover' || layout.recipe.kind === 'section' || layout.recipe.kind === 'end') {
    return measureSpecial(slide, layout, theme)
  }
  if (layout.recipe.special?.pattern === 'numbered-rail-contents') {
    return measureNumberedContents(slide, layout)
  }
  if (layout.recipe.special?.pattern === 'sidebar-agenda-contents') {
    return measureSidebarAgendaContents(slide)
  }
  const titleBox = slide.titleRef ? measureTitleBox(layout, theme) : undefined
  const titleFit = titleBox ? measureSlideTitleFit(slide, layout, theme) : undefined
  const contentBox = measureContentArea(layout, theme, Boolean(slide.titleRef))
  const base: LayoutMeasurement = {
    ...(titleBox ? { titleBox } : {}),
    ...(titleFit ? { titleFontSizePt: titleFit.fontSizePt } : {}),
    contentBox,
    textFrames: [],
    mediaFrames: [],
  }
  if (layout.recipe.kind === 'contents' || layout.recipe.kind === 'references') {
    return { ...base, textFrames: measureContentsOrReferences(slide, layout, contentBox, theme) }
  }
  if (layout.recipe.kind === 'text-grid' || layout.recipe.kind === 'text-list') {
    return { ...base, ...measureTextRecipe(slide, layout, contentBox, theme) }
  }
  if (layout.recipe.kind === 'media-full') return { ...base, ...measureMediaFull(slide, layout, contentBox, theme) }
  if (layout.recipe.kind === 'media-side') return { ...base, ...measureMediaSide(slide, layout, contentBox, theme) }
  if (layout.recipe.kind === 'media-grid') return { ...base, mediaFrames: measureMediaGrid(slide, layout, contentBox, theme) }
  if (layout.recipe.kind === 'supporting-illustration') {
    return { ...base, ...measureSupportingIllustration(slide, layout, contentBox, theme) }
  }
  if (layout.recipe.kind === 'academic') {
    const academic = measureAcademic(slide, layout, contentBox, theme)
    return {
      ...base,
      academic,
      textFrames: academic.slots.filter((slot): slot is AcademicTextSlot => slot.kind === 'text').map((slot) => slot.box),
      mediaFrames: academic.slots
        .filter((slot): slot is AcademicMediaSlot => slot.kind === 'media')
        .map((slot) => ({ blockId: slot.blockId, box: slot.box })),
    }
  }
  return base
}
