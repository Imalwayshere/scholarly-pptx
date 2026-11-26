import {
  CANVAS_HEIGHT,
  CANVAS_WIDTH,
  type DeckStyle,
  type ElementBox,
  type PageElement,
  type PageSpecV2,
  type SpecText,
  type TextStyleRole,
} from '../contracts.ts'
import { DEFAULT_ACADEMIC_STYLE, resolveTextStyle } from '../style.ts'
import { peerFontSizeDifferences, type PeerTypographyGroup } from './peer-typography.ts'

export type AutomatedQualityStatusV3 = 'pass' | 'warning' | 'fail'
export type VisualQualityStatusV3 = 'notReviewed' | 'needsVisualReview' | 'pass' | 'fail'
export type ManualVisualReviewV3 = 'pass' | 'fail'

export interface FontSizeMetricV3 {
  count: number
  minimumPt: number
  maximumPt: number
}

export interface PageQualityMetricsV3 {
  contentRegion: ElementBox
  foregroundBounds?: ElementBox
  foregroundElementCount: number
  /** Bounding-box height divided by the recipe content-region height. */
  foregroundHeightRatio?: number
  /** Bounding-box area divided by the recipe content-region area. */
  foregroundFootprintRatio?: number
  /** Exact union area of foreground element rectangles divided by region area. */
  foregroundAreaRatio?: number
  topWhitespacePx?: number
  bottomWhitespacePx?: number
  topWhitespaceRatio?: number
  bottomWhitespaceRatio?: number
  whitespaceAsymmetryRatio?: number
  /** Absolute distance between foreground and region vertical centers, divided by region height. */
  verticalCenterOffsetRatio?: number
  minimumFontSizePt?: number
  minimumCoreFontSizePt?: number
  fontSizesByRole: Partial<Record<TextStyleRole, FontSizeMetricV3>>
  invalidGeometryCount: number
  outOfCanvasCount: number
}

export type PageQualityIssueCodeV3 =
  | 'empty-foreground'
  | 'low-foreground-height'
  | 'low-foreground-footprint'
  | 'low-foreground-area'
  | 'vertical-imbalance'
  | 'whitespace-asymmetry'
  | 'font-below-minimum'
  | 'font-hierarchy-violation'
  | 'peer-font-size-mismatch'
  | 'invalid-geometry'
  | 'out-of-canvas'

export interface PageQualityIssueV3 {
  code: PageQualityIssueCodeV3
  severity: 'warning' | 'error'
  message: string
  elementIndex?: number
  styleRole?: TextStyleRole
  actual?: number
  threshold?: number
}

export interface QualityThresholdsV3 {
  requireForeground: boolean
  minForegroundHeightRatio: number | null
  minForegroundFootprintRatio: number | null
  minForegroundAreaRatio: number | null
  maxVerticalCenterOffsetRatio: number | null
  maxWhitespaceAsymmetryRatio: number | null
  minimumFontSizeByRole: Record<TextStyleRole, number | null>
}

export interface QualityThresholdOverridesV3 {
  requireForeground?: boolean
  /** Use null to disable a recipe check. */
  minForegroundHeightRatio?: number | null
  minForegroundFootprintRatio?: number | null
  minForegroundAreaRatio?: number | null
  maxVerticalCenterOffsetRatio?: number | null
  maxWhitespaceAsymmetryRatio?: number | null
  minimumFontSizeByRole?: Partial<Record<TextStyleRole, number | null>>
}

export interface ForegroundMeasurementContextV3 {
  page: PageSpecV2
  elementIndex: number
  contentRegion: ElementBox
}

/**
 * A quality recipe is intentionally independent from the pending layout
 * recipe type. The future registry can construct this adapter per layout.
 */
export interface LayoutQualityRecipeV3 {
  peerTypographyGroups?: readonly PeerTypographyGroup[]
  id?: string
  contentRegion?: ElementBox
  thresholds?: QualityThresholdOverridesV3
  ignoredStyleRoles?: readonly TextStyleRole[]
  includeElement?: (element: PageElement, context: ForegroundMeasurementContextV3) => boolean
  /**
   * Override an element's visual/ink bounds. Return null/undefined to exclude
   * it. This supports a future renderer-backed text measurement pass.
   */
  measureElement?: (
    element: PageElement,
    context: ForegroundMeasurementContextV3,
  ) => ElementBox | null | undefined
  forceVisualReview?: boolean
}

export interface PageQualityInputV3 {
  page: PageSpecV2
  layoutId: string
  silhouette: string
  recipe?: LayoutQualityRecipeV3
  deckStyle?: DeckStyle
  resolveFontSizePt?: (element: SpecText) => number | undefined
  manualVisualReview?: ManualVisualReviewV3
}

export interface PageQualityReportV3 {
  slideId: string
  layoutId: string
  silhouette: string
  recipeId?: string
  automatedStatus: AutomatedQualityStatusV3
  visualStatus: VisualQualityStatusV3
  metrics: PageQualityMetricsV3
  issues: PageQualityIssueV3[]
  thresholds: QualityThresholdsV3
}

export type DeckDiversityExceptionV3 = 'hard-lock' | 'single-candidate'

export interface DeckQualityPageInputV3 extends PageQualityInputV3 {
  /** Used only to classify over-limit runs; it never suppresses page-level QA. */
  diversityException?: DeckDiversityExceptionV3
}

export interface DeckQualityOptionsV3 {
  maxSameLayoutRun?: number
  maxSameSilhouetteRun?: number
}

export interface DeckDiversityRunV3 {
  kind: 'layout-run' | 'silhouette-run'
  key: string
  startPageIndex: number
  endPageIndex: number
  length: number
  limit: number
  status: 'pass' | 'allowed-exception' | 'violation'
  overflowSlideIds: string[]
}

export interface DeckQualityIssueV3 {
  code: 'empty-deck' | 'repeated-layout' | 'repeated-silhouette'
  severity: 'warning' | 'error'
  message: string
  run?: DeckDiversityRunV3
}

export interface DeckQualityReportV3 {
  automatedStatus: AutomatedQualityStatusV3
  visualStatus: VisualQualityStatusV3
  pages: PageQualityReportV3[]
  diversityRuns: DeckDiversityRunV3[]
  issues: DeckQualityIssueV3[]
  thresholds: { maxSameLayoutRun: number; maxSameSilhouetteRun: number }
}

export const DEFAULT_MINIMUM_FONT_SIZE_BY_ROLE_V3: Record<TextStyleRole, number | null> = {
  deckTitle: 50,
  deckSubtitle: 24,
  slideTitle: 35,
  sectionTitle: 35,
  sectionSubtitle: 24,
  bodyTitle: 24,
  body: 16,
  caption: 10,
  reference: 12,
  footer: 8,
  emphasis: 24,
  claim: 24,
  metricValue: 48,
  metricLabel: 16,
  navigationIndex: 24,
  sectionIndex: 64,
  callout: 24,
  quote: 18,
  limitation: 16,
}

export const DEFAULT_QUALITY_THRESHOLDS_V3: QualityThresholdsV3 = {
  requireForeground: true,
  minForegroundHeightRatio: 0.28,
  minForegroundFootprintRatio: 0.16,
  minForegroundAreaRatio: 0.08,
  maxVerticalCenterOffsetRatio: 0.08,
  maxWhitespaceAsymmetryRatio: 0.12,
  minimumFontSizeByRole: DEFAULT_MINIMUM_FONT_SIZE_BY_ROLE_V3,
}

const CORE_TEXT_ROLES = new Set<TextStyleRole>([
  'deckTitle',
  'deckSubtitle',
  'slideTitle',
  'sectionTitle',
  'sectionSubtitle',
  'bodyTitle',
  'body',
  'emphasis',
  'claim',
  'metricValue',
  'metricLabel',
  'callout',
  'quote',
  'limitation',
])

/**
 * These semantic display roles are still body content on ordinary slides.
 * They may be visually prominent, but must never compete with the page title.
 */
const TITLE_SUBORDINATE_ROLES = new Set<TextStyleRole>([
  'bodyTitle',
  'emphasis',
  'claim',
  'callout',
  'quote',
])

/**
 * metricValue is the only body role allowed to exceed the page title, and
 * only when the selected layout is explicitly designed around metrics.
 */
const DEDICATED_METRIC_LAYOUTS = new Set([
  'metric-focus',
  'metric-delta',
  'result-limitation-asymmetric',
  'chart-metrics-summary',
  'metric-small-multiples',
  'metric-small-multiples-title-two-line',
])

interface ResolvedFontElementV3 {
  elementIndex: number
  styleRole: TextStyleRole
  fontSizePt: number
}

function requiresTitleSubordination(styleRole: TextStyleRole, layoutId: string): boolean {
  if (TITLE_SUBORDINATE_ROLES.has(styleRole)) return true
  return styleRole === 'metricValue' && !DEDICATED_METRIC_LAYOUTS.has(layoutId)
}

function rounded(value: number, digits = 4): number {
  return Number(value.toFixed(digits))
}

function isFiniteBox(box: ElementBox): boolean {
  return Number.isFinite(box.x)
    && Number.isFinite(box.y)
    && Number.isFinite(box.w)
    && Number.isFinite(box.h)
    && box.w >= 0
    && box.h >= 0
}

function positiveBox(box: ElementBox): boolean {
  return isFiniteBox(box) && box.w > 0 && box.h > 0
}

function intersect(left: ElementBox, right: ElementBox): ElementBox | undefined {
  const x = Math.max(left.x, right.x)
  const y = Math.max(left.y, right.y)
  const rightEdge = Math.min(left.x + left.w, right.x + right.w)
  const bottomEdge = Math.min(left.y + left.h, right.y + right.h)
  if (rightEdge <= x || bottomEdge <= y) return undefined
  return { x, y, w: rightEdge - x, h: bottomEdge - y }
}

function boundsFor(boxes: readonly ElementBox[]): ElementBox | undefined {
  if (boxes.length === 0) return undefined
  const minX = Math.min(...boxes.map((box) => box.x))
  const minY = Math.min(...boxes.map((box) => box.y))
  const maxX = Math.max(...boxes.map((box) => box.x + box.w))
  const maxY = Math.max(...boxes.map((box) => box.y + box.h))
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
}

/** Exact area of the union of axis-aligned rectangles. */
function unionArea(boxes: readonly ElementBox[]): number {
  if (boxes.length === 0) return 0
  const xCoordinates = [...new Set(boxes.flatMap((box) => [box.x, box.x + box.w]))].sort((a, b) => a - b)
  let area = 0
  for (let index = 0; index < xCoordinates.length - 1; index += 1) {
    const left = xCoordinates[index]!
    const right = xCoordinates[index + 1]!
    const width = right - left
    if (width <= 0) continue
    const intervals = boxes
      .filter((box) => box.x < right && box.x + box.w > left)
      .map((box) => [box.y, box.y + box.h] as const)
      .sort((a, b) => a[0] - b[0] || a[1] - b[1])
    let yLength = 0
    let start: number | undefined
    let end: number | undefined
    for (const [intervalStart, intervalEnd] of intervals) {
      if (start === undefined || end === undefined) {
        start = intervalStart
        end = intervalEnd
      } else if (intervalStart > end) {
        yLength += end - start
        start = intervalStart
        end = intervalEnd
      } else {
        end = Math.max(end, intervalEnd)
      }
    }
    if (start !== undefined && end !== undefined) yLength += end - start
    area += width * yLength
  }
  return area
}

function outOfCanvas(box: ElementBox): boolean {
  return box.x < 0 || box.y < 0 || box.x + box.w > CANVAS_WIDTH || box.y + box.h > CANVAS_HEIGHT
}

function resolveThresholds(recipe?: LayoutQualityRecipeV3): QualityThresholdsV3 {
  const overrides = recipe?.thresholds
  const minimumFontSizeByRole = {
    ...DEFAULT_MINIMUM_FONT_SIZE_BY_ROLE_V3,
    ...overrides?.minimumFontSizeByRole,
  }
  return {
    requireForeground: overrides?.requireForeground ?? DEFAULT_QUALITY_THRESHOLDS_V3.requireForeground,
    minForegroundHeightRatio: overrides?.minForegroundHeightRatio === undefined
      ? DEFAULT_QUALITY_THRESHOLDS_V3.minForegroundHeightRatio
      : overrides.minForegroundHeightRatio,
    minForegroundFootprintRatio: overrides?.minForegroundFootprintRatio === undefined
      ? DEFAULT_QUALITY_THRESHOLDS_V3.minForegroundFootprintRatio
      : overrides.minForegroundFootprintRatio,
    minForegroundAreaRatio: overrides?.minForegroundAreaRatio === undefined
      ? DEFAULT_QUALITY_THRESHOLDS_V3.minForegroundAreaRatio
      : overrides.minForegroundAreaRatio,
    maxVerticalCenterOffsetRatio: overrides?.maxVerticalCenterOffsetRatio === undefined
      ? DEFAULT_QUALITY_THRESHOLDS_V3.maxVerticalCenterOffsetRatio
      : overrides.maxVerticalCenterOffsetRatio,
    maxWhitespaceAsymmetryRatio: overrides?.maxWhitespaceAsymmetryRatio === undefined
      ? DEFAULT_QUALITY_THRESHOLDS_V3.maxWhitespaceAsymmetryRatio
      : overrides.maxWhitespaceAsymmetryRatio,
    minimumFontSizeByRole,
  }
}

function fontSizeFor(element: SpecText, input: PageQualityInputV3): number {
  const injected = input.resolveFontSizePt?.(element)
  if (injected !== undefined) return injected
  const style = input.deckStyle ?? DEFAULT_ACADEMIC_STYLE
  return resolveTextStyle(element.styleRole, style, {
    ...(element.fontSizePt === undefined ? {} : { fontSizePt: element.fontSizePt }),
    ...(element.bold === undefined ? {} : { bold: element.bold }),
    ...(element.color === undefined ? {} : { color: element.color }),
  }).fontSizePt
}

function defaultIncludeElement(element: PageElement, ignoredRoles: ReadonlySet<TextStyleRole>): boolean {
  if ((element.type === 'shape' || element.type === 'image' || element.type === 'template-object') && element.decorative) return false
  if (element.type === 'text' && ignoredRoles.has(element.styleRole)) return false
  return true
}

function statusForIssues(issues: readonly PageQualityIssueV3[]): AutomatedQualityStatusV3 {
  if (issues.some((issue) => issue.severity === 'error')) return 'fail'
  if (issues.length > 0) return 'warning'
  return 'pass'
}

function visualStatusForPage(
  input: PageQualityInputV3,
  issues: readonly PageQualityIssueV3[],
): VisualQualityStatusV3 {
  if (input.manualVisualReview) return input.manualVisualReview
  if (input.recipe?.forceVisualReview || issues.some((issue) => issue.severity === 'warning')) {
    return 'needsVisualReview'
  }
  return 'notReviewed'
}

function warning(
  issues: PageQualityIssueV3[],
  code: PageQualityIssueCodeV3,
  message: string,
  actual?: number,
  threshold?: number,
): void {
  issues.push({ code, severity: 'warning', message, ...(actual === undefined ? {} : { actual }), ...(threshold === undefined ? {} : { threshold }) })
}

export function assessPageQualityV3(input: PageQualityInputV3): PageQualityReportV3 {
  const thresholds = resolveThresholds(input.recipe)
  const contentRegion = input.recipe?.contentRegion ?? { x: 0, y: 0, w: CANVAS_WIDTH, h: CANVAS_HEIGHT }
  if (!positiveBox(contentRegion)) throw new Error(`${input.page.slideId}: quality contentRegion must have finite positive dimensions`)
  const ignoredRoles = new Set<TextStyleRole>(input.recipe?.ignoredStyleRoles ?? ['footer'])
  const issues: PageQualityIssueV3[] = []
  const foregroundBoxes: ElementBox[] = []
  const fontSizesByRole: Partial<Record<TextStyleRole, FontSizeMetricV3>> = {}
  const allFontSizes: number[] = []
  const coreFontSizes: number[] = []
  const resolvedFontElements: ResolvedFontElementV3[] = []
  let invalidGeometryCount = 0
  let outOfCanvasCount = 0

  input.page.elements.forEach((element, elementIndex) => {
    const rawBox: ElementBox = { x: element.x, y: element.y, w: element.w, h: element.h }
    if (!positiveBox(rawBox)) {
      invalidGeometryCount += 1
      issues.push({
        code: 'invalid-geometry',
        severity: 'error',
        message: `element ${elementIndex} has invalid or zero-area geometry`,
        elementIndex,
      })
      return
    }
    if (outOfCanvas(rawBox)) {
      outOfCanvasCount += 1
      issues.push({
        code: 'out-of-canvas',
        severity: 'error',
        message: `element ${elementIndex} extends outside the ${CANVAS_WIDTH}x${CANVAS_HEIGHT} canvas`,
        elementIndex,
      })
    }

    if (element.type === 'text') {
      const fontSizePt = fontSizeFor(element, input)
      if (!Number.isFinite(fontSizePt) || fontSizePt <= 0) {
        issues.push({
          code: 'font-below-minimum',
          severity: 'error',
          message: `element ${elementIndex} has an invalid resolved font size`,
          elementIndex,
          styleRole: element.styleRole,
        })
      } else {
        allFontSizes.push(fontSizePt)
        if (CORE_TEXT_ROLES.has(element.styleRole)) coreFontSizes.push(fontSizePt)
        resolvedFontElements.push({ elementIndex, styleRole: element.styleRole, fontSizePt })
        const previous = fontSizesByRole[element.styleRole]
        fontSizesByRole[element.styleRole] = previous
          ? {
              count: previous.count + 1,
              minimumPt: Math.min(previous.minimumPt, fontSizePt),
              maximumPt: Math.max(previous.maximumPt, fontSizePt),
            }
          : { count: 1, minimumPt: fontSizePt, maximumPt: fontSizePt }
        const minimum = thresholds.minimumFontSizeByRole[element.styleRole]
        if (minimum !== null && fontSizePt < minimum) {
          issues.push({
            code: 'font-below-minimum',
            severity: 'error',
            message: `element ${elementIndex} ${element.styleRole} is ${fontSizePt}pt; minimum is ${minimum}pt`,
            elementIndex,
            styleRole: element.styleRole,
            actual: fontSizePt,
            threshold: minimum,
          })
        }
      }
    }

    const context: ForegroundMeasurementContextV3 = { page: input.page, elementIndex, contentRegion }
    const included = input.recipe?.includeElement
      ? input.recipe.includeElement(element, context)
      : defaultIncludeElement(element, ignoredRoles)
    if (!included) return
    const measured = input.recipe?.measureElement
      ? input.recipe.measureElement(element, context)
      : rawBox
    if (!measured || !positiveBox(measured)) return
    const clipped = intersect(measured, contentRegion)
    if (clipped) foregroundBoxes.push(clipped)
  })

  for (const mismatch of peerFontSizeDifferences(
    input.page, input.recipe?.peerTypographyGroups ?? [], input.deckStyle ?? DEFAULT_ACADEMIC_STYLE,
  )) {
    issues.push({
      code: 'peer-font-size-mismatch', severity: 'error',
      message: `peer ${mismatch.group.id} have inconsistent font sizes: ${mismatch.sizes.join(', ')}pt`,
      elementIndex: mismatch.elementIndex, styleRole: mismatch.group.styleRole,
      actual: mismatch.maximumPt, threshold: mismatch.minimumPt,
    })
  }

  const slideTitleSizes = resolvedFontElements
    .filter((element) => element.styleRole === 'slideTitle')
    .map((element) => element.fontSizePt)
  if (slideTitleSizes.length > 0) {
    // Multiple slide-title elements are unusual, but using the smallest one
    // preserves the invariant for every visible title instance.
    const slideTitleMinimumPt = Math.min(...slideTitleSizes)
    for (const element of resolvedFontElements) {
      if (!requiresTitleSubordination(element.styleRole, input.layoutId)) continue
      if (element.fontSizePt < slideTitleMinimumPt) continue
      issues.push({
        code: 'font-hierarchy-violation',
        severity: 'error',
        message: `element ${element.elementIndex} ${element.styleRole} is ${element.fontSizePt}pt; body emphasis must be strictly smaller than the ${slideTitleMinimumPt}pt slideTitle`,
        elementIndex: element.elementIndex,
        styleRole: element.styleRole,
        actual: element.fontSizePt,
        threshold: slideTitleMinimumPt,
      })
    }
  }

  const foregroundBounds = boundsFor(foregroundBoxes)
  const regionArea = contentRegion.w * contentRegion.h
  let foregroundHeightRatio: number | undefined
  let foregroundFootprintRatio: number | undefined
  let foregroundAreaRatio: number | undefined
  let topWhitespacePx: number | undefined
  let bottomWhitespacePx: number | undefined
  let topWhitespaceRatio: number | undefined
  let bottomWhitespaceRatio: number | undefined
  let whitespaceAsymmetryRatio: number | undefined
  let verticalCenterOffsetRatio: number | undefined

  if (foregroundBounds) {
    foregroundHeightRatio = foregroundBounds.h / contentRegion.h
    foregroundFootprintRatio = (foregroundBounds.w * foregroundBounds.h) / regionArea
    foregroundAreaRatio = unionArea(foregroundBoxes) / regionArea
    topWhitespacePx = Math.max(0, foregroundBounds.y - contentRegion.y)
    bottomWhitespacePx = Math.max(0, contentRegion.y + contentRegion.h - foregroundBounds.y - foregroundBounds.h)
    topWhitespaceRatio = topWhitespacePx / contentRegion.h
    bottomWhitespaceRatio = bottomWhitespacePx / contentRegion.h
    whitespaceAsymmetryRatio = Math.abs(topWhitespacePx - bottomWhitespacePx) / contentRegion.h
    const foregroundCenter = foregroundBounds.y + foregroundBounds.h / 2
    const regionCenter = contentRegion.y + contentRegion.h / 2
    verticalCenterOffsetRatio = Math.abs(foregroundCenter - regionCenter) / contentRegion.h

    if (thresholds.minForegroundHeightRatio !== null && foregroundHeightRatio < thresholds.minForegroundHeightRatio) {
      warning(issues, 'low-foreground-height', `foreground uses only ${rounded(foregroundHeightRatio * 100, 1)}% of content-region height`, foregroundHeightRatio, thresholds.minForegroundHeightRatio)
    }
    if (thresholds.minForegroundFootprintRatio !== null && foregroundFootprintRatio < thresholds.minForegroundFootprintRatio) {
      warning(issues, 'low-foreground-footprint', `foreground bounding footprint is only ${rounded(foregroundFootprintRatio * 100, 1)}% of the content region`, foregroundFootprintRatio, thresholds.minForegroundFootprintRatio)
    }
    if (thresholds.minForegroundAreaRatio !== null && foregroundAreaRatio < thresholds.minForegroundAreaRatio) {
      warning(issues, 'low-foreground-area', `foreground rectangle union is only ${rounded(foregroundAreaRatio * 100, 1)}% of the content region`, foregroundAreaRatio, thresholds.minForegroundAreaRatio)
    }
    if (thresholds.maxVerticalCenterOffsetRatio !== null && verticalCenterOffsetRatio > thresholds.maxVerticalCenterOffsetRatio) {
      warning(issues, 'vertical-imbalance', `foreground vertical-center offset is ${rounded(verticalCenterOffsetRatio * 100, 1)}% of the content region`, verticalCenterOffsetRatio, thresholds.maxVerticalCenterOffsetRatio)
    }
    if (thresholds.maxWhitespaceAsymmetryRatio !== null && whitespaceAsymmetryRatio > thresholds.maxWhitespaceAsymmetryRatio) {
      warning(issues, 'whitespace-asymmetry', `top/bottom whitespace differs by ${rounded(whitespaceAsymmetryRatio * 100, 1)}% of the content region`, whitespaceAsymmetryRatio, thresholds.maxWhitespaceAsymmetryRatio)
    }
  } else if (thresholds.requireForeground) {
    issues.push({
      code: 'empty-foreground',
      severity: 'error',
      message: 'no foreground element intersects the recipe content region',
    })
  }

  const metrics: PageQualityMetricsV3 = {
    contentRegion,
    ...(foregroundBounds ? { foregroundBounds } : {}),
    foregroundElementCount: foregroundBoxes.length,
    ...(foregroundHeightRatio === undefined ? {} : { foregroundHeightRatio: rounded(foregroundHeightRatio) }),
    ...(foregroundFootprintRatio === undefined ? {} : { foregroundFootprintRatio: rounded(foregroundFootprintRatio) }),
    ...(foregroundAreaRatio === undefined ? {} : { foregroundAreaRatio: rounded(foregroundAreaRatio) }),
    ...(topWhitespacePx === undefined ? {} : { topWhitespacePx: rounded(topWhitespacePx, 2) }),
    ...(bottomWhitespacePx === undefined ? {} : { bottomWhitespacePx: rounded(bottomWhitespacePx, 2) }),
    ...(topWhitespaceRatio === undefined ? {} : { topWhitespaceRatio: rounded(topWhitespaceRatio) }),
    ...(bottomWhitespaceRatio === undefined ? {} : { bottomWhitespaceRatio: rounded(bottomWhitespaceRatio) }),
    ...(whitespaceAsymmetryRatio === undefined ? {} : { whitespaceAsymmetryRatio: rounded(whitespaceAsymmetryRatio) }),
    ...(verticalCenterOffsetRatio === undefined ? {} : { verticalCenterOffsetRatio: rounded(verticalCenterOffsetRatio) }),
    ...(allFontSizes.length === 0 ? {} : { minimumFontSizePt: Math.min(...allFontSizes) }),
    ...(coreFontSizes.length === 0 ? {} : { minimumCoreFontSizePt: Math.min(...coreFontSizes) }),
    fontSizesByRole,
    invalidGeometryCount,
    outOfCanvasCount,
  }
  return {
    slideId: input.page.slideId,
    layoutId: input.layoutId,
    silhouette: input.silhouette,
    ...(input.recipe?.id ? { recipeId: input.recipe.id } : {}),
    automatedStatus: statusForIssues(issues),
    visualStatus: visualStatusForPage(input, issues),
    metrics,
    issues,
    thresholds,
  }
}

function deckPositiveInteger(value: number | undefined, fallback: number, name: string): number {
  const resolved = value ?? fallback
  if (!Number.isInteger(resolved) || resolved < 1) throw new Error(`${name} must be a positive integer`)
  return resolved
}

function collectRuns(
  pages: readonly DeckQualityPageInputV3[],
  kind: 'layout-run' | 'silhouette-run',
  limit: number,
): DeckDiversityRunV3[] {
  if (pages.length === 0) return []
  const keyFor = (page: DeckQualityPageInputV3): string => kind === 'layout-run' ? page.layoutId : page.silhouette
  const runs: DeckDiversityRunV3[] = []
  let start = 0
  while (start < pages.length) {
    const key = keyFor(pages[start]!)
    let end = start
    while (end + 1 < pages.length && keyFor(pages[end + 1]!) === key) end += 1
    const length = end - start + 1
    const overflowIndices: number[] = []
    for (let index = start + limit; index <= end; index += 1) overflowIndices.push(index)
    const allowed = overflowIndices.length > 0
      && overflowIndices.every((index) => pages[index]!.diversityException !== undefined)
    runs.push({
      kind,
      key,
      startPageIndex: start,
      endPageIndex: end,
      length,
      limit,
      status: length <= limit ? 'pass' : allowed ? 'allowed-exception' : 'violation',
      overflowSlideIds: overflowIndices.map((index) => pages[index]!.page.slideId),
    })
    start = end + 1
  }
  return runs
}

function aggregateAutomatedStatus(
  pages: readonly PageQualityReportV3[],
  issues: readonly DeckQualityIssueV3[],
): AutomatedQualityStatusV3 {
  if (issues.some((issue) => issue.severity === 'error') || pages.some((page) => page.automatedStatus === 'fail')) return 'fail'
  if (issues.length > 0 || pages.some((page) => page.automatedStatus === 'warning')) return 'warning'
  return 'pass'
}

function aggregateVisualStatus(
  pages: readonly PageQualityReportV3[],
  issues: readonly DeckQualityIssueV3[],
): VisualQualityStatusV3 {
  if (pages.some((page) => page.visualStatus === 'fail')) return 'fail'
  if (issues.some((issue) => issue.code === 'repeated-layout' || issue.code === 'repeated-silhouette')
    || pages.some((page) => page.visualStatus === 'needsVisualReview')) return 'needsVisualReview'
  if (pages.length > 0 && pages.every((page) => page.visualStatus === 'pass')) return 'pass'
  return 'notReviewed'
}

export function assessDeckQualityV3(
  inputs: readonly DeckQualityPageInputV3[],
  options: DeckQualityOptionsV3 = {},
): DeckQualityReportV3 {
  const maxSameLayoutRun = deckPositiveInteger(options.maxSameLayoutRun, 2, 'maxSameLayoutRun')
  const maxSameSilhouetteRun = deckPositiveInteger(options.maxSameSilhouetteRun, 3, 'maxSameSilhouetteRun')
  const pages = inputs.map(assessPageQualityV3)
  const diversityRuns = [
    ...collectRuns(inputs, 'layout-run', maxSameLayoutRun),
    ...collectRuns(inputs, 'silhouette-run', maxSameSilhouetteRun),
  ]
  const issues: DeckQualityIssueV3[] = []
  if (inputs.length === 0) {
    issues.push({ code: 'empty-deck', severity: 'error', message: 'deck contains no pages' })
  }
  for (const run of diversityRuns) {
    if (run.status !== 'violation') continue
    const noun = run.kind === 'layout-run' ? 'layout' : 'silhouette'
    issues.push({
      code: run.kind === 'layout-run' ? 'repeated-layout' : 'repeated-silhouette',
      severity: 'warning',
      message: `${noun} ${run.key} repeats ${run.length} times; automatic limit is ${run.limit}`,
      run,
    })
  }
  return {
    automatedStatus: aggregateAutomatedStatus(pages, issues),
    visualStatus: aggregateVisualStatus(pages, issues),
    pages,
    diversityRuns,
    issues,
    thresholds: { maxSameLayoutRun, maxSameSilhouetteRun },
  }
}
