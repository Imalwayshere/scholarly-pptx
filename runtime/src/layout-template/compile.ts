import {
  TABLE_MAX_COLUMNS,
  TABLE_MAX_ROWS,
  resolveContentRef,
  type ElementBox,
  type NormalizedBlock,
  type NormalizedDeckPlan,
  type NormalizedSlide,
  type PageElement,
  type SpecTemplateObject,
  type SpecText,
  type TableBlock,
  type TextStyleRole,
} from '../contracts.ts'
import { coverCreditRef, type CoverCreditKey } from '../cover-credits.ts'
import type { ThemeDecorationRole, ThemePack } from '../theme/contracts.ts'
import { attachThemeAssets, themeAssetId } from '../theme/registry.ts'
import { applyEnglishTypography, fitEnglishFont, hasEnglishTypography } from '../theme/english-typography.ts'
import { rendererTextRole, resolveTextStyle } from '../style.ts'
import { getBuiltinLayout } from './builtins.ts'
import type { CompiledPage, ConstrainedPagePlanV3, LayoutDefinition } from './contracts.ts'
import { isSupportingTextBlock, isVisualBlock, weightedTextUnits, type SupportingTextBlock } from './features.ts'
import {
  estimatedTextHeight,
  FORMAL_DEFENSE_REFERENCE_GEOMETRY,
  FORUM_ENGLISH_NAVIGATOR,
  INSTITUTIONAL_REPORT_GEOMETRY,
  measureLayout,
  snap,
  snapDown,
  snapUp,
  SUPPORTING_PACKED_BODY_CAPACITY_FACTOR,
  type LayoutMeasurement,
} from './measurement.ts'
import { defineLayoutCompilerRegistry, type LayoutCompilerContext } from './registry.ts'
import { addReferenceShell } from './reference-shell.ts'
import { attachSignatureDecoration, signaturePalette, type ThreePointSignatureStyle } from './signature-decoration.ts'
import { peerTextElements, peerTypographyGroups, peerTypographySlide } from './peer-typography.ts'
import { validateConstrainedPagePlan } from './select.ts'
import { validateCompiledPage } from './validate.ts'

function textElement(
  contentRef: string | undefined,
  styleRole: TextStyleRole,
  box: ElementBox,
  extra: Partial<SpecText> = {},
): SpecText | undefined {
  if (!contentRef) return undefined
  return { type: 'text', contentRef, styleRole, ...box, ...extra }
}

function push(elements: PageElement[], element: PageElement | undefined): void {
  if (element) elements.push(element)
}

const MIXED_SCRIPT_NARROW_BODY_MAX_WIDTH = 560
const MIXED_SCRIPT_NARROW_BODY_MIN_FONT_SIZE = 16

/**
 * PowerPoint keeps a Latin method name together, which is correct, but in a
 * narrow two-column body it can otherwise push the following Chinese connector
 * onto a new line. Apply one finite, quality-bounded fit step to that exact
 * geometry/script combination. Source spaces and characters remain untouched;
 * no hidden non-breaking controls or manual line breaks are introduced.
 */
function applyMixedScriptNarrowBodyFit(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
): void {
  const bodySize = resolveTextStyle('body', theme.style).fontSizePt
  if (bodySize <= MIXED_SCRIPT_NARROW_BODY_MIN_FONT_SIZE) return
  for (const element of elements) {
    if (
      element.type !== 'text' ||
      element.styleRole !== 'body' ||
      element.fontSizePt !== undefined ||
      element.w > MIXED_SCRIPT_NARROW_BODY_MAX_WIDTH
    ) continue
    const value = resolveContentRef(slide, element.contentRef) ?? ''
    if (!/\p{Script=Han}/u.test(value) || !/[A-Za-z][A-Za-z0-9-]{2,}/.test(value)) continue
    element.fontSizePt = Math.max(MIXED_SCRIPT_NARROW_BODY_MIN_FONT_SIZE, bodySize - 1)
  }
}

function alignPeerTypography(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
  layout: LayoutDefinition,
): void {
  for (const group of peerTypographyGroups(slide, layout, hasEnglishTypography(theme))) {
    const peers = peerTextElements({ elements }, group)
    const style = resolveTextStyle(group.styleRole, theme.style)
    // A controlled narrow mixed-script fit must apply to every explanation,
    // rather than shrinking just the block containing a Latin method name.
    const sharedSize = Math.min(style.fontSizePt, ...peers.map((element) => element.fontSizePt ?? style.fontSizePt))
    for (const element of peers) {
      element.styleRole = group.styleRole
      element.fontFamily = style.fontFamily
      element.fontSizePt = sharedSize
      element.bold = style.bold
      element.color = style.color
    }
  }
}

function requirePeerTextFits(elements: PageElement[], slide: NormalizedSlide, theme: ThemePack, layout: LayoutDefinition): void {
  for (const group of peerTypographyGroups(slide, layout, hasEnglishTypography(theme))) {
    const style = resolveTextStyle(group.styleRole, theme.style)
    for (const element of peerTextElements({ elements }, group)) {
      const value = resolveContentRef(slide, element.contentRef) ?? ''
      // The catalog's text-unit budget counts punctuation as half a glyph.
      // Source Han/YaHei render Chinese punctuation at full CJK width. Account
      // for that width and native paragraph spacing when testing real frames;
      // this is measurement only, never a change to visible source characters.
      const measuredValue = hasEnglishTypography(theme) ? value
        : value.replace(/[，。；：？！、（）【】《》“”‘’…—\u3000]/gu, '甲')
      // English measurement already includes native paragraph spacing.
      const paragraphSpace = hasEnglishTypography(theme) ? 0
        : Math.ceil(style.paragraphAfterPt * 96 / 72 * Math.max(1, value.split(/\r?\n/).length))
      const required = estimatedTextHeight(measuredValue, group.styleRole, element.w, theme, element.fontSizePt) + paragraphSpace
      if (required > element.h) {
        throw new Error(`${slide.id}: peer ${group.id} ${element.contentRef} requires ${required}px but template provides ${Math.floor(element.h)}px`)
      }
    }
  }
}

function decorationRole(layout: LayoutDefinition): ThemeDecorationRole {
  return layout.recipe.decorationRole ?? (layout.recipe.kind.startsWith('media') ? 'figure' : 'content')
}

function decorationToken(theme: ThemePack, role: ThemeDecorationRole): { color: string; size: number } | undefined {
  if (theme.tokens.decorations?.enabled === false) return undefined
  return theme.tokens.decorations?.[role] ?? {
    color: role === 'content' || role === 'figure' ? theme.tokens.colors.rule : theme.tokens.colors.secondary,
    size: role === 'content' || role === 'figure' ? 8 : 160,
  }
}

function hasThemeCapability(theme: ThemePack, capability: string): boolean {
  return theme.manifest.capabilities?.includes(capability) ?? false
}

function hasCopiedObjectTemplate(theme: ThemePack, templateId: string): boolean {
  return hasThemeCapability(theme, 'native-object-copy-v1') && Boolean(theme.localObjectTemplate?.templates[templateId])
}

function copiedTemplateObject(
  templateId: string,
  bindings: SpecTemplateObject['bindings'],
  box: ElementBox,
  placements?: SpecTemplateObject['placements'],
  decorative = true,
): SpecTemplateObject {
  return {
    type: 'template-object',
    templateId,
    bindings,
    ...(placements?.length ? { placements } : {}),
    decorative,
    ...box,
  }
}

function scaledSignatureFontSize(
  value: string | undefined,
  referenceUnits: number,
  maximumPt: number,
  minimumPt: number,
): number {
  const units = Math.max(1, weightedTextUnits(value))
  const raw = units <= referenceUnits
    ? maximumPt
    : maximumPt * referenceUnits / units * 0.96
  const fitted = Math.floor(raw / 2) * 2
  return Math.max(minimumPt, Math.min(maximumPt, fitted))
}

export function forumCombinedTitleFontSize(
  slide: NormalizedSlide,
  titleRef: string,
  indexRef: string,
  measuredFontSizePt: number | undefined,
): number {
  const fullTitle = [resolveContentRef(slide, indexRef), resolveContentRef(slide, titleRef)]
    .filter(Boolean)
    .join(' ')
  const units = Math.max(1, weightedTextUnits(fullTitle))
  // Source-calibrated safe span: 57.6 px text start to 1064 px logo start,
  // minus an 8 px breathing gap. Use only the normal 36 pt or compact 32 pt
  // tier; longer draft headings need wrapping instead of arbitrary shrinking.
  const safeSpanPx = 998
  const maximumPt = Math.min(36, measuredFontSizePt ?? 36)
  const fittedPt = units * maximumPt * (96 / 72) * 1.02 <= safeSpanPx ? maximumPt : 32
  if (units * fittedPt * (96 / 72) * 1.02 > safeSpanPx) {
    throw new Error(`${slide.id}: combined title is too long for the copied one-line title band at the 32pt compact tier`)
  }
  return fittedPt
}

function addForumFixedCoverCredits(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
): void {
  const presenterRef = coverCreditRef(slide.id, 'presenter')
  const presenterBox = { x: 534, y: 432, w: 305, h: 50 }
  elements.push({
    type: 'shape', shape: 'roundRect', x: 435, y: 428, w: 125, h: 58,
    fill: theme.tokens.colors.primary, decorative: true, contentContainer: true,
  })
  elements.push({
    type: 'shape', shape: 'roundRect', x: 515, y: 428, w: 330, h: 58,
    fill: '#FFFFFF', stroke: { color: '#BFBFBF', widthPt: 0.8 },
    decorative: true, contentContainer: true,
  })
  addCoverInfoIcon(elements, { x: 473, y: 441, w: 32, h: 32 }, 'presenter', '#FFFFFF', theme.tokens.colors.primary)
  requireFits(slide, presenterRef, 'bodyTitle', presenterBox, theme, 'forum presenter', 26)
  push(elements, textElement(presenterRef, 'bodyTitle', presenterBox, {
    align: 'center', valign: 'middle', fontFamily: hasEnglishTypography(theme) ? 'Arial' : '思源黑体 CN', fontSizePt: 26,
    bold: false, color: theme.tokens.colors.primary, insetsPt: SOURCE_DEFAULT_INSETS_PT,
  }))
  for (const [key, y] of [['affiliation', 557], ['date', 617]] as const) {
    const ref = coverCreditRef(slide.id, key)
    const box = { x: 532, y: hasEnglishTypography(theme) ? y - 3 : y, w: 370, h: hasEnglishTypography(theme) ? 48 : 42 }
    addCoverInfoIcon(elements, { x: 485, y: y + 5, w: 32, h: 32 }, key, '#FFFFFF', theme.tokens.colors.primary)
    const fontSizePt = hasEnglishTypography(theme) ? 20 : 22
    requireFits(slide, ref, 'body', box, theme, 'forum cover credit', fontSizePt)
    push(elements, textElement(ref, 'body', box, {
      align: 'left', valign: 'middle', fontFamily: hasEnglishTypography(theme) ? 'Arial' : '思源黑体 CN', fontSizePt,
      bold: false, color: '#FFFFFF', insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
  }
}

function addCaptionRule(elements: PageElement[], box: ElementBox, theme: ThemePack): void {
  const token = decorationToken(theme, 'figure')
  if (!token) return
  const maximum = theme.tokens.decorations?.contentMaxShapes ?? 2
  const current = elements.filter((element) => element.type === 'shape' && element.decorative).length
  if (current >= maximum) return
  elements.push({
    type: 'shape',
    shape: 'rect',
    x: box.x,
    y: Math.max(0, box.y - 4),
    w: Math.min(96, box.w),
    h: Math.max(2, Math.min(4, token.size)),
    fill: token.color,
    decorative: true,
  })
}

function addFormalRailChrome(elements: PageElement[], theme: ThemePack): void {
  const reference = FORMAL_DEFENSE_REFERENCE_GEOMETRY
  elements.push({
    type: 'shape', shape: 'rect', ...reference.rail,
    fill: theme.tokens.colors.primary, decorative: true,
  })
  elements.push({
    type: 'shape', shape: 'rect', ...reference.bottomStrip,
    fill: theme.tokens.colors.primary, decorative: true,
  })
  reference.railRules.forEach((box) => elements.push({
    type: 'shape', shape: 'rect', ...box,
    fill: theme.tokens.colors.inverseText, decorative: true,
  }))
}

function addCoverInfoIcon(
  elements: PageElement[],
  box: ElementBox,
  kind: CoverCreditKey,
  color: string,
  background: string,
): void {
  const x = box.x
  const y = box.y
  if (kind === 'presenter') {
    elements.push({
      type: 'shape', shape: 'ellipse', x: x + 10, y: y + 2, w: 11, h: 11,
      fill: background, stroke: { color, widthPt: 1.35 }, decorative: true,
    })
    elements.push({
      type: 'shape', shape: 'roundRect', x: x + 4, y: y + 17, w: 24, h: 14,
      fill: background, stroke: { color, widthPt: 1.35 }, decorative: true,
    })
    return
  }
  if (kind === 'affiliation') {
    elements.push({
      type: 'shape', shape: 'rect', x: x + 3, y: y + 7, w: 26, h: 24,
      fill: background, stroke: { color, widthPt: 1.35 }, decorative: true,
    })
    elements.push({
      type: 'shape', shape: 'rect', x: x + 11, y: y + 3, w: 10, h: 4,
      fill: color, decorative: true,
    })
    for (const dx of [8, 18]) for (const dy of [12, 20]) elements.push({
      type: 'shape', shape: 'rect', x: x + dx, y: y + dy, w: 4, h: 4,
      fill: color, decorative: true,
    })
    return
  }
  elements.push({
    type: 'shape', shape: 'roundRect', x: x + 2, y: y + 5, w: 28, h: 26,
    fill: background, stroke: { color, widthPt: 1.35 }, decorative: true,
  })
  elements.push({
    type: 'shape', shape: 'rect', x: x + 3, y: y + 12, w: 26, h: 2,
    fill: color, decorative: true,
  })
  for (const dx of [9, 21]) elements.push({
    type: 'shape', shape: 'rect', x: x + dx, y: y + 2, w: 2, h: 7,
    fill: color, decorative: true,
  })
  for (const dx of [8, 15, 22]) elements.push({
    type: 'shape', shape: 'rect', x: x + dx, y: y + 20, w: 4, h: 2,
    fill: color, decorative: true,
  })
}

function addInstitutionalBrandPlaceholder(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
  emblemBox: ElementBox,
  textBox: ElementBox,
  emblemRef?: string,
): void {
  elements.push({
    type: 'shape', shape: 'ellipse', ...emblemBox,
    fill: theme.tokens.colors.background,
    stroke: { color: theme.tokens.colors.primary, widthPt: 1.2 },
    decorative: true, contentContainer: true,
  })
  elements.push({
    type: 'shape', shape: 'ellipse',
    x: emblemBox.x + emblemBox.w * 0.18, y: emblemBox.y + emblemBox.h * 0.18,
    w: emblemBox.w * 0.64, h: emblemBox.h * 0.64,
    stroke: { color: theme.tokens.colors.primary, widthPt: 0.8 },
    decorative: true,
  })
  elements.push({
    type: 'shape', shape: 'triangle',
    x: emblemBox.x + emblemBox.w * 0.32, y: emblemBox.y + emblemBox.h * 0.27,
    w: emblemBox.w * 0.36, h: emblemBox.h * 0.42,
    fill: theme.tokens.colors.primary, decorative: true,
  })
  if (emblemRef) {
    push(elements, textElement(emblemRef, 'caption', emblemBox, {
      align: 'center', valign: 'bottom', fontSizePt: 10, bold: true,
      color: theme.tokens.colors.primary,
    }))
  }
  const brandRef = `${slide.id}.brand-placeholder`
  if (slide.derivedContentRefs[brandRef]) {
    push(elements, textElement(brandRef, 'caption', textBox, {
      align: 'left', valign: 'middle', fontSizePt: 13, bold: true,
      color: theme.tokens.colors.primary,
    }))
  }
}

const SOURCE_DEFAULT_INSETS_PT = { l: 7.2, t: 3.6, r: 7.2, b: 3.6 } as const
const SOURCE_NAV_TITLE_INSETS_PT = { l: 7.92, t: 3.96, r: 7.92, b: 3.96 } as const
const SOURCE_BODY_TITLE_INSETS_PT = { l: 8.64, t: 4.32, r: 8.64, b: 4.32 } as const

function addThemeChromeImage(
  elements: PageElement[],
  theme: ThemePack,
  key: string,
  box: ElementBox,
  options: Partial<Extract<PageElement, { type: 'image' }>> = {},
): boolean {
  const assetId = themeAssetId(theme, key)
  if (!assetId) return false
  elements.push({ type: 'image', assetId, fit: 'stretch', decorative: true, ...box, ...options })
  return true
}

function addInstitutionalLogo(
  elements: PageElement[],
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme: ThemePack,
  lockupBox: ElementBox,
  emblemBox: ElementBox,
  textBox: ElementBox,
): void {
  if (deck.brandLogoMode === 'none') return
  const assetId = deck.brandAssetId ?? themeAssetId(theme, 'institution-lockup')
  const asset = assetId ? deck.assets[assetId] : undefined
  if (assetId && asset) {
    if (deck.brandLogoMode === 'upload') {
      elements.push({ type: 'image', assetId, fit: 'contain', ...lockupBox })
      return
    }
    const ratio = asset.width && asset.height ? asset.width / asset.height : 3
    const isLockup = ratio >= 2.2
    elements.push({
      type: 'image', assetId, fit: 'contain',
      ...(isLockup ? lockupBox : emblemBox),
    })
    if (!isLockup) {
      const brandRef = `${slide.id}.brand-placeholder`
      if (slide.derivedContentRefs[brandRef]) {
        push(elements, textElement(brandRef, 'bodyTitle', textBox, {
          align: 'left', valign: 'middle', fontSizePt: 13, bold: true,
          color: theme.tokens.colors.primary,
        }))
      }
    }
    return
  }
  addInstitutionalBrandPlaceholder(elements, slide, theme, emblemBox, textBox)
}

function addInstitutionalBandBackdrop(elements: PageElement[], theme: ThemePack): void {
  const reference = INSTITUTIONAL_REPORT_GEOMETRY.cover
  addThemeChromeImage(elements, theme, 'scenic-background', reference.scenic, {
    srcRect: { l: 0, t: 0, r: 0, b: 0.28105 },
  })
  elements.push({
    type: 'shape', shape: 'rect', x: 0, y: 0, w: 1280, h: 720,
    gradient: {
      angle: 5_400_000,
      stops: [
        { pos: 0.5, color: '#FFFFFFFF' },
        { pos: 1, color: '#FFFFFFE6' },
      ],
    },
    decorative: true,
  })
  elements.push({ type: 'shape', shape: 'rect', ...reference.bottomStrip, fill: theme.tokens.colors.primary, decorative: true })
  addThemeChromeImage(elements, theme, 'top-texture', reference.topTexture)
  elements.push({
    type: 'shape', shape: 'rect', ...reference.topBand,
    gradient: {
      angle: 10_800_000,
      stops: [
        { pos: 0, color: '#F2F2F2FF' },
        { pos: 1, color: '#F2F2F200' },
      ],
    },
    decorative: true,
  })
  const hasForest = addThemeChromeImage(elements, theme, 'forest-background', reference.titleBand, {
    srcRect: { l: 0, t: 0, r: 0, b: 0.57589 },
  })
  elements.push({
    type: 'shape', shape: 'line', ...reference.topRule,
    stroke: { color: theme.tokens.colors.secondary, widthPt: 2 }, decorative: true,
  })
  elements.push({
    type: 'shape', shape: 'rect', ...reference.titleBand,
    ...(hasForest ? { gradient: {
      angle: 1_200_000,
      stops: [
        { pos: 0, color: `${theme.tokens.colors.primary}FF` },
        { pos: 0.5, color: `${theme.tokens.colors.primary}E6` },
        { pos: 1, color: `${theme.tokens.colors.primary}FF` },
      ],
    } } : { fill: theme.tokens.colors.primary }),
    decorative: true,
  })
  elements.push({
    type: 'shape', shape: 'trapezoid', ...reference.fadeTrapezoid,
    gradient: {
      angle: 5_400_000,
      stops: [
        { pos: 0, color: '#FFFFFF00' },
        { pos: 1, color: '#FFFFFF26' },
      ],
    },
    decorative: true,
  })
  elements.push({ type: 'shape', shape: 'rect', ...reference.separator, fill: '#FFFFFF', decorative: true })
}

function addInstitutionalNavigatorChrome(elements: PageElement[], theme: ThemePack): void {
  const reference = INSTITUTIONAL_REPORT_GEOMETRY.navigator
  elements.push({
    type: 'shape', shape: 'round2SameRect', ...reference.card,
    fill: '#FFFFFF', stroke: { color: '#FFFFFF', widthPt: 0.75 },
    adjust: { adj1: 2538, adj2: 0 },
    shadow: { color: '#00000026', blurPt: 35, distancePt: 17, angleDeg: 135, align: 'tr' },
    decorative: true, contentContainer: true,
  })
  const hasRail = addThemeChromeImage(elements, theme, 'forest-background', reference.rail, {
    srcRect: { l: 0.38125, t: 0, r: 0.30306, b: 0 },
  })
  if (!hasRail) {
    elements.push({ type: 'shape', shape: 'rect', ...reference.rail, fill: theme.tokens.colors.primary, decorative: true })
  }
  elements.push({
    type: 'shape', shape: 'rect', ...reference.rail,
    gradient: {
      angle: 5_400_000,
      stops: [
        { pos: 0, color: `${theme.tokens.colors.primary}FF` },
        { pos: 0.5, color: `${theme.tokens.colors.primary}E6` },
        { pos: 1, color: `${theme.tokens.colors.primary}FF` },
      ],
    },
    decorative: true,
  })
}

function addInstitutionalNavigatorHeading(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
  contentRef: string,
  box: ElementBox,
  styleRole: 'slideTitle' | 'sectionTitle',
): void {
  if (resolveContentRef(slide, contentRef)?.trim() === 'AGENDA') {
    // English uses the same narrow source label area. Stacked letters preserve
    // the vertical signature without squeezing a long horizontal word.
    const stackedRef = `${slide.id}.navigator-heading-stacked`
    push(elements, textElement(stackedRef, styleRole, box, {
      align: 'center', valign: 'middle', fontFamily: '思源宋体 CN Heavy', fontSizePt: 44,
      bold: false, color: '#FFFFFF', allowMultiLine: true,
      insetsPt: { l: 0, t: 0, r: 0, b: 0 },
    }))
    return
  }
  const exactOutlineAssetId = resolveContentRef(slide, contentRef)?.trim() === '汇报提纲'
    ? themeAssetId(theme, 'navigator-heading')
    : undefined
  if (exactOutlineAssetId) {
    // The reference deck stores this fixed signature heading as an outlined
    // freeform rather than editable glyphs. Preserve the stable source ref on
    // the picture element instead of layering a second, visually divergent
    // native glyph run over the exact source outline.
    elements.push({
      type: 'image', assetId: exactOutlineAssetId, contentRef, fit: 'stretch', decorative: true, ...box,
    })
    return
  }
  push(elements, textElement(contentRef, styleRole, box, {
    align: 'center', valign: 'middle', fontFamily: '思源宋体 CN Heavy', fontSizePt: 66,
    bold: false, color: '#FFFFFF', textDirection: 'east-asian-vertical',
    insetsPt: { l: 0, t: 0, r: 0, b: 0 },
  }))
}

function addInstitutionalGuideAndMetadata(
  elements: PageElement[],
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme: ThemePack,
  includeSourceMetadata = true,
): void {
  const reference = INSTITUTIONAL_REPORT_GEOMETRY.cover
  const guideLabelRef = slide.coverInfoRefs?.guideLabelRef
  const guideTextRef = slide.coverInfoRefs?.guideTextRef ?? slide.subtitleRef
  if (hasEnglishTypography(theme) && guideLabelRef && guideTextRef) {
    const labelWidth = Math.min(320, Math.max(140, weightedTextUnits(resolveContentRef(slide, guideLabelRef)) * 24 + 20))
    for (const [ref, box, color] of [
      [guideLabelRef, { x: 46, y: 40, w: labelWidth, h: 72 }, theme.tokens.colors.primary],
      [guideTextRef, { x: 46 + labelWidth, y: 40, w: 960 - labelWidth, h: 72 }, '#262626'],
    ] as const) {
      const fontSizePt = fitEnglishFont(resolveContentRef(slide, ref), box, 18, 14, 108, 6)
      push(elements, textElement(ref, 'deckSubtitle', box, {
        align: 'left', valign: 'middle', fontFamily: 'Arial', fontSizePt, color,
        allowMultiLine: true, insetsPt: SOURCE_DEFAULT_INSETS_PT,
      }))
    }
  } else if (guideLabelRef && guideTextRef) {
    requireFits(slide, guideLabelRef, 'deckSubtitle', reference.guideLabel, theme, 'institutional guide label', 20)
    requireFits(slide, guideTextRef, 'deckSubtitle', reference.guideText, theme, 'institutional guide text', 20)
    push(elements, textElement(guideLabelRef, 'deckSubtitle', reference.guideLabel, {
      align: 'left', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 20,
      bold: false, color: theme.tokens.colors.primary, insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
    push(elements, textElement(guideTextRef, 'deckSubtitle', reference.guideText, {
      align: 'left', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 20,
      bold: false, color: '#262626', insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
  } else if (guideTextRef) {
    const box = hasEnglishTypography(theme) ? { x: 46, y: 40, w: 960, h: 72 } : reference.subtitle
    const fontSizePt = hasEnglishTypography(theme) ? fitEnglishFont(resolveContentRef(slide, guideTextRef), box, 18, 14, 108, 6) : 20
    requireFits(slide, guideTextRef, 'deckSubtitle', box, theme, 'institutional guide', fontSizePt)
    push(elements, textElement(guideTextRef, 'deckSubtitle', box, {
      align: 'left', valign: 'middle', fontFamily: hasEnglishTypography(theme) ? 'Arial' : '思源黑体 CN Bold', fontSizePt,
      bold: false, color: '#262626', insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
  }

  addInstitutionalLogo(
    elements,
    deck,
    slide,
    theme,
    reference.logoLockup,
    reference.logoEmblem,
    { x: reference.logoEmblem.x + 62, y: reference.logoEmblem.y + 4, w: 116, h: 44 },
  )

  if (!includeSourceMetadata) return

  const presenterRef = slide.coverInfoRefs?.presenterRef
  if (presenterRef) {
    elements.push({
      type: 'shape', shape: 'line', ...reference.presenterLeftRule,
      stroke: { color: theme.tokens.colors.primary, widthPt: 1 }, decorative: true,
    })
    elements.push({
      type: 'shape', shape: 'ellipse',
      x: reference.presenterLeftRule.x + reference.presenterLeftRule.w - 2,
      y: reference.presenterLeftRule.y - 2, w: 4, h: 4,
      fill: theme.tokens.colors.primary, decorative: true,
    })
    elements.push({
      type: 'shape', shape: 'line', ...reference.presenterRightRule,
      stroke: { color: theme.tokens.colors.primary, widthPt: 1 }, decorative: true,
    })
    elements.push({
      type: 'shape', shape: 'ellipse',
      x: reference.presenterRightRule.x - 2,
      y: reference.presenterRightRule.y - 2, w: 4, h: 4,
      fill: theme.tokens.colors.primary, decorative: true,
    })
    requireFits(slide, presenterRef, 'bodyTitle', reference.presenter, theme, 'institutional presenter', 24)
    push(elements, textElement(presenterRef, 'bodyTitle', reference.presenter, {
      align: 'center', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 24,
      bold: false, color: theme.tokens.colors.primary, insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
  }

  const rows = [
    { ref: slide.coverInfoRefs?.institutionRef, box: reference.institution },
    { ref: slide.coverInfoRefs?.supervisorRef, box: reference.supervisor },
    { ref: slide.coverInfoRefs?.defenseDateRef, box: reference.defenseDate },
  ]
  rows.forEach(({ ref, box }) => {
    if (!ref) return
    requireFits(slide, ref, 'body', box, theme, 'institutional cover information', 20)
    push(elements, textElement(ref, 'body', box, {
      align: 'center', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 20,
      bold: false, color: '#262626', insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
  })
}

function addInstitutionalFixedCoverCredits(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
): void {
  const primary = theme.tokens.colors.primary
  const rows = [
    { key: 'presenter', y: 472 },
    { key: 'affiliation', y: 530 },
    { key: 'date', y: 588 },
  ] as const
  elements.push({
    type: 'shape', shape: 'line', x: 310, y: 496, w: 125, h: 1,
    stroke: { color: primary, widthPt: 1 }, decorative: true,
  })
  elements.push({
    type: 'shape', shape: 'line', x: 847, y: 496, w: 125, h: 1,
    stroke: { color: primary, widthPt: 1 }, decorative: true,
  })
  for (const row of rows) {
    const ref = coverCreditRef(slide.id, row.key)
    const box = { x: 515, y: hasEnglishTypography(theme) ? row.y - 3 : row.y, w: 345, h: hasEnglishTypography(theme) ? 52 : 46 }
    addCoverInfoIcon(elements, { x: 463, y: row.y + 7, w: 32, h: 32 }, row.key, primary, '#FFFFFF')
    requireFits(slide, ref, 'body', box, theme, 'institutional fixed cover credit', 22)
    push(elements, textElement(ref, 'body', box, {
      align: 'left', valign: 'middle', fontFamily: hasEnglishTypography(theme) ? 'Arial' : '思源黑体 CN Bold',
      fontSizePt: 22, bold: false, color: row.key === 'presenter' ? primary : '#262626',
      insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
  }
}

function addInstitutionalNavigatorRows(
  elements: PageElement[],
  slide: NormalizedSlide,
  theme: ThemePack,
  refs: string[],
  frames: ElementBox[],
  indexBoxes: ElementBox[],
  activeIndex: number,
  indexRefFor: (index: number) => string,
): void {
  const reference = INSTITUTIONAL_REPORT_GEOMETRY.navigator
  const english = hasEnglishTypography(theme)
  const titleSize = english ? Math.min(22, ...refs.map((ref, i) => fitEnglishFont(resolveContentRef(slide, ref), frames[i]!, 22, 18, 104, 4, true))) : 28
  const forum = english && hasThemeCapability(theme, 'combined-title-band')
  refs.forEach((ref, index) => {
    const frame = frames[index]
    const indexBox = indexBoxes[index]
    if (!frame || !indexBox) throw new Error(`${slide.id}: sidebar navigator did not measure row ${index + 1}`)
    const active = index === activeIndex
    if (forum) {
      // Native source only supplies five rows. Other counts reuse its backdrop
      // and rebuild the same rectangular row idiom, without inventing circles.
      elements.push({ type: 'shape', shape: 'roundRect', x: FORUM_ENGLISH_NAVIGATOR.rowRegion.x,
        y: indexBox.y, w: FORUM_ENGLISH_NAVIGATOR.rowRegion.w, h: indexBox.h,
        fill: active ? theme.tokens.colors.primary : '#FFFFFF',
        stroke: { color: active ? theme.tokens.colors.primary : '#D9D9D9', widthPt: 0.6 },
        adjust: { adj: 4123 }, decorative: true, contentContainer: true })
      elements.push({ type: 'shape', shape: 'line', x: 639, y: indexBox.y + 10, w: 0.1, h: indexBox.h - 20,
        stroke: { color: '#D9D9D9', widthPt: 0.6 }, decorative: true })
      const indexRef = indexRefFor(index)
      push(elements, textElement(indexRef, 'navigationIndex', indexBox, {
        align: 'center', valign: 'middle', fontFamily: 'Arial', fontSizePt: 28,
        color: active ? '#FFFFFF' : '#D9D9D9', insetsPt: { l: 0, t: 0, r: 0, b: 0 },
      }))
      requireFits(slide, ref, 'bodyTitle', frame, theme, 'forum navigator title', titleSize)
      push(elements, textElement(ref, 'bodyTitle', frame, {
        align: 'left', valign: 'middle', fontFamily: 'Arial', fontSizePt: titleSize, bold: true,
        color: active ? '#FFFFFF' : '#D9D9D9', allowMultiLine: true, insetsPt: { l: 0, t: 0, r: 0, b: 0 },
      }))
      return
    }
    elements.push({
      type: 'shape', shape: 'rect', x: reference.panelX, y: indexBox.y,
      w: reference.panelWidth, h: indexBox.h,
      gradient: {
        angle: 0,
        stops: active
          ? [
              { pos: 0, color: `${theme.tokens.colors.primary}12` },
              { pos: 1, color: '#FFFFFF00' },
            ]
          : [
              { pos: 0.01, color: '#D9D9D91A' },
              { pos: 1, color: '#FFFFFF00' },
            ],
      },
      shadow: {
        color: active ? `${theme.tokens.colors.primary}1A` : '#D9D9D91A',
        blurPt: 20, distancePt: 5, angleDeg: 135,
        scaleX: 0.7, scaleY: 0.7, align: 'tr',
      },
      decorative: true, contentContainer: true,
    })
    elements.push({
      type: 'shape', shape: 'ellipse', ...indexBox,
      fill: active ? theme.tokens.colors.primary : '#D9D9D9',
      decorative: true, contentContainer: true,
    })
    const indexRef = indexRefFor(index)
    requireFits(slide, indexRef, 'navigationIndex', indexBox, theme, 'sidebar navigator index', 20)
    push(elements, textElement(indexRef, 'navigationIndex', indexBox, {
      align: 'center', valign: 'middle', fontFamily: '思源黑体 CN Heavy', fontSizePt: 20,
      bold: false, color: '#FFFFFF', insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
    requireFits(slide, ref, 'bodyTitle', frame, theme, 'sidebar navigator title', titleSize)
    push(elements, textElement(ref, 'bodyTitle', frame, {
      align: 'left', valign: 'middle', fontFamily: english ? 'Arial' : '思源黑体 CN Heavy', fontSizePt: titleSize,
      bold: english, color: active ? theme.tokens.colors.primary : '#D9D9D9',
      insetsPt: english ? { l: 0, t: 0, r: 0, b: 0 } : SOURCE_NAV_TITLE_INSETS_PT, allowMultiLine: english,
    }))
  })
}

function requireFits(
  slide: NormalizedSlide,
  ref: string | undefined,
  role: TextStyleRole,
  box: ElementBox,
  theme: ThemePack,
  context: string,
  fontSizePt?: number,
): void {
  if (!ref) return
  const value = resolveContentRef(slide, ref)
  const required = estimatedTextHeight(value, role, box.w, theme, fontSizePt)
  if (required > box.h) {
    throw new Error(`${slide.id}: ${context} ${ref} requires ${required}px but template provides ${Math.floor(box.h)}px`)
  }
}

function addPageChrome(
  elements: PageElement[],
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  layout: LayoutDefinition,
  theme: ThemePack,
  measurement: LayoutMeasurement,
): { title?: ElementBox; content: ElementBox } {
  const title = measurement.titleBox
  if ((slide.type === 'content' || slide.type === 'reference') && theme.localObjectTemplate?.templates['agent-body']) {
    push(elements, title && textElement(slide.titleRef, 'slideTitle', title, {
      fontSizePt: measurement.titleFontSizePt,
      allowMultiLine: layout.recipe.titleLines === 2,
    }))
    const pageRef = `${slide.id}.page-number`
    if (slide.derivedContentRefs[pageRef]) {
      push(elements, textElement(pageRef, 'footer', { x: 1152, y: 676, w: 56, h: 18 }, { align: 'right' }))
    }
    addReferenceShell(elements, deck, slide, theme, title)
    if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
    return { title, content: measurement.contentBox }
  }
  if (hasThemeCapability(theme, 'combined-title-band')) {
    const bodyIndexRef = `${slide.id}.body-navigation-index`
    if (hasEnglishTypography(theme)) {
      // Retain the source background and original logo; split its combined
      // number/title textbox so the second English line aligns with the title.
      const bodyTemplateId = deck.brandAssetId || deck.brandLogoMode === 'none' ? 'body-shell-english-unbranded' : 'body-shell-english'
      const copied = hasCopiedObjectTemplate(theme, bodyTemplateId)
      if (copied) elements.push(copiedTemplateObject(bodyTemplateId, [], { x: 0, y: 0, w: 1280, h: 96 },
        [{ slot: 'header-band', x: 0, y: 0, w: 1280, h: 96 }]))
      else elements.push({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 1280, h: 96,
        fill: theme.tokens.colors.primary, decorative: true })
      push(elements, textElement(bodyIndexRef, 'navigationIndex', { x: 48, y: 8, w: 88, h: 80 }, {
        fontFamily: 'Arial', fontSizePt: 24, bold: true, color: '#FFFFFF', align: 'left', valign: 'middle',
        insetsPt: { l: 0, t: 0, r: 0, b: 0 },
      }))
      if (title && slide.titleRef) {
        requireFits(slide, slide.titleRef, 'slideTitle', title, theme, 'English combined title', measurement.titleFontSizePt)
        push(elements, textElement(slide.titleRef, 'slideTitle', title, {
          fontFamily: 'Arial', fontSizePt: measurement.titleFontSizePt, bold: true,
          color: '#FFFFFF', valign: 'middle', allowMultiLine: true, insetsPt: { l: 0, t: 0, r: 0, b: 0 },
        }))
      }
      if (deck.brandAssetId) elements.push({ type: 'image', assetId: deck.brandAssetId, fit: 'contain', x: 1060, y: 15, w: 178, h: 52 })
      else if (!copied && deck.brandLogoMode !== 'none') addInstitutionalLogo(elements, deck, slide, theme,
        { x: 1060, y: 15, w: 178, h: 52 }, { x: 1060, y: 15, w: 52, h: 52 }, { x: 1118, y: 16, w: 120, h: 44 })
      if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
      return { title, content: measurement.contentBox }
    }
    const copiedTitleSize = title && slide.titleRef && slide.derivedContentRefs[bodyIndexRef]
      ? forumCombinedTitleFontSize(
          slide,
          slide.titleRef,
          bodyIndexRef,
          measurement.titleFontSizePt,
        )
      : Math.min(36, measurement.titleFontSizePt ?? 36)
    const bodyTemplateId = deck.brandAssetId || deck.brandLogoMode === 'none' ? 'body-shell-combined-title-unbranded' : 'body-shell-combined-title'
    if (
      title &&
      slide.titleRef &&
      slide.derivedContentRefs[bodyIndexRef] &&
      hasCopiedObjectTemplate(theme, bodyTemplateId)
    ) {
      elements.push(copiedTemplateObject(
        bodyTemplateId,
        [
          { slot: 'index', contentRef: bodyIndexRef, fontSizePt: 36, bold: true, wrap: false, autofit: 'none' },
          { slot: 'title', contentRef: slide.titleRef, box: { ...title }, fontSizePt: copiedTitleSize, bold: true, wrap: false, autofit: 'none' },
        ],
        { x: 0, y: 0, w: 1280, h: 88 },
      ))
      if (deck.brandAssetId) elements.push({ type: 'image', assetId: deck.brandAssetId, fit: 'contain', x: 1060, y: 15, w: 178, h: 52 })
      if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
      return { title, content: measurement.contentBox }
    }

    // Brand overrides and missing local source authorization use a finite
    // native rebuild while retaining the source title-band proportions.
    elements.push({
      type: 'shape', shape: 'rect', x: 0, y: 0, w: 1280, h: 82,
      fill: theme.tokens.colors.primary, decorative: true,
    })
    const fallbackTitleOverlapGroup = `${slide.id}.combined-title-band`
    if (slide.derivedContentRefs[bodyIndexRef]) {
      push(elements, textElement(bodyIndexRef, 'navigationIndex', { x: 36, y: 10, w: 112, h: 68 }, {
        align: 'center', valign: 'top', fontFamily: '思源黑体 CN Bold', fontSizePt: 36,
        bold: true, color: '#FFFFFF', insetsPt: { l: 0, t: 3.6, r: 0, b: 3.6 },
        overlapGroup: fallbackTitleOverlapGroup,
      }))
    }
    if (slide.titleRef && title) {
      const fallbackTitleBox = { ...title }
      requireFits(slide, slide.titleRef, 'slideTitle', fallbackTitleBox, theme, 'combined title band', measurement.titleFontSizePt)
      push(elements, textElement(slide.titleRef, 'slideTitle', fallbackTitleBox, {
        align: 'left', valign: 'top', allowMultiLine: false,
        fontFamily: '思源黑体 CN Bold', fontSizePt: copiedTitleSize,
        bold: true, color: '#FFFFFF', insetsPt: { l: 60, t: 3.6, r: 7.2, b: 3.6 },
        overlapGroup: fallbackTitleOverlapGroup,
      }))
    }
    if (deck.brandAssetId) {
      elements.push({
        type: 'image', assetId: deck.brandAssetId, fit: 'contain',
        x: 1060, y: 15, w: 178, h: 52,
      })
    } else if (deck.brandLogoMode !== 'none') {
      const brandRef = `${slide.id}.brand-placeholder`
      if (slide.derivedContentRefs[brandRef]) {
        push(elements, textElement(brandRef, 'bodyTitle', { x: 1030, y: 10, w: 202, h: 62 }, {
          align: 'center', valign: 'middle', fontSizePt: 18, bold: true,
          color: '#FFFFFF', insetsPt: SOURCE_DEFAULT_INSETS_PT,
        }))
      }
    }
    if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
    return { title, content: measurement.contentBox }
  }
  if (hasThemeCapability(theme, 'formal-defense')) {
    const titleChromeOffset = title
      ? Math.max(0, title.h - theme.tokens.geometry.titleZone.h)
      : 0
    elements.push({ type: 'shape', shape: 'rect', x: 48, y: 40, w: 6, h: 32, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', x: 60, y: 40, w: 6, h: 32, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', x: 72, y: 40, w: 24, h: 32, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', x: 40, y: 88 + titleChromeOffset, w: 1200, h: 2, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', x: 0, y: 700, w: 1280, h: 20, fill: theme.tokens.colors.primary, decorative: true })
    if (title && slide.titleRef) {
      requireFits(slide, slide.titleRef, 'slideTitle', title, theme, 'formal body title', measurement.titleFontSizePt)
      push(elements, textElement(slide.titleRef, 'slideTitle', title, {
        align: 'left',
        valign: layout.recipe.titleLines === 2 ? 'top' : 'middle',
        allowMultiLine: layout.recipe.titleLines === 2,
        ...(measurement.titleFontSizePt === undefined ? {} : { fontSizePt: measurement.titleFontSizePt }),
      }))
    }
    const pageRef = `${slide.id}.page-number`
    if (slide.derivedContentRefs[pageRef]) {
      push(elements, textElement(pageRef, 'footer', { x: 1152, y: 676, w: 56, h: 18 }, { align: 'right' }))
    }
    if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
    return { title, content: measurement.contentBox }
  }
  if (hasThemeCapability(theme, 'institutional-report')) {
    const reference = INSTITUTIONAL_REPORT_GEOMETRY.body
    // The purchased reference only contains short, single-line body titles,
    // so its separator is fixed at y=78. Real paper narratives frequently
    // produce a controlled two-line title. Keep the measured one-line chrome
    // pixel-faithful, but move the separator by exactly the additional title
    // height for a two-line recipe so it can never cut through the title.
    const titleChromeOffset = title
      ? Math.max(0, title.h - reference.title.h)
      : 0
    const offsetY = (box: ElementBox): ElementBox => ({
      ...box,
      y: box.y + titleChromeOffset,
    })
    const bodyIndexRef = `${slide.id}.body-navigation-index`
    const bodyTemplateId = deck.brandAssetId || deck.brandLogoMode === 'none' ? 'body-shell-unbranded' : 'body-shell'
    if (
      title && slide.titleRef && slide.derivedContentRefs[bodyIndexRef] &&
      hasCopiedObjectTemplate(theme, bodyTemplateId)
    ) {
      elements.push(copiedTemplateObject(
        bodyTemplateId,
        [
          {
            slot: 'title',
            contentRef: slide.titleRef,
            box: { ...title },
            ...(measurement.titleFontSizePt === undefined ? {} : { fontSizePt: measurement.titleFontSizePt }),
            wrap: hasEnglishTypography(theme) || layout.recipe.titleLines === 2,
            ...(hasEnglishTypography(theme) ? { fontFamily: 'Arial', bold: true, letterSpacingPt: 0, lineHeight: 104, align: 'left' as const,
              valign: 'middle' as const, autofit: 'none' as const, insetsPt: { l: 0, t: 0, r: 0, b: 0 } } : {}),
          },
          // The source 32 pt Arial Black number is fractionally wider than its
          // source box for digits such as 3 in PowerPoint 16. A measured 30 pt
          // compatibility override keeps every x.y index intact without moving
          // either copied textbox or the adjacent copied title.
          { slot: 'index', contentRef: bodyIndexRef, box: hasEnglishTypography(theme)
              ? { ...reference.index, y: title.y, h: title.h } : { ...reference.index }, fontSizePt: 30,
            ...(hasEnglishTypography(theme) ? { valign: 'middle' as const, autofit: 'none' as const, insetsPt: { l: 0, t: 0, r: 0, b: 0 } } : {}) },
        ],
        { x: 32, y: 8, w: 1216, h: Math.max(84, offsetY(reference.rule).y + offsetY(reference.rule).h - 8) },
        [{ slot: 'title-rule', ...offsetY(reference.rule) }],
      ))
      if (bodyTemplateId === 'body-shell-unbranded') addInstitutionalLogo(
        elements, deck, slide, theme, reference.logoLockup, reference.brandEmblem, reference.brandText,
      )
      if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
      return { title, content: measurement.contentBox }
    }
    elements.push({
      type: 'shape', shape: 'trapezoid', ...offsetY(reference.rulePlate),
      fill: '#FFFFFF', decorative: true,
    })
    elements.push({ type: 'shape', shape: 'line', ...offsetY(reference.ruleMuted), stroke: { color: '#A6A6A6', widthPt: 3 }, decorative: true })
    elements.push({ type: 'shape', shape: 'line', ...offsetY(reference.rulePrimary), stroke: { color: theme.tokens.colors.primary, widthPt: 3 }, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', ...reference.bottomStrip, fill: theme.tokens.colors.primary, decorative: true })
    if (title && slide.titleRef) {
      requireFits(slide, slide.titleRef, 'slideTitle', title, theme, 'institutional report body title', measurement.titleFontSizePt)
      push(elements, textElement(slide.titleRef, 'slideTitle', title, {
        align: 'left', valign: layout.recipe.titleLines === 2 ? 'top' : 'middle', fontFamily: '思源黑体 CN Heavy', bold: false,
        insetsPt: SOURCE_BODY_TITLE_INSETS_PT, allowMultiLine: layout.recipe.titleLines === 2,
        ...(measurement.titleFontSizePt === undefined ? {} : { fontSizePt: measurement.titleFontSizePt }),
        ...(hasEnglishTypography(theme) ? { fontFamily: 'Arial', bold: true, allowMultiLine: true, valign: 'middle' as const,
          insetsPt: { l: 0, t: 0, r: 0, b: 0 } } : {}),
      }))
    }
    if (slide.derivedContentRefs[bodyIndexRef]) {
      push(elements, textElement(bodyIndexRef, 'navigationIndex', reference.index, {
        align: 'left', valign: 'middle', fontFamily: 'Arial Black', fontSizePt: 32, bold: false,
        insetsPt: SOURCE_BODY_TITLE_INSETS_PT,
        color: theme.tokens.colors.primary,
        ...(hasEnglishTypography(theme) ? { fontSizePt: 26, fontFamily: 'Arial', bold: true } : {}),
      }))
    }
    addInstitutionalLogo(
      elements,
      deck,
      slide,
      theme,
      reference.logoLockup,
      reference.brandEmblem,
      reference.brandText,
    )
    if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
    return { title, content: measurement.contentBox }
  }
  if (title && slide.titleRef) {
    requireFits(slide, slide.titleRef, 'slideTitle', title, theme, 'title', measurement.titleFontSizePt)
    push(elements, textElement(slide.titleRef, 'slideTitle', title, {
      align: 'left',
      allowMultiLine: layout.recipe.titleLines === 2,
      ...(measurement.titleFontSizePt === undefined ? {} : { fontSizePt: measurement.titleFontSizePt }),
    }))
    const role = decorationRole(layout)
    const token = decorationToken(theme, role)
    const ruleY = snap(title.y + title.h + theme.tokens.geometry.titleRuleGap, theme.tokens.geometry.gridSize)
    if (token) {
      if (role !== 'figure' && layout.recipe.titleAccent !== 'rule-only') {
        elements.push({
          type: 'shape',
          shape: 'rect',
          x: title.x - 16,
          y: title.y + 8,
          w: Math.max(4, Math.min(8, token.size)),
          h: Math.max(24, title.h - 16),
          fill: token.color,
          decorative: true,
        })
      }
      elements.push({
        type: 'shape',
        shape: 'rect',
        x: title.x,
        y: ruleY,
        w: role === 'figure' ? Math.min(112, title.w) : title.w,
        h: 2,
        fill: role === 'figure' ? token.color : theme.tokens.colors.rule,
        decorative: true,
      })
    }
  }
  const pageRef = `${slide.id}.page-number`
  if (slide.derivedContentRefs[pageRef]) {
    push(elements, textElement(pageRef, 'footer', { x: 1152, y: 676, w: 56, h: 18 }, { align: 'right' }))
  }
  if (!measurement.contentBox) throw new Error(`${slide.id}: ${layout.id} did not measure a content area`)
  return { title, content: measurement.contentBox }
}

/** Emergency body pages reuse normal chrome; placeholders affect geometry only. */
export function compileDraftBodyChrome(deck: NormalizedDeckPlan, slide: NormalizedSlide, theme: ThemePack): {
  elements: PageElement[]; content: ElementBox
} {
  const layout = getBuiltinLayout('text-one')!
  const projection: NormalizedSlide = { ...slide, contentRefs: { ...slide.contentRefs }, derivedContentRefs: { ...slide.derivedContentRefs } }
  if (slide.titleRef) {
    if (projection.derivedContentRefs[slide.titleRef] !== undefined) projection.derivedContentRefs[slide.titleRef] = 'X'
    else projection.contentRefs[slide.titleRef] = 'X'
  }
  const elements: PageElement[] = []
  const { content } = addPageChrome(elements, deck, projection, layout, theme, measureLayout(projection, layout, theme))
  return { elements, content }
}

function blockRefs(block: SupportingTextBlock): { titleRef?: string; bodyRef?: string; bodyRole: TextStyleRole } {
  if (block.kind === 'reference') return { bodyRef: block.bodyRef, bodyRole: 'reference' }
  return { titleRef: block.titleRef, bodyRef: block.bodyRef, bodyRole: 'body' }
}

function addTextBlock(
  elements: PageElement[],
  slide: NormalizedSlide,
  block: SupportingTextBlock,
  box: ElementBox,
  theme: ThemePack,
): void {
  const refs = blockRefs(block)
  const gap = 8
  let cursorY = box.y
  let remaining = box.h
  if (refs.titleRef) {
    const titleRole = rendererTextRole(slide, refs.titleRef)
    const desired = Math.max(32, snapUp(estimatedTextHeight(resolveContentRef(slide, refs.titleRef), titleRole, box.w, theme), theme.tokens.geometry.gridSize))
    const titleH = Math.min(Math.max(32, desired), snapDown(Math.max(32, box.h * 0.45), theme.tokens.geometry.gridSize))
    const titleBox = { x: box.x, y: cursorY, w: box.w, h: titleH }
    requireFits(slide, refs.titleRef, titleRole, titleBox, theme, 'block title')
    push(elements, textElement(refs.titleRef, titleRole, titleBox))
    cursorY += titleH + (refs.bodyRef ? gap : 0)
    remaining -= titleH + (refs.bodyRef ? gap : 0)
  }
  if (refs.bodyRef) {
    const bodyRole = rendererTextRole(slide, refs.bodyRef)
    const bodyBox = { x: box.x, y: cursorY, w: box.w, h: Math.max(4, snapDown(remaining, theme.tokens.geometry.gridSize)) }
    requireFits(slide, refs.bodyRef, bodyRole, bodyBox, theme, 'block body')
    push(elements, textElement(refs.bodyRef, bodyRole, bodyBox))
  }
}

function addThreePointLabelRow(
  elements: PageElement[],
  slide: NormalizedSlide,
  block: SupportingTextBlock,
  frame: ElementBox,
  theme: ThemePack,
  marker?: NonNullable<SpecText['listMarker']>,
): void {
  const refs = blockRefs(block)
  if (!refs.titleRef || !refs.bodyRef) {
    throw new Error(`${slide.id}: label-row layout requires a title and body for every point`)
  }
  const grid = theme.tokens.geometry.gridSize
  const inset = snap(12, grid)
  const gap = snap(32, grid)
  const labelWidth = snapDown(frame.w * 0.36, grid)
  const rowY = frame.y + inset
  const rowH = frame.h - inset * 2
  const label = { x: frame.x, y: rowY, w: labelWidth, h: rowH }
  const body = { x: frame.x + labelWidth + gap, y: rowY, w: frame.w - labelWidth - gap, h: rowH }
  const titleRole = rendererTextRole(slide, refs.titleRef)
  const bodyRole = rendererTextRole(slide, refs.bodyRef)
  requireFits(slide, refs.titleRef, titleRole, label, theme, 'three-point row heading')
  requireFits(slide, refs.bodyRef, bodyRole, body, theme, 'three-point row explanation')
  push(elements, textElement(refs.titleRef, titleRole, label, {
    valign: 'middle', ...(marker ? { listMarker: marker } : {}),
  }))
  push(elements, textElement(refs.bodyRef, bodyRole, body, { valign: 'middle' }))
}

interface BalancedTextBlockMetrics {
  gap: number
  bodyIndent: number
  bodyWidth: number
  titleRole?: TextStyleRole
  bodyRole?: TextStyleRole
  titleH: number
  bodyH: number
  groupH: number
}

function balancedTextBlockMetrics(
  slide: NormalizedSlide,
  block: SupportingTextBlock,
  box: ElementBox,
  theme: ThemePack,
  marker?: NonNullable<SpecText['listMarker']>,
): BalancedTextBlockMetrics {
  const refs = blockRefs(block)
  const grid = theme.tokens.geometry.gridSize
  const gap = snap(16, grid)
  const bodyIndent = marker && refs.titleRef ? snap(24, grid) : 0
  const bodyWidth = Math.max(grid, box.w - bodyIndent)
  const titleRole = refs.titleRef ? rendererTextRole(slide, refs.titleRef) : undefined
  const bodyRole = refs.bodyRef ? rendererTextRole(slide, refs.bodyRef) : undefined
  const titleH = refs.titleRef
    ? Math.max(snap(44, grid), snapUp(estimatedTextHeight(resolveContentRef(slide, refs.titleRef), titleRole!, box.w, theme) + 8, grid))
    : 0
  const bodyH = refs.bodyRef
    ? Math.max(snap(32, grid), snapUp(estimatedTextHeight(
      resolveContentRef(slide, refs.bodyRef),
      bodyRole!,
      bodyWidth,
      theme,
      undefined,
      SUPPORTING_PACKED_BODY_CAPACITY_FACTOR,
    ) + 8, grid))
    : 0
  return {
    gap,
    bodyIndent,
    bodyWidth,
    titleRole,
    bodyRole,
    titleH,
    bodyH,
    groupH: titleH + bodyH + (refs.titleRef && refs.bodyRef ? gap : 0),
  }
}

function addBalancedTextBlock(
  elements: PageElement[],
  slide: NormalizedSlide,
  block: SupportingTextBlock,
  box: ElementBox,
  theme: ThemePack,
  marker?: NonNullable<SpecText['listMarker']>,
  sharedTopY?: number,
): void {
  const refs = blockRefs(block)
  const grid = theme.tokens.geometry.gridSize
  const metrics = balancedTextBlockMetrics(slide, block, box, theme, marker)
  const { gap, bodyIndent, bodyWidth, titleRole, bodyRole, titleH, bodyH, groupH } = metrics

  // Dense content remains eligible for the original full-height compiler.
  // Otherwise the measured frame controls where the semantic text group sits;
  // the renderer reuses the exact same role-aware height calculation.
  if (groupH > box.h) {
    if (marker) addListBlock(elements, slide, block, box, theme, marker)
    else addTextBlock(elements, slide, block, box, theme)
    return
  }

  const maxY = box.y + box.h - groupH
  const centeredY = snap(box.y + (box.h - groupH) / 2, grid)
  let cursorY = Math.max(box.y, Math.min(maxY, sharedTopY ?? centeredY))
  if (refs.titleRef) {
    const balancedTitleBox = { x: box.x, y: cursorY, w: box.w, h: titleH }
    requireFits(slide, refs.titleRef, titleRole!, balancedTitleBox, theme, 'balanced block title')
    push(elements, textElement(refs.titleRef, titleRole!, balancedTitleBox, {
      valign: 'middle',
      ...(marker ? { listMarker: marker } : {}),
    }))
    cursorY += titleH + (refs.bodyRef ? gap : 0)
  }
  if (refs.bodyRef) {
    const balancedBodyBox = { x: box.x + bodyIndent, y: cursorY, w: bodyWidth, h: bodyH }
    requireFits(slide, refs.bodyRef, bodyRole!, balancedBodyBox, theme, 'balanced block body')
    push(elements, textElement(refs.bodyRef, bodyRole!, balancedBodyBox, {
      valign: 'middle',
      ...(!refs.titleRef && marker ? { listMarker: marker } : {}),
    }))
  }
}

function addMedia(
  elements: PageElement[],
  block: NormalizedBlock,
  box: ElementBox,
  theme: ThemePack,
): void {
  if (block.kind === 'image') {
    // Evidence and supporting illustrations both preserve the full source
    // image; constrained layouts never crop a visual silently.
    elements.push({ type: 'image', assetId: block.assetId, fit: 'contain', ...box })
  } else if (block.kind === 'chart') {
    elements.push({ type: 'chart', blockRef: block.id, ...box })
  }
}

function addMediaCaption(
  elements: PageElement[],
  slide: NormalizedSlide,
  block: NormalizedBlock,
  box: ElementBox,
  theme: ThemePack,
): void {
  if (block.kind !== 'image' && block.kind !== 'chart') return
  const gap = snap(theme.tokens.media.captionGap, theme.tokens.geometry.gridSize)
  let y = box.y
  if (block.titleRef) {
    const titleH = Math.max(28, snapUp(estimatedTextHeight(resolveContentRef(slide, block.titleRef), 'bodyTitle', box.w, theme), theme.tokens.geometry.gridSize))
    const titleBox = { x: box.x, y, w: box.w, h: titleH }
    requireFits(slide, block.titleRef, 'bodyTitle', titleBox, theme, 'media title')
    push(elements, textElement(block.titleRef, 'bodyTitle', titleBox))
    y += titleH + (block.bodyRef ? gap : 0)
  }
  if (block.bodyRef) {
    const bodyBox = { x: box.x, y, w: box.w, h: Math.max(20, snapDown(box.y + box.h - y, theme.tokens.geometry.gridSize)) }
    requireFits(slide, block.bodyRef, 'caption', bodyBox, theme, 'media caption')
    push(elements, textElement(block.bodyRef, 'caption', bodyBox))
  }
}

function compileCover({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  const visuals = slide.blocks.filter(isVisualBlock)
  const visual = visuals[0]
  if (layout.recipe.special?.pattern === 'formal-defense-cover') {
    const reference = FORMAL_DEFENSE_REFERENCE_GEOMETRY
    elements.push({ type: 'shape', shape: 'rect', ...reference.bottomStrip, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', ...reference.cover.titleRule, fill: theme.tokens.colors.primary, decorative: true })
    const title = measurement.specialTitleBox
    const subtitle = measurement.subtitleBox
    if (!title || !subtitle) throw new Error(`${slide.id}: formal defense cover did not measure title and subtitle`)
    requireFits(slide, slide.titleRef, 'deckTitle', title, theme, 'formal cover title', measurement.specialTitleFontSizePt)
    push(elements, textElement(slide.titleRef, 'deckTitle', title, {
      align: 'center', valign: 'middle', allowMultiLine: true, letterSpacingPt: 3,
      ...(measurement.specialTitleFontSizePt === undefined ? {} : { fontSizePt: measurement.specialTitleFontSizePt }),
    }))
    if (slide.subtitleRef) {
      requireFits(slide, slide.subtitleRef, 'deckSubtitle', subtitle, theme, 'formal cover subtitle')
      push(elements, textElement(slide.subtitleRef, 'deckSubtitle', subtitle, { align: 'center', valign: 'middle', color: theme.tokens.colors.text }))
    }
    const coverBoxes = measurement.auxiliaryTextBoxes
    const institutionRef = slide.coverInfoRefs?.institutionRef
    const institutionBox = coverBoxes?.institution
    const logoBox = coverBoxes?.logoEmblem
    const logoVisual = visuals.find((block) => (
      block.id === `${slide.id}.cover-logo` || block.id === `${slide.id}.cover-logo-lockup`
    ))
    const logoFrame = logoVisual
      ? measurement.mediaFrames.find((frame) => frame.blockId === logoVisual.id)
      : undefined
    const usesLogoLockup = logoVisual?.id === `${slide.id}.cover-logo-lockup`
    const templateLockupId = !logoVisual && deck.brandLogoMode !== 'none'
      ? themeAssetId(theme, 'institution-lockup') : undefined
    const usesTemplateLockup = Boolean(templateLockupId && deck.assets[templateLockupId])
    if (logoVisual && logoFrame) {
      addMedia(elements, logoVisual, logoFrame.box, theme)
    } else if (usesTemplateLockup) {
      // An explicit institution remains editable copy beside the source
      // emblem. Without one, reproduce the complete source emblem + wordmark.
      if (institutionRef && logoBox) {
        elements.push({
          type: 'image', assetId: templateLockupId!, fit: 'contain',
          srcRect: { l: 0, t: 0, r: 0.7, b: 0 },
          ...logoBox,
        })
      } else {
        elements.push({
          type: 'image', assetId: templateLockupId!, fit: 'contain',
          ...reference.cover.logoLockup,
        })
      }
    }
    if (!usesLogoLockup && deck.brandLogoMode !== 'none' && deck.brandLogoMode !== 'upload' && institutionRef && institutionBox) {
      requireFits(slide, institutionRef, 'bodyTitle', institutionBox, theme, 'formal cover institution')
      push(elements, textElement(institutionRef, 'bodyTitle', institutionBox, {
        align: 'left', valign: 'middle', fontSizePt: 24, bold: true, color: theme.tokens.colors.primary,
      }))
    }
    const infoRows = [
      { key: 'presenter', box: coverBoxes?.presenter, iconBox: reference.cover.presenterIcon },
      { key: 'affiliation', box: coverBoxes?.supervisor, iconBox: reference.cover.supervisorIcon },
      { key: 'date', box: coverBoxes?.defenseDate, iconBox: reference.cover.defenseDateIcon },
    ] as const
    infoRows.forEach(({ key, box, iconBox }) => {
      if (!box) return
      const ref = coverCreditRef(slide.id, key)
      addCoverInfoIcon(elements, iconBox, key, theme.tokens.colors.primary, theme.tokens.colors.background)
      elements.push({ type: 'shape', shape: 'rect', x: 529, y: box.y + 7, w: 5, h: 25, fill: theme.tokens.colors.primary, decorative: true })
      requireFits(slide, ref, 'body', box, theme, 'formal cover information', 18)
      push(elements, textElement(ref, 'body', box, { valign: 'middle', fontSizePt: 18, color: theme.tokens.colors.text }))
    })
    return
  }
  if (layout.recipe.special?.pattern === 'institutional-band-cover') {
    if (slide.titleRef && hasThemeCapability(theme, 'forum-report-cover') && hasCopiedObjectTemplate(theme, 'cover-shell')) {
      const guideRef = slide.coverInfoRefs?.guideLabelRef ?? slide.subtitleRef
      const signatureBindings: SpecTemplateObject['bindings'] = [
        {
          slot: 'title', contentRef: slide.titleRef,
          fontSizePt: scaledSignatureFontSize(resolveContentRef(slide, slide.titleRef), 8, 88, 46),
          wrap: true,
        },
        ...(guideRef ? [{ slot: 'guide', contentRef: guideRef }] : []),
      ]
      if (hasEnglishTypography(theme)) {
        // The removed lower subtitle now belongs to the title's capacity budget.
        // Keep clear of the logo above and the reporter block beginning at y=428.
        const titleBox = { x: 100, y: 166, w: 1080, h: 224 }
        const guideBox = { x: 276, y: 3, w: 728, h: 39 }
        for (const binding of signatureBindings) {
          const box = binding.slot === 'title' ? titleBox : guideBox
          Object.assign(binding, { fontFamily: 'Arial', bold: binding.slot === 'title', letterSpacingPt: 0, lineHeight: 104, align: 'center' })
          Object.assign(binding, { box, fontSizePt: fitEnglishFont(resolveContentRef(slide, binding.contentRef), box,
            binding.slot === 'title' ? 40 : 16, binding.slot === 'title' ? 30 : 12, 104, 3, binding.slot === 'title'), wrap: true })
        }
      }
      elements.push(copiedTemplateObject(
        'cover-shell',
        signatureBindings,
        { x: 0, y: 0, w: 1280, h: 720 },
      ))
      addForumFixedCoverCredits(elements, slide, theme)
      if (deck.brandLogoMode === 'upload' && deck.brandAssetId) {
        elements.push({
          type: 'image', assetId: deck.brandAssetId, fit: 'contain',
          x: 1053, y: 72, w: 178, h: 58,
        })
      }
      return
    }
    if (hasEnglishTypography(theme) && hasCopiedObjectTemplate(theme, 'cover-backdrop')) {
      elements.push(copiedTemplateObject('cover-backdrop', [], { x: 0, y: 0, w: 1280, h: 720 }))
    } else addInstitutionalBandBackdrop(elements, theme)
    const title = measurement.specialTitleBox
    if (!title) throw new Error(`${slide.id}: institutional cover did not measure title`)
    const titleSize = hasEnglishTypography(theme) ? fitEnglishFont(resolveContentRef(slide, slide.titleRef!), title, 42, 30, 104, 8, true) : 60
    requireFits(slide, slide.titleRef, 'deckTitle', title, theme, 'institutional cover title', titleSize)
    push(elements, textElement(slide.titleRef, 'deckTitle', title, {
      align: 'center', valign: 'middle', allowMultiLine: true,
      fontFamily: hasEnglishTypography(theme) ? 'Arial' : '思源宋体 CN Heavy', fontSizePt: titleSize, bold: hasEnglishTypography(theme),
      color: theme.tokens.colors.inverseText, insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
    addInstitutionalGuideAndMetadata(elements, deck, slide, theme, false)
    addInstitutionalFixedCoverCredits(elements, slide, theme)
    return
  }
  const decoration = decorationToken(theme, 'cover')
  if (decoration) {
    const size = Math.max(96, Math.min(240, decoration.size))
    elements.push({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 22, h: 720, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'ellipse', x: 1200 - size, y: 72, w: size, h: size, fill: decoration.color, decorative: true })
  }
  const title = measurement.specialTitleBox
  if (!title) throw new Error(`${slide.id}: cover recipe did not measure its title`)
  requireFits(slide, slide.titleRef, 'deckTitle', title, theme, 'cover title')
  push(elements, textElement(slide.titleRef, 'deckTitle', title, { valign: 'middle', allowMultiLine: true }))
  const subtitle = measurement.subtitleBox
  if (!subtitle) throw new Error(`${slide.id}: cover recipe did not measure its subtitle`)
  requireFits(slide, slide.subtitleRef, 'deckSubtitle', subtitle, theme, 'cover subtitle')
  push(elements, textElement(slide.subtitleRef, 'deckSubtitle', subtitle))
  if (visual && measurement.mediaFrames[0]) addMedia(elements, visual, measurement.mediaFrames[0].box, theme)
}

function compileSection({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  const visual = slide.blocks.filter(isVisualBlock)[0]
  if (layout.recipe.special?.pattern === 'numbered-rail-section') {
    addFormalRailChrome(elements, theme)
    if (!measurement.specialRuleBox) throw new Error(`${slide.id}: numbered section did not measure its divider`)
    elements.push({
      type: 'shape',
      shape: 'rect',
      ...measurement.specialRuleBox,
      fill: theme.tokens.colors.primary,
      decorative: true,
    })
    const title = measurement.specialTitleBox
    const indexBox = measurement.specialIndexBox
    if (!title || !indexBox) throw new Error(`${slide.id}: numbered section did not measure its required boxes`)
    requireFits(slide, slide.titleRef, 'sectionTitle', title, theme, 'formal section title', measurement.specialTitleFontSizePt)
    push(elements, textElement(slide.titleRef, 'sectionTitle', title, {
      valign: 'middle',
      allowMultiLine: measurement.specialTitleAllowMultiLine ?? false,
      color: theme.tokens.colors.text,
      ...(measurement.specialTitleFontSizePt === undefined
        ? {}
        : { fontSizePt: measurement.specialTitleFontSizePt }),
    }))
    const subtitle = measurement.subtitleBox
    if (slide.subtitleRef && subtitle) {
      requireFits(slide, slide.subtitleRef, 'sectionSubtitle', subtitle, theme, 'formal section subtitle', 14)
      push(elements, textElement(slide.subtitleRef, 'sectionSubtitle', subtitle, {
        valign: 'middle', fontSizePt: 14,
        color: theme.tokens.colors.mutedText,
      }))
    }
    const indexRef = `${slide.id}.section-index`
    requireFits(slide, indexRef, 'sectionIndex', indexBox, theme, 'formal section index')
    const railCopyOverlapGroup = `${slide.id}.section-rail-copy`
    push(elements, textElement(indexRef, 'sectionIndex', indexBox, {
      align: 'center', valign: 'middle', overlapGroup: railCopyOverlapGroup,
    }))
    const sectionLabelRef = `${slide.id}.section-label`
    const sectionLabelBox = measurement.auxiliaryTextBoxes?.sectionLabel
    if (slide.derivedContentRefs[sectionLabelRef] && sectionLabelBox) {
      push(elements, textElement(sectionLabelRef, 'deckSubtitle', sectionLabelBox, {
        align: 'center', valign: 'middle', fontSizePt: 18, letterSpacingPt: 6,
        color: theme.tokens.colors.inverseText, overlapGroup: railCopyOverlapGroup,
        allowMultiLine: false,
      }))
    }
    const blocks = slide.blocks.filter(isSupportingTextBlock)
    const compactAgenda = blocks.length > 4
    blocks.forEach((block, index) => {
      const frame = measurement.textFrames[index]
      if (!frame) throw new Error(`${slide.id}: numbered section did not measure agenda item ${index + 1}`)
      const markerSize = compactAgenda ? 12 : 15
      elements.push({
        type: 'shape', shape: 'rect', x: compactAgenda ? 745 : 742,
        y: frame.y + (compactAgenda ? 11 : 14), w: markerSize, h: markerSize,
        fill: theme.tokens.colors.primary, decorative: true,
      })
      const ref = block.kind === 'reference' ? block.bodyRef : block.titleRef || block.bodyRef
      const agendaFontSizePt = measurement.specialAgendaFontSizePt ?? (compactAgenda ? 16 : 20)
      requireFits(slide, ref, 'body', frame, theme, 'formal section agenda', agendaFontSizePt)
      push(elements, textElement(ref, 'body', frame, {
        valign: 'middle', fontSizePt: agendaFontSizePt, color: theme.tokens.colors.text,
      }))
    })
    return
  }
  if (layout.recipe.special?.pattern === 'sidebar-agenda-section') {
    const refs = slide.navigationItemRefs ?? []
    const activeIndex = Math.max(0, Math.min(refs.length - 1, slide.navigationActiveIndex ?? 0))
    const baseTemplateId = 'section-active-' + String(activeIndex + 1).padStart(2, '0')
    const englishTemplateId = `${baseTemplateId}-english`
    let nativeTemplateId = deck.templateLanguage === 'english' && hasCopiedObjectTemplate(theme, englishTemplateId)
      ? englishTemplateId
      : baseTemplateId
    const brandOverride = Boolean(deck.brandAssetId) || deck.brandLogoMode === 'none'
    const unbrandedTemplateId = `${nativeTemplateId}-unbranded`
    if (hasEnglishTypography(theme) && brandOverride && hasCopiedObjectTemplate(theme, unbrandedTemplateId)) nativeTemplateId = unbrandedTemplateId
    const canCopyBrand = !brandOverride || (hasEnglishTypography(theme)
      && (!hasThemeCapability(theme, 'section-brand-mark') || nativeTemplateId === unbrandedTemplateId))
    if (canCopyBrand && refs.length === 5 && hasCopiedObjectTemplate(theme, nativeTemplateId)) {
      const nativeHeadingSize = hasEnglishTypography(theme) ? Math.min(20, ...refs.map((ref, index) => fitEnglishFont(
        resolveContentRef(slide, ref), hasThemeCapability(theme, 'combined-title-band')
          ? { x: 0, y: 0, w: 376, h: 58 } : measurement.textFrames[index]!, 20, 18, 100, 4, true,
      ))) : undefined
      const bindings: SpecTemplateObject['bindings'] = refs.flatMap((ref, index) => [
        { slot: 'title-' + String(index + 1).padStart(2, '0'), contentRef: ref,
          ...(hasEnglishTypography(theme) ? { fontSizePt: nativeHeadingSize, fontFamily: 'Arial', bold: true, letterSpacingPt: 0, lineHeight: 100, align: 'left' as const,
            ...(!hasThemeCapability(theme, 'combined-title-band') ? { box: measurement.textFrames[index]!, wrap: true } : {}) } : {}) },
        { slot: 'index-' + String(index + 1).padStart(2, '0'), contentRef: `${slide.id}.navigation-index-${String(index + 1).padStart(2, '0')}` },
      ])
      if (theme.localObjectTemplate?.templates[nativeTemplateId]?.bindings['navigator-heading']) {
        bindings.push({
          slot: 'navigator-heading',
          contentRef: `${slide.id}.navigator-heading${deck.templateLanguage === 'english' ? '-stacked' : ''}`,
          ...(hasEnglishTypography(theme) ? { fontSizePt: 32, fontFamily: 'Arial', bold: true, letterSpacingPt: 0, lineHeight: 116, align: 'center' as const } : {}),
        })
      }
      elements.push(copiedTemplateObject(
        nativeTemplateId,
        bindings,
        { x: 0, y: 0, w: 1280, h: 720 },
        undefined,
        hasEnglishTypography(theme) || nativeTemplateId === englishTemplateId,
      ))
      if (nativeTemplateId === englishTemplateId) {
        const reference = INSTITUTIONAL_REPORT_GEOMETRY.navigator
        addInstitutionalNavigatorHeading(elements, slide, theme, `${slide.id}.navigator-heading`, reference.heading, 'sectionTitle')
        push(elements, textElement(`${slide.id}.navigator-label`, 'deckSubtitle', reference.englishLabel, {
          align: 'distributed', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 24,
          bold: false, color: '#FFFFFF4D', textDirection: 'east-asian-vertical',
          insetsPt: SOURCE_DEFAULT_INSETS_PT,
        }))
      }
      if (brandOverride && hasThemeCapability(theme, 'section-brand-mark')) addInstitutionalLogo(
        elements, deck, slide, theme,
        { x: 1053, y: 22, w: 178, h: 52 }, { x: 1053, y: 22, w: 52, h: 52 }, { x: 1113, y: 23, w: 118, h: 44 },
      )
      return
    }
    const backdropId = brandOverride ? 'section-backdrop-unbranded' : 'section-backdrop'
    const copiedBackdrop = hasEnglishTypography(theme) && hasCopiedObjectTemplate(theme, backdropId)
    if (copiedBackdrop) {
      elements.push(copiedTemplateObject(backdropId, [{ slot: 'navigator-heading',
        contentRef: `${slide.id}.navigator-heading-stacked`, fontFamily: 'Arial', fontSizePt: 32,
        bold: true, letterSpacingPt: 0, lineHeight: 116, align: 'center',
      }], { x: 0, y: 0, w: 1280, h: 720 }))
    } else addInstitutionalNavigatorChrome(elements, theme)
    if (hasThemeCapability(theme, 'section-brand-mark') && (!copiedBackdrop || brandOverride)) {
      addInstitutionalLogo(
        elements,
        deck,
        slide,
        theme,
        { x: 1053, y: 22, w: 178, h: 52 },
        { x: 1053, y: 22, w: 52, h: 52 },
        { x: 1113, y: 23, w: 118, h: 44 },
      )
    }
    const headingRef = `${slide.id}.navigator-heading`
    const headingBox = measurement.auxiliaryTextBoxes?.navigatorHeading
    if (!copiedBackdrop && slide.derivedContentRefs[headingRef] && headingBox) {
      addInstitutionalNavigatorHeading(elements, slide, theme, headingRef, headingBox, 'sectionTitle')
    }
    const labelRef = `${slide.id}.navigator-label`
    const labelBox = measurement.auxiliaryTextBoxes?.navigatorLabel
    if (!copiedBackdrop && slide.derivedContentRefs[labelRef] && labelBox) {
      push(elements, textElement(labelRef, 'deckSubtitle', labelBox, {
        align: 'distributed', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 24,
        bold: false, color: '#FFFFFF4D', textDirection: 'east-asian-vertical',
        insetsPt: SOURCE_DEFAULT_INSETS_PT,
      }))
    }
    const indexBoxes = measurement.navigationIndexBoxes ?? []
    const frames = measurement.textFrames.map((frame) => ({ ...frame }))
    if (refs.length === 0 || indexBoxes.length !== refs.length || frames.length !== refs.length) {
      throw new Error(`${slide.id}: sidebar section requires a complete global navigation list`)
    }
    if (slide.subtitleRef && measurement.specialTitleBox) frames[activeIndex] = { ...measurement.specialTitleBox }
    addInstitutionalNavigatorRows(
      elements,
      slide,
      theme,
      refs,
      frames,
      indexBoxes,
      activeIndex,
      (index) => `${slide.id}.navigation-index-${String(index + 1).padStart(2, '0')}`,
    )
    if (slide.subtitleRef && measurement.subtitleBox) {
      requireFits(slide, slide.subtitleRef, 'sectionSubtitle', measurement.subtitleBox, theme, 'sidebar section subtitle', 12)
      push(elements, textElement(slide.subtitleRef, 'sectionSubtitle', measurement.subtitleBox, {
        align: 'left', valign: 'middle', fontFamily: '思源黑体 CN', fontSizePt: 12,
        color: theme.tokens.colors.mutedText, insetsPt: SOURCE_NAV_TITLE_INSETS_PT,
      }))
    }
    return
  }
  const decoration = decorationToken(theme, 'section')
  if (decoration) {
    const size = Math.max(144, Math.min(300, decoration.size))
    elements.push({ type: 'shape', shape: 'donut', x: 1280 - size - 28, y: 24, w: size, h: size, fill: decoration.color, decorative: true })
  }
  const title = measurement.specialTitleBox
  if (!title) throw new Error(`${slide.id}: section recipe did not measure its title`)
  requireFits(slide, slide.titleRef, 'sectionTitle', title, theme, 'section title')
  push(elements, textElement(slide.titleRef, 'sectionTitle', title, { valign: 'middle', allowMultiLine: true }))
  // Section intros frequently carry one compact paragraph from the paper. A
  // three-to-four-line zone retains presentation-sized type rather than
  // shrinking or silently clipping it.
  const subtitle = measurement.subtitleBox
  if (!subtitle) throw new Error(`${slide.id}: section recipe did not measure its subtitle`)
  requireFits(slide, slide.subtitleRef, 'sectionSubtitle', subtitle, theme, 'section subtitle')
  push(elements, textElement(slide.subtitleRef, 'sectionSubtitle', subtitle))
  if (visual && measurement.mediaFrames[0]) addMedia(elements, visual, measurement.mediaFrames[0].box, theme)
}

function compileEnd({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  if (layout.recipe.special?.pattern === 'formal-defense-end') {
    elements.push({ type: 'shape', shape: 'rect', x: 0, y: 706, w: 1280, h: 14, fill: theme.tokens.colors.primary, decorative: true })
    elements.push({ type: 'shape', shape: 'rect', x: 112, y: 380, w: 1056, h: 2, fill: theme.tokens.colors.rule, decorative: true })
    const mainRef = slide.titleRef || slide.subtitleRef
    const title = measurement.specialTitleBox
    if (!title) throw new Error(`${slide.id}: formal defense end did not measure its title`)
    requireFits(slide, mainRef, 'emphasis', title, theme, 'formal end title')
    push(elements, textElement(mainRef, 'emphasis', title, { align: 'center', valign: 'middle', allowMultiLine: true }))
    if (slide.subtitleRef && slide.subtitleRef !== mainRef) {
      const subtitle = measurement.subtitleBox
      if (!subtitle) throw new Error(`${slide.id}: formal defense end did not measure its subtitle`)
      requireFits(slide, slide.subtitleRef, 'body', subtitle, theme, 'formal end subtitle')
      push(elements, textElement(slide.subtitleRef, 'body', subtitle, { align: 'center' }))
    }
    return
  }
  if (layout.recipe.special?.pattern === 'institutional-band-end') {
    const mainRef = slide.titleRef || slide.subtitleRef
    if (hasThemeCapability(theme, 'forum-report-cover') && mainRef && hasCopiedObjectTemplate(theme, 'end-shell')) {
      elements.push(copiedTemplateObject(
        'end-shell',
        [
          {
            slot: 'title', contentRef: mainRef,
            fontSizePt: scaledSignatureFontSize(resolveContentRef(slide, mainRef), 24, 80, 52),
            wrap: true,
            ...(hasEnglishTypography(theme) ? {
              box: { x: 100, y: 200, w: 1080, h: 220 },
              fontSizePt: fitEnglishFont(resolveContentRef(slide, mainRef), { x: 100, y: 200, w: 1080, h: 220 }, 64, 32, 104, 6, true),
              fontFamily: 'Arial', bold: true, letterSpacingPt: 0, lineHeight: 104, align: 'center' as const,
            } : {}),
          },
        ],
        { x: 0, y: 0, w: 1280, h: 720 },
        undefined,
        false,
      ))
      if (deck.brandLogoMode === 'upload' && deck.brandAssetId) {
        elements.push({
          // Brand chrome intentionally overlays the full-canvas copied shell;
          // it is not paper evidence. Native image and asset coverage stay intact.
          type: 'image', assetId: deck.brandAssetId, fit: 'contain', decorative: true,
          x: 1053, y: 72, w: 178, h: 58,
        })
      }
      return
    }
    const endBindings = [
      { slot: 'title', contentRef: mainRef },
      { slot: 'guide-label', contentRef: slide.coverInfoRefs?.guideLabelRef },
      { slot: 'guide-text', contentRef: slide.coverInfoRefs?.guideTextRef ?? slide.subtitleRef },
      { slot: 'presenter', contentRef: slide.coverInfoRefs?.presenterRef },
      { slot: 'institution', contentRef: slide.coverInfoRefs?.institutionRef },
      { slot: 'supervisor', contentRef: slide.coverInfoRefs?.supervisorRef },
      { slot: 'defense-date', contentRef: slide.coverInfoRefs?.defenseDateRef },
    ]
    if (
      !hasEnglishTypography(theme) && !deck.brandAssetId && deck.brandLogoMode !== 'none' &&
      endBindings.every((binding) => Boolean(binding.contentRef)) &&
      hasCopiedObjectTemplate(theme, 'end-shell')
    ) {
      elements.push(copiedTemplateObject(
        'end-shell',
        endBindings.map((binding) => ({ slot: binding.slot, contentRef: binding.contentRef! })),
        { x: 0, y: 0, w: 1280, h: 720 },
        undefined,
        false,
      ))
      return
    }
    if (hasEnglishTypography(theme) && hasCopiedObjectTemplate(theme, 'cover-backdrop')) {
      elements.push(copiedTemplateObject('cover-backdrop', [], { x: 0, y: 0, w: 1280, h: 720 }))
    } else addInstitutionalBandBackdrop(elements, theme)
    addInstitutionalGuideAndMetadata(elements, deck, slide, theme)
    const title = measurement.specialTitleBox
    if (!title) throw new Error(`${slide.id}: institutional end did not measure its title`)
    const endTitleSize = hasEnglishTypography(theme) ? fitEnglishFont(mainRef ? resolveContentRef(slide, mainRef) : undefined, title, 64, 32, 104, 8, true) : 80
    requireFits(slide, mainRef, 'emphasis', title, theme, 'institutional end title', endTitleSize)
    push(elements, textElement(mainRef, 'emphasis', title, {
      align: 'center', valign: 'middle', allowMultiLine: true,
      fontFamily: hasEnglishTypography(theme) ? 'Arial' : '思源宋体 CN Heavy', fontSizePt: endTitleSize, bold: true,
      color: theme.tokens.colors.inverseText, insetsPt: SOURCE_DEFAULT_INSETS_PT,
    }))
    return
  }
  const decoration = decorationToken(theme, 'end')
  if (decoration) {
    const size = Math.max(96, Math.min(196, decoration.size))
    elements.push({ type: 'shape', shape: 'donut', x: 1280 - size - 52, y: 720 - size - 48, w: size, h: size, fill: decoration.color, decorative: true })
  }
  const mainRef = slide.titleRef || slide.subtitleRef
  const title = measurement.specialTitleBox
  if (!title) throw new Error(`${slide.id}: end recipe did not measure its title`)
  requireFits(slide, mainRef, 'emphasis', title, theme, 'end title')
  push(elements, textElement(mainRef, 'emphasis', title, { align: 'center', valign: 'middle', allowMultiLine: true }))
  if (slide.subtitleRef && slide.subtitleRef !== mainRef) {
    const subtitle = measurement.subtitleBox
    if (!subtitle) throw new Error(`${slide.id}: end recipe did not measure its subtitle`)
    requireFits(slide, slide.subtitleRef, 'body', subtitle, theme, 'end subtitle')
    push(elements, textElement(slide.subtitleRef, 'body', subtitle, { align: 'center' }))
  }
}

function compileContents({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  if (layout.recipe.special?.pattern === 'numbered-rail-contents') {
    addFormalRailChrome(elements, theme)
    const title = measurement.titleBox
    if (!title) throw new Error(`${slide.id}: numbered contents did not measure its title`)
    const titleFontSizePt = deck.templateLanguage === 'english' ? 36 : 72
    requireFits(slide, slide.titleRef, 'slideTitle', title, theme, 'numbered contents title', deck.templateLanguage === 'english' ? titleFontSizePt : undefined)
    push(elements, textElement(slide.titleRef, 'slideTitle', title, {
      align: 'center', valign: 'middle', fontSizePt: titleFontSizePt, bold: true, color: theme.tokens.colors.inverseText,
    }))
    if (slide.subtitleRef && measurement.subtitleBox) {
      push(elements, textElement(slide.subtitleRef, 'deckSubtitle', measurement.subtitleBox, {
        align: 'center', valign: 'middle', fontSizePt: 18, letterSpacingPt: 6,
        color: theme.tokens.colors.inverseText,
      }))
    }
    const blocks = slide.blocks.filter(isSupportingTextBlock)
    blocks.forEach((block, index) => {
      const indexBox = measurement.navigationIndexBoxes?.[index]
      const frame = measurement.textFrames[index]
      if (!indexBox || !frame) throw new Error(`${slide.id}: numbered contents did not measure item ${index + 1}`)
      const indexRef = `${block.id}.navigation-index`
      elements.push({
        type: 'shape', shape: 'parallelogram', x: indexBox.x - 7, y: indexBox.y + 70, w: 98, h: 14,
        gradient: {
          angle: 5_400_000,
          stops: [
            { pos: 0, color: theme.tokens.colors.background },
            { pos: 1, color: theme.tokens.colors.primary },
          ],
        },
        decorative: true,
      })
      requireFits(slide, indexRef, 'navigationIndex', indexBox, theme, 'navigation index')
      push(elements, textElement(indexRef, 'navigationIndex', indexBox, { align: 'center', valign: 'middle' }))
      if (block.kind === 'reference') {
        const bodyBox = { x: frame.x, y: frame.y + 11, w: frame.w, h: 55 }
        requireFits(slide, block.bodyRef, 'bodyTitle', bodyBox, theme, 'numbered contents item', 28)
        push(elements, textElement(block.bodyRef, 'bodyTitle', bodyBox, {
          valign: 'middle', fontSizePt: 28, bold: true, color: theme.tokens.colors.text,
        }))
        return
      }
      if (block.titleRef) {
        const overlapGroup = `${block.id}.contents-copy`
        const titleBox = { x: frame.x, y: frame.y + 11, w: frame.w, h: 55 }
        requireFits(slide, block.titleRef, 'bodyTitle', titleBox, theme, 'numbered contents item title', 28)
        push(elements, textElement(block.titleRef, 'bodyTitle', titleBox, {
          valign: 'middle', fontSizePt: 28, bold: true, color: theme.tokens.colors.text,
          overlapGroup,
        }))
        if (block.bodyRef) {
          const bodyBox = { x: frame.x, y: frame.y + 58, w: frame.w, h: 36 }
          requireFits(slide, block.bodyRef, 'body', bodyBox, theme, 'numbered contents item subtitle', 16)
          push(elements, textElement(block.bodyRef, 'body', bodyBox, {
            valign: 'middle', fontSizePt: 16, color: theme.tokens.colors.text,
            overlapGroup,
          }))
        }
      } else if (block.bodyRef) {
        const bodyBox = { x: frame.x, y: frame.y + 11, w: frame.w, h: 55 }
        requireFits(slide, block.bodyRef, 'bodyTitle', bodyBox, theme, 'numbered contents item', 28)
        push(elements, textElement(block.bodyRef, 'bodyTitle', bodyBox, {
          valign: 'middle', fontSizePt: 28, bold: true, color: theme.tokens.colors.text,
        }))
      }
    })
    return
  }
  if (layout.recipe.special?.pattern === 'sidebar-agenda-contents') {
    addInstitutionalNavigatorChrome(elements, theme)
    const title = measurement.titleBox
    if (!title) throw new Error(`${slide.id}: sidebar contents did not measure title`)
    if (!slide.titleRef) throw new Error(`${slide.id}: sidebar contents requires a title reference`)
    requireFits(slide, slide.titleRef, 'slideTitle', title, theme, 'sidebar contents title', 66)
    addInstitutionalNavigatorHeading(elements, slide, theme, slide.titleRef, title, 'slideTitle')
    if (slide.subtitleRef && measurement.subtitleBox) {
      requireFits(slide, slide.subtitleRef, 'deckSubtitle', measurement.subtitleBox, theme, 'sidebar contents subtitle', 24)
      push(elements, textElement(slide.subtitleRef, 'deckSubtitle', measurement.subtitleBox, {
        align: 'distributed', valign: 'middle', fontFamily: '思源黑体 CN Bold', fontSizePt: 24,
        bold: false, color: '#FFFFFF4D', textDirection: 'east-asian-vertical',
        insetsPt: SOURCE_DEFAULT_INSETS_PT,
      }))
    }
    const blocks = slide.blocks.filter(isSupportingTextBlock)
    const refs = blocks.map((block) => (
      block.kind === 'reference' ? block.bodyRef : block.titleRef || block.bodyRef
    )).filter((ref): ref is string => Boolean(ref))
    addInstitutionalNavigatorRows(
      elements,
      slide,
      theme,
      refs,
      measurement.textFrames,
      measurement.navigationIndexBoxes ?? [],
      0,
      (index) => `${blocks[index]!.id}.navigation-index`,
    )
    return
  }
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const blocks = slide.blocks.filter(isSupportingTextBlock)
  blocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure text frame ${index + 1}`)
    addTextBlock(elements, slide, block, frame, theme)
  })
}

function addSignaturePoint(
  elements: PageElement[],
  slide: NormalizedSlide,
  block: SupportingTextBlock,
  frame: ElementBox,
  theme: ThemePack,
  style: ThreePointSignatureStyle,
  index: number,
): void {
  const refs = blockRefs(block)
  if (!refs.titleRef || !refs.bodyRef) {
    throw new Error(`${slide.id}: signature three-point layout requires a title and body for every point`)
  }
  const primary = theme.tokens.colors.primary
  const secondary = theme.tokens.colors.secondary
  const surface = theme.tokens.colors.surface
  const rect = (x: number, y: number, w: number, h: number, fill: string): void => {
    elements.push({ type: 'shape', shape: 'rect', x, y, w, h, fill, decorative: true })
  }
  let inset = 0
  if (style === 'flow') {
    rect(frame.x, frame.y + frame.h - 2, frame.w, 1, secondary)
    rect(frame.x, frame.y + frame.h - 2, 66, 2, primary)
  } else if (style === 'spine') {
    inset = 32
    rect(frame.x, frame.y, frame.w, frame.h, surface)
    rect(frame.x, frame.y, 2, frame.h, primary)
    rect(frame.x, frame.y, 40, 2, primary)
  } else if (style === 'folded') {
    inset = 24
    rect(frame.x, frame.y, frame.w, frame.h, surface)
    rect(frame.x, frame.y, 6, frame.h, primary)
    rect(frame.x, frame.y + frame.h - 1, frame.w, 1, secondary)
  } else if (style === 'corners') {
    inset = 16
    rect(frame.x, frame.y, 42, 2, primary)
    rect(frame.x, frame.y, 1, 20, secondary)
    rect(frame.x + frame.w - 24, frame.y + frame.h - 1, 24, 1, secondary)
  } else if (style === 'numbered') {
    inset = 60
    rect(frame.x, frame.y + frame.h - 1, frame.w, 1, secondary)
    rect(frame.x + frame.w - 34, frame.y + frame.h - 2, 34, 2, primary)
  } else if (style === 'outline') {
    inset = 24
    elements.push({ type: 'shape', shape: 'rect', ...frame, fill: '#FFFFFF',
      stroke: { color: signaturePalette(theme).medium, widthPt: 0.9 }, decorative: true })
    rect(frame.x + 24, frame.y, 52, 2.4, primary)
  } else if (style === 'heading-rule') {
    rect(frame.x, frame.y + 52, frame.w, 1, signaturePalette(theme).medium)
    rect(frame.x, frame.y + 51, 52, 2, primary)
  } else if (style === 'opposite-corners') {
    inset = 24
    rect(frame.x, frame.y, 32, 1.7, primary)
    rect(frame.x, frame.y, 1.7, 24, primary)
    rect(frame.x + frame.w - 32, frame.y + frame.h - 1.7, 32, 1.7, primary)
    rect(frame.x + frame.w - 1.7, frame.y + frame.h - 24, 1.7, 24, primary)
  } else if (style === 'top-band') {
    inset = 24
    rect(frame.x, frame.y, frame.w, frame.h, signaturePalette(theme).tint)
    rect(frame.x + 24, frame.y, 72, 3, primary)
  }
  const x = frame.x + inset
  const width = frame.w - inset - (style === 'corners' ? 16 : 8)
  // Three peer points share typography even when their narrative roles differ.
  const titleRole = 'bodyTitle'
  const bodyRole = 'body'
  const titleBox = { x, y: frame.y + 8, w: width, h: 44 }
  const bodyBox = { x, y: frame.y + 56, w: width, h: frame.h - 56 }
  requireFits(slide, refs.titleRef, titleRole, titleBox, theme, 'signature point heading')
  requireFits(slide, refs.bodyRef, bodyRole, bodyBox, theme, 'signature point explanation')
  if (style === 'numbered') {
    const indexRef = `${slide.id}.signature-index-${index + 1}`
    slide.derivedContentRefs[indexRef] = String(index + 1).padStart(2, '0')
    const badge = { x: frame.x, y: frame.y + 8, w: 44, h: 40 }
    rect(badge.x, badge.y, badge.w, badge.h, primary)
    requireFits(slide, indexRef, 'body', badge, theme, 'signature point number', 20)
    push(elements, textElement(indexRef, 'body', badge, {
      align: 'center', valign: 'middle', fontSizePt: 20, bold: true,
      color: theme.tokens.colors.inverseText,
    }))
  }
  push(elements, textElement(refs.titleRef, titleRole, titleBox))
  push(elements, textElement(refs.bodyRef, bodyRole, bodyBox))
}

function compileTextGrid({ elements, deck, slide, theme, layout, measurement, trioOrnamentId }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const blocks = slide.blocks.filter(isSupportingTextBlock)
  if (blocks.length === 0) return

  if (layout.recipe.exactTextBlocks !== undefined && blocks.length !== layout.recipe.exactTextBlocks) {
    throw new Error(`${slide.id}: ${layout.id} requires exactly ${layout.recipe.exactTextBlocks} text blocks`)
  }
  if (layout.recipe.trioArrangement) {
    const signatureStyle = layout.recipe.trioSignatureStyle
    if (signatureStyle) {
      // A default is used only during candidate measurement or legacy direct compilation.
      // Deck rendering persists an independently selected ID on every final plan.
      const assetId = attachSignatureDecoration(deck, theme, trioOrnamentId ?? 'A')
      elements.push({
        type: 'image', assetId, fit: 'contain', x: 960, y: 178, w: 240, h: 420, decorative: true,
      })
      blocks.forEach((block, index) => {
        const frame = measurement.textFrames[index]
        if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure signature frame ${index + 1}`)
        addSignaturePoint(elements, slide, block, frame, theme, signatureStyle, index)
      })
      return
    }
    blocks.forEach((block, index) => {
      const frame = measurement.textFrames[index]
      if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure three-point frame ${index + 1}`)
      const marker = layout.recipe.listStyle
        ? { type: layout.recipe.listStyle, ...(layout.recipe.listStyle === 'number' ? { startAt: index + 1 } : {}) }
        : undefined
      if (layout.recipe.trioArrangement === 'label-rows') {
        addThreePointLabelRow(elements, slide, block, frame, theme, marker)
      } else {
        addBalancedTextBlock(elements, slide, block, frame, theme, marker)
      }
    })
    return
  }
  if (layout.recipe.blockAlignment === 'balanced') {
    if (!measurement.surfaceBand) throw new Error(`${slide.id}: ${layout.id} requires a measured surface band`)
    if (theme.tokens.decorations?.enabled !== false) {
      elements.push({
        type: 'shape',
        shape: 'rect',
        ...measurement.surfaceBand,
        fill: theme.tokens.colors.surface,
        decorative: true,
      })
    }
    const frames = blocks.map((_block, index) => measurement.textFrames[index])
    if (frames.some((frame) => !frame)) throw new Error(`${slide.id}: ${layout.id} did not measure every balanced frame`)
    const resolvedFrames = frames as ElementBox[]
    const metrics = blocks.map((block, index) => {
      const marker = layout.recipe.listStyle
        ? { type: layout.recipe.listStyle, ...(layout.recipe.listStyle === 'number' ? { startAt: index + 1 } : {}) }
        : undefined
      return balancedTextBlockMetrics(slide, block, resolvedFrames[index]!, theme, marker)
    })
    const sameRow = resolvedFrames.every((frame) =>
      frame.y === resolvedFrames[0]!.y && frame.h === resolvedFrames[0]!.h)
    const maxGroupH = Math.max(...metrics.map((item) => item.groupH))
    const sharedTopY = sameRow && maxGroupH <= Math.min(...resolvedFrames.map((frame) => frame.h))
      ? snap(resolvedFrames[0]!.y + (resolvedFrames[0]!.h - maxGroupH) / 2, theme.tokens.geometry.gridSize)
      : undefined

    blocks.forEach((block, index) => {
      const frame = measurement.textFrames[index]
      if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure balanced frame ${index + 1}`)
      const marker = layout.recipe.listStyle
        ? { type: layout.recipe.listStyle, ...(layout.recipe.listStyle === 'number' ? { startAt: index + 1 } : {}) }
        : undefined
      addBalancedTextBlock(
        elements,
        slide,
        block,
        frame,
        theme,
        marker,
        sharedTopY,
      )
    })
    return
  }
  blocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure text frame ${index + 1}`)
    addTextBlock(elements, slide, block, frame, theme)
  })
}

function addListBlock(
  elements: PageElement[],
  slide: NormalizedSlide,
  block: SupportingTextBlock,
  box: ElementBox,
  theme: ThemePack,
  marker: NonNullable<SpecText['listMarker']>,
): void {
  const refs = blockRefs(block)
  const gap = 8
  const bodyIndent = 24
  let cursorY = box.y
  let remaining = box.h
  if (refs.titleRef) {
    const titleRole = rendererTextRole(slide, refs.titleRef)
    const desired = Math.max(36, snapUp(estimatedTextHeight(resolveContentRef(slide, refs.titleRef), titleRole, box.w, theme), theme.tokens.geometry.gridSize))
    const titleH = Math.min(desired, snapDown(Math.max(40, box.h * 0.42), theme.tokens.geometry.gridSize))
    const titleBox = { x: box.x, y: cursorY, w: box.w, h: titleH }
    requireFits(slide, refs.titleRef, titleRole, titleBox, theme, 'list title')
    push(elements, textElement(refs.titleRef, titleRole, titleBox, { listMarker: marker }))
    cursorY += titleH + (refs.bodyRef ? gap : 0)
    remaining -= titleH + (refs.bodyRef ? gap : 0)
  }
  if (refs.bodyRef) {
    const bodyRole = rendererTextRole(slide, refs.bodyRef)
    const bodyBox = {
      x: refs.titleRef ? box.x + bodyIndent : box.x,
      y: cursorY,
      w: refs.titleRef ? box.w - bodyIndent : box.w,
      h: Math.max(4, snapDown(remaining, theme.tokens.geometry.gridSize)),
    }
    requireFits(slide, refs.bodyRef, bodyRole, bodyBox, theme, 'list body')
    push(elements, textElement(refs.bodyRef, bodyRole, bodyBox, refs.titleRef ? {} : { listMarker: marker }))
  }
}

function compileTextList({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const blocks = slide.blocks.filter(isSupportingTextBlock)
  if (blocks.length < (layout.constraints.textBlocks.min ?? 0) || blocks.length > layout.constraints.textBlocks.max || !layout.recipe.listStyle) {
    throw new Error(`${slide.id}: ${layout.id} requires two or three text blocks and a list style`)
  }
  const listStyle = layout.recipe.listStyle
  blocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure list frame ${index + 1}`)
    addListBlock(
      elements,
      slide,
      block,
      frame,
      theme,
      { type: listStyle, ...(listStyle === 'number' ? { startAt: index + 1 } : {}) },
    )
  })
}

function compileSupportingIllustration({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const recipe = layout.recipe.supportingIllustration
  const textBlocks = slide.blocks.filter((block) => block.kind === 'text')
  const images = slide.blocks.filter((block) => block.kind === 'image')
  const validRecipe = recipe && (
    ((recipe.variant === 'right-third' || recipe.variant === 'left-third') && recipe.textPacking === 'distributed-vertical') ||
    ((recipe.variant === 'top-band' || recipe.variant === 'bottom-band') && recipe.textPacking === 'horizontal-row')
  )
  if (
    !recipe ||
    !validRecipe ||
    recipe.mediaFit !== 'contain' ||
    textBlocks.length < 2 ||
    textBlocks.length > 3 ||
    images.length !== 1 ||
    images[0]!.visualRole !== 'supporting-illustration' ||
    images[0]!.titleRef ||
    images[0]!.bodyRef ||
    slide.blocks.some((block) => block.kind !== 'text' && block.kind !== 'image')
  ) {
    throw new Error(`${slide.id}: ${layout.id} requires two or three ordinary text blocks and exactly one unlabeled supporting illustration`)
  }

  const illustration = images[0]!
  const measured = measurement.mediaFrames.find((frame) => frame.blockId === illustration.id)
  if (!measured || measured.box.h < (layout.qa.minMediaHeight ?? 180)) {
    throw new Error(`${slide.id}: ${layout.id} did not measure a usable supporting illustration frame`)
  }
  elements.push({ type: 'image', assetId: illustration.assetId, fit: recipe.mediaFit, ...measured.box })

  const listStyle = layout.recipe.listStyle ?? 'bullet'
  const markers = textBlocks.map((_block, index) => ({
    type: listStyle,
    ...(listStyle === 'number' ? { startAt: index + 1 } : {}),
  } as NonNullable<SpecText['listMarker']>))
  const rowMetrics = recipe.textPacking === 'horizontal-row'
    ? textBlocks.map((block, index) => balancedTextBlockMetrics(
      slide,
      block,
      measurement.textFrames[index]!,
      theme,
      markers[index],
    ))
    : []
  const rowFrames = recipe.textPacking === 'horizontal-row' ? measurement.textFrames : []
  const sameRow = rowFrames.length > 0 && rowFrames.every((frame) =>
    frame.y === rowFrames[0]!.y && frame.h === rowFrames[0]!.h)
  const maxGroupH = rowMetrics.length ? Math.max(...rowMetrics.map((item) => item.groupH)) : 0
  const sharedTopY = sameRow && maxGroupH <= Math.min(...rowFrames.map((frame) => frame.h))
    ? snap(rowFrames[0]!.y + (rowFrames[0]!.h - maxGroupH) / 2, theme.tokens.geometry.gridSize)
    : undefined
  textBlocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure packed text frame ${index + 1}`)
    addBalancedTextBlock(
      elements,
      slide,
      block,
      frame,
      theme,
      markers[index],
      sharedTopY,
    )
  })
}

function compileMediaFull({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const media = slide.blocks.filter(isVisualBlock)[0]
  if (!media) throw new Error(`${slide.id}: ${layout.id} requires one media block`)
  const textBlocks = slide.blocks.filter(isSupportingTextBlock)
  const measured = measurement.mediaFrames.find((frame) => frame.blockId === media.id)
  if (!measured) throw new Error(`${slide.id}: ${layout.id} did not measure its primary visual`)
  if (measured.box.h < (layout.qa.minMediaHeight ?? 100)) {
    throw new Error(`${slide.id}: ${layout.id} leaves less than ${layout.qa.minMediaHeight ?? 100}px for the primary visual`)
  }
  if (media.titleRef && measured.headingBox) {
    requireFits(slide, media.titleRef, 'bodyTitle', measured.headingBox, theme, 'media heading')
    push(elements, textElement(media.titleRef, 'bodyTitle', measured.headingBox))
  }
  addMedia(elements, media, measured.box, theme)
  if (media.bodyRef && measured.captionBox) {
    requireFits(slide, media.bodyRef, 'caption', measured.captionBox, theme, 'media caption')
    addCaptionRule(elements, measured.captionBox, theme)
    push(elements, textElement(media.bodyRef, 'caption', measured.captionBox))
  }
  textBlocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure note frame ${index + 1}`)
    addTextBlock(elements, slide, block, frame, theme)
  })
}

function compileMediaSide({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const media = slide.blocks.filter(isVisualBlock)[0]
  if (!media) throw new Error(`${slide.id}: ${layout.id} requires one media block`)
  const textBlocks = slide.blocks.filter(isSupportingTextBlock)
  const measured = measurement.mediaFrames.find((frame) => frame.blockId === media.id)
  if (!measured) throw new Error(`${slide.id}: ${layout.id} did not measure its primary visual`)
  if (measured.box.h < (layout.qa.minMediaHeight ?? 100)) {
    throw new Error(`${slide.id}: ${layout.id} leaves less than ${layout.qa.minMediaHeight ?? 100}px for the primary visual`)
  }
  addMedia(elements, media, measured.box, theme)
  if (measured.captionBox) {
    addCaptionRule(elements, measured.captionBox, theme)
    addMediaCaption(elements, slide, media, measured.captionBox, theme)
  }
  textBlocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure text frame ${index + 1}`)
    addTextBlock(elements, slide, block, frame, theme)
  })
}

function compileMediaGrid({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const media = slide.blocks.filter(isVisualBlock)
  media.forEach((block, index) => {
    const measured = measurement.mediaFrames.find((frame) => frame.blockId === block.id)
    if (!measured) throw new Error(`${slide.id}: ${layout.id} did not measure media frame ${index + 1}`)
    if (measured.box.h < (layout.qa.minMediaHeight ?? 100)) {
      throw new Error(`${slide.id}: ${layout.id} cannot fit caption and primary visual in one grid cell`)
    }
    addMedia(elements, block, measured.box, theme)
    if (measured.captionBox) {
      addCaptionRule(elements, measured.captionBox, theme)
      addMediaCaption(elements, slide, block, measured.captionBox, theme)
    }
  })
}

function compileReferences({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const blocks = slide.blocks.filter((block) => block.kind === 'reference')
  blocks.forEach((block, index) => {
    const frame = measurement.textFrames[index]
    if (!frame) throw new Error(`${slide.id}: ${layout.id} did not measure reference frame ${index + 1}`)
    addTextBlock(elements, slide, block, frame, theme)
  })
}

function compileAcademic({ elements, deck, slide, theme, layout, measurement }: LayoutCompilerContext): void {
  addPageChrome(elements, deck, slide, layout, theme, measurement)
  const academic = measurement.academic
  if (!academic || academic.pattern !== layout.recipe.academic?.pattern) {
    throw new Error(`${slide.id}: ${layout.id} did not produce its typed academic measurement`)
  }
  for (const slot of academic.slots) {
    if (slot.kind === 'guide') {
      elements.push({
        type: 'shape',
        shape: slot.shape,
        ...slot.box,
        ...(slot.semantic
          ? {
              stroke: { color: theme.tokens.colors[slot.strokeRole ?? slot.fillRole], widthPt: 1.5 },
              ...(slot.contentContainer ? { contentContainer: true } : {}),
            }
          : { fill: theme.tokens.colors[slot.fillRole], decorative: true }),
      })
      continue
    }
    if (slot.kind === 'text') {
      requireFits(slide, slot.contentRef, slot.styleRole, slot.box, theme, 'academic text', slot.fontSizePt)
      push(elements, textElement(slot.contentRef, slot.styleRole, slot.box, {
        ...(slot.align ? { align: slot.align } : {}),
        ...(slot.valign ? { valign: slot.valign } : {}),
        ...(slot.listMarker ? { listMarker: slot.listMarker } : {}),
        ...(slot.fontSizePt === undefined ? {} : { fontSizePt: slot.fontSizePt }),
      }))
      continue
    }
    if (slot.kind === 'table') {
      const block = slide.blocks.find((candidate): candidate is TableBlock => candidate.id === slot.blockId && candidate.kind === 'table')
      if (!block) {
        throw new Error(`${slide.id}: ${layout.id} references missing academic table block ${slot.blockId}`)
      }
      const columns = block.headerRefs.length
      const nativeRows = block.cellRefs.length + 1 + Number(Boolean(block.captionRef)) + Number(Boolean(block.takeawayRef))
      if (columns < 1 || columns > TABLE_MAX_COLUMNS || nativeRows < 2 || nativeRows > TABLE_MAX_ROWS) {
        throw new Error(`${slide.id}: ${layout.id} table ${block.id} exceeds the ${TABLE_MAX_COLUMNS}-column/${TABLE_MAX_ROWS}-row native bounds`)
      }
      if (slot.box.w / columns < 72 || slot.box.h / nativeRows < 32) {
        throw new Error(`${slide.id}: ${layout.id} table ${block.id} leaves an unreadable native cell geometry`)
      }
      elements.push({ type: 'table', blockRef: block.id, ...slot.box })
      continue
    }
    const block = slide.blocks.find((candidate) => candidate.id === slot.blockId)
    if (!block || !isVisualBlock(block)) {
      throw new Error(`${slide.id}: ${layout.id} references missing academic media block ${slot.blockId}`)
    }
    if (slot.box.h < (layout.qa.minMediaHeight ?? 100)) {
      throw new Error(`${slide.id}: ${layout.id} leaves less than ${layout.qa.minMediaHeight ?? 100}px for academic media ${slot.blockId}`)
    }
    addMedia(elements, block, slot.box, theme)
  }
}

export const LAYOUT_COMPILER_REGISTRY = defineLayoutCompilerRegistry({
  cover: compileCover,
  contents: compileContents,
  section: compileSection,
  end: compileEnd,
  'text-grid': compileTextGrid,
  'text-list': compileTextList,
  'media-full': compileMediaFull,
  'media-side': compileMediaSide,
  'media-grid': compileMediaGrid,
  'supporting-illustration': compileSupportingIllustration,
  references: compileReferences,
  academic: compileAcademic,
})

export function compileConstrainedPage(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme: ThemePack,
  plan: ConstrainedPagePlanV3,
): CompiledPage {
  theme = applyEnglishTypography(theme, deck.templateLanguage)
  attachThemeAssets(deck, theme)
  const planErrors = validateConstrainedPagePlan(deck, slide, plan, {
    id: theme.manifest.id,
    version: theme.manifest.version,
  }, theme)
  if (planErrors.length) throw new Error(`${slide.id}: invalid constrained plan: ${planErrors.join('; ')}`)
  const layout = getBuiltinLayout(plan.layoutId)
  if (!layout) throw new Error(`${slide.id}: unknown constrained layout ${plan.layoutId}`)
  const peerSlide = peerTypographySlide(slide, layout, hasEnglishTypography(theme))
  const groups = peerTypographyGroups(slide, layout, hasEnglishTypography(theme))
  const headingBase = resolveTextStyle('bodyTitle', theme.style).fontSizePt
  const bodyBase = resolveTextStyle('body', theme.style).fontSizePt
  const headingFloor = Math.min(headingBase, hasEnglishTypography(theme) ? 18 : 20)
  const bodyFloor = Math.min(bodyBase, MIXED_SCRIPT_NARROW_BODY_MIN_FONT_SIZE)
  // First use the full measured frames with the theme's normal peer styles.
  // Only an actual text-capacity failure permits a finite whole-group fit.
  // Exhausting the readable floor rejects this candidate; the selector can
  // choose another layout or invoke the existing single-page content repair.
  const fontSteps = [{ heading: headingBase, body: bodyBase }]
  if (groups.length) {
    if (bodyBase > bodyFloor) fontSteps.push({ heading: headingBase, body: bodyFloor })
    for (let heading = headingBase - 1; heading >= headingFloor; heading--) {
      fontSteps.push({ heading, body: bodyFloor })
    }
  }
  const elements: PageElement[] = []
  let measurement!: LayoutMeasurement
  for (const [stepIndex, sizes] of fontSteps.entries()) {
    const fitTheme = stepIndex === 0 ? theme : {
      ...theme,
      style: { ...theme.style, typography: {
        ...theme.style.typography,
        bodyTitle: { ...theme.style.typography?.bodyTitle, fontSizePt: sizes.heading },
        body: { ...theme.style.typography?.body, fontSizePt: sizes.body },
      } },
    }
    elements.length = 0
    try {
      measurement = measureLayout(peerSlide, layout, fitTheme)
      LAYOUT_COMPILER_REGISTRY.compile(layout.recipe.kind, { elements, deck, slide: peerSlide,
        theme: fitTheme, layout, measurement,
        ...(plan.trioOrnamentId ? { trioOrnamentId: plan.trioOrnamentId } : {}),
      })
      if (slide.type !== 'content' && slide.type !== 'reference') {
        addReferenceShell(elements, deck, peerSlide, fitTheme)
      }
      applyMixedScriptNarrowBodyFit(elements, peerSlide, fitTheme)
      alignPeerTypography(elements, slide, fitTheme, layout)
      requirePeerTextFits(elements, slide, fitTheme, layout)
      break
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      const isPeerTextCapacityFailure = /requires \d+px but template provides/.test(message)
        && groups.some((group) => group.contentRefs.some((ref) => message.includes(ref)))
      const isEnglishNotesCapacityFailure = hasEnglishTypography(theme) && groups.length > 0
        && layout.recipe.kind === 'media-full' && /leaves less than \d+px for the primary visual/.test(message)
      if ((!isPeerTextCapacityFailure && !isEnglishNotesCapacityFailure) || stepIndex === fontSteps.length - 1) throw error
    }
  }
  const decorations = elements.filter((element) => (
    (element.type === 'shape' || element.type === 'image' || element.type === 'template-object') && element.decorative
  ))
  const foreground = elements.filter((element) => !(
    (element.type === 'shape' || element.type === 'image' || element.type === 'template-object') && element.decorative
  ))
  const decorativeShapeCount = decorations.filter((element) => element.type === 'shape').length
  const decorationLimit = layout.qa.decorationBudget === 'special'
    ? theme.tokens.decorations?.specialMaxShapes ?? 4
    : theme.tokens.decorations?.contentMaxShapes ?? 2
  // The approved N3 treatment has four native strokes per point rather than
  // the three shapes used by older frames. Keep this finite allowance local.
  const frameAllowance = layout.recipe.trioSignatureStyle === 'opposite-corners' ? 3 : 0
  if (decorativeShapeCount > decorationLimit + frameAllowance) {
    throw new Error(`${slide.id}: ${layout.id} creates ${decorativeShapeCount} decorative shapes, exceeding the ${decorationLimit + frameAllowance} shape limit`)
  }
  const spec = {
    version: 2 as const,
    slideId: slide.id,
    background: layout.recipe.kind === 'section'
      && layout.recipe.special?.pattern !== 'numbered-rail-section'
      && layout.recipe.special?.pattern !== 'sidebar-agenda-section'
      ? theme.style.primary
      : theme.style.background,
    elements: [...decorations, ...foreground],
  }
  const copiedTitle = elements.find((element) => element.type === 'template-object'
    && element.templateId.startsWith('agent-')
    && element.bindings.some((binding) => binding.contentRef === slide.titleRef && !binding.box))
  const title = !copiedTitle && slide.titleRef && layout.qa.titlePolicy === 'shared-zone'
    ? measurement.titleBox
    : undefined
  const errors = validateCompiledPage(deck, slide, theme, layout, spec, title)
  if (errors.length) throw new Error(`${slide.id}: constrained compiler rejected ${layout.id}: ${errors.join('; ')}`)
  return { spec, plan, ...(title ? { titleBox: title } : {}) }
}
