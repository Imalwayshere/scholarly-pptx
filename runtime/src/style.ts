import type { DeckStyle, NormalizedSlide, TextStyleRole, TypographyOverride } from './contracts.ts'

export const DEFAULT_ACADEMIC_STYLE: DeckStyle = {
  name: 'academic-navy-teal',
  background: '#F5F7FA',
  surface: '#FFFFFF',
  primary: '#153E66',
  secondary: '#0E9488',
  text: '#14202B',
  mutedText: '#586978',
  fontFamily: 'Microsoft YaHei',
}

export interface ResolvedTextStyle {
  fontSizePt: number
  bold: boolean
  color: string
  fontFamily: string
  lineHeight: number
  paragraphAfterPt: number
}

function emphasisRole(slide: NormalizedSlide, contentRef: string): TextStyleRole | undefined {
  for (const block of slide.blocks) {
    if (!('emphasis' in block) || !block.emphasis) continue
    const emphasis = block.emphasis.find((spec) => spec.kind !== 'inline' && spec.targetRef === contentRef)
    if (!emphasis || emphasis.kind === 'inline') continue
    if (emphasis.kind === 'statement') return 'claim'
    if (emphasis.kind === 'callout') return 'callout'
    return 'metricValue'
  }
  return undefined
}

/**
 * Map source content to a renderer-owned semantic role.
 *
 * The layout model is allowed to position text boxes, but it must not be able
 * to turn a figure caption into a display title or a light-surface block title
 * into white section text. SlidePlan already contains enough semantics for the
 * renderer to make this decision deterministically.
 */
export function rendererTextRole(slide: NormalizedSlide, contentRef: string): TextStyleRole {
  if (/(?:^|[._-])section-index$/i.test(contentRef)) return 'sectionIndex'
  if (/(?:^|[._-])navigation-index$/i.test(contentRef)) return 'navigationIndex'
  if (/(?:^|[._-])(page(?:[._-]?number)?|footer)$/i.test(contentRef)) return 'footer'

  if (contentRef === slide.titleRef) {
    if (slide.type === 'cover') return 'deckTitle'
    if (slide.type === 'section') return 'sectionTitle'
    if (slide.type === 'end') return 'emphasis'
    return 'slideTitle'
  }

  if (contentRef === slide.subtitleRef) {
    if (slide.type === 'cover') return 'deckSubtitle'
    if (slide.type === 'section') return 'sectionSubtitle'
    if (slide.type === 'end' && !slide.titleRef) return 'emphasis'
    return 'body'
  }

  const explicitEmphasisRole = emphasisRole(slide, contentRef)
  if (explicitEmphasisRole) return explicitEmphasisRole

  for (const block of slide.blocks) {
    if (block.kind === 'metric') {
      if (block.valueRef === contentRef) return 'metricValue'
      if (block.unitRef === contentRef || block.labelRef === contentRef || block.comparisonRef === contentRef) {
        return 'metricLabel'
      }
      if (block.contextRef === contentRef) return 'body'
      continue
    }
    if (block.kind === 'text' && (block.titleRef === contentRef || block.bodyRef === contentRef)) {
      const primaryRef = block.titleRef || block.bodyRef
      if (block.presentationRole === 'statement' && primaryRef === contentRef) return 'claim'
      if (block.presentationRole === 'callout' && primaryRef === contentRef) return 'callout'
      if (block.presentationRole === 'quote' && block.bodyRef === contentRef) return 'quote'
      if (block.presentationRole === 'limitation' && block.bodyRef === contentRef) return 'limitation'
    }
    if ('titleRef' in block && block.titleRef === contentRef) return 'bodyTitle'
    if ('bodyRef' in block && block.bodyRef === contentRef) {
      if (block.kind === 'image' || block.kind === 'chart') return 'caption'
      if (block.kind === 'reference') return 'reference'
      if (slide.type === 'contents') return 'titleRef' in block && block.titleRef ? 'body' : 'bodyTitle'
      return 'body'
    }
  }

  return slide.type === 'contents' ? 'bodyTitle' : 'body'
}

export function resolveTextStyle(
  role: TextStyleRole,
  deckStyle: DeckStyle,
  override?: TypographyOverride,
): ResolvedTextStyle {
  const defaults: Record<TextStyleRole, Omit<ResolvedTextStyle, 'fontFamily'>> = {
    deckTitle: { fontSizePt: 54, bold: true, color: deckStyle.text, lineHeight: 100, paragraphAfterPt: 0 },
    deckSubtitle: { fontSizePt: 24, bold: false, color: deckStyle.mutedText, lineHeight: 110, paragraphAfterPt: 0 },
    slideTitle: { fontSizePt: 38, bold: true, color: deckStyle.text, lineHeight: 100, paragraphAfterPt: 0 },
    sectionTitle: { fontSizePt: 44, bold: true, color: '#FFFFFF', lineHeight: 100, paragraphAfterPt: 0 },
    sectionSubtitle: { fontSizePt: 22, bold: false, color: '#E5EEF5', lineHeight: 110, paragraphAfterPt: 0 },
    bodyTitle: { fontSizePt: 24, bold: true, color: deckStyle.primary, lineHeight: 110, paragraphAfterPt: 0 },
    body: { fontSizePt: 17, bold: false, color: deckStyle.text, lineHeight: 110, paragraphAfterPt: 4 },
    caption: { fontSizePt: 12, bold: false, color: deckStyle.mutedText, lineHeight: 110, paragraphAfterPt: 0 },
    reference: { fontSizePt: 14, bold: false, color: deckStyle.text, lineHeight: 110, paragraphAfterPt: 2 },
    footer: { fontSizePt: 10, bold: false, color: deckStyle.mutedText, lineHeight: 100, paragraphAfterPt: 0 },
    emphasis: { fontSizePt: 32, bold: true, color: deckStyle.primary, lineHeight: 100, paragraphAfterPt: 0 },
    claim: { fontSizePt: 32, bold: true, color: deckStyle.primary, lineHeight: 105, paragraphAfterPt: 0 },
    metricValue: { fontSizePt: 64, bold: true, color: deckStyle.secondary, lineHeight: 90, paragraphAfterPt: 0 },
    metricLabel: { fontSizePt: 20, bold: true, color: deckStyle.mutedText, lineHeight: 105, paragraphAfterPt: 0 },
    navigationIndex: { fontSizePt: 28, bold: true, color: deckStyle.primary, lineHeight: 100, paragraphAfterPt: 0 },
    sectionIndex: { fontSizePt: 96, bold: true, color: '#FFFFFF', lineHeight: 90, paragraphAfterPt: 0 },
    callout: { fontSizePt: 24, bold: true, color: deckStyle.primary, lineHeight: 105, paragraphAfterPt: 0 },
    quote: { fontSizePt: 24, bold: false, color: deckStyle.text, lineHeight: 115, paragraphAfterPt: 0 },
    limitation: { fontSizePt: 18, bold: true, color: deckStyle.mutedText, lineHeight: 110, paragraphAfterPt: 0 },
  }
  const base = defaults[role]
  const themeOverride = deckStyle.typography?.[role]
  return {
    ...base,
    fontFamily: themeOverride?.fontFamily || deckStyle.fontFamily,
    ...(themeOverride?.fontSizePt !== undefined ? { fontSizePt: themeOverride.fontSizePt } : {}),
    ...(themeOverride?.bold !== undefined ? { bold: themeOverride.bold } : {}),
    ...(themeOverride?.color ? { color: themeOverride.color } : {}),
    ...(themeOverride?.lineHeight !== undefined ? { lineHeight: themeOverride.lineHeight } : {}),
    ...(themeOverride?.paragraphAfterPt !== undefined ? { paragraphAfterPt: themeOverride.paragraphAfterPt } : {}),
    ...(override?.fontFamily ? { fontFamily: override.fontFamily } : {}),
    ...(override?.fontSizePt !== undefined ? { fontSizePt: override.fontSizePt } : {}),
    ...(override?.bold !== undefined ? { bold: override.bold } : {}),
    ...(override?.color ? { color: override.color } : {}),
    ...(override?.lineHeight !== undefined ? { lineHeight: override.lineHeight } : {}),
    ...(override?.paragraphAfterPt !== undefined ? { paragraphAfterPt: override.paragraphAfterPt } : {}),
  }
}
