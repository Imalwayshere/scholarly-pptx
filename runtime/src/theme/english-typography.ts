import type { ElementBox, TextStyleRole, TypographyOverride } from '../contracts.ts'
import { weightedTextUnits } from '../layout-template/features.ts'
import { resolveTextStyle } from '../style.ts'
import type { ThemePack } from './contracts.ts'

/** English fitting is deliberately limited to the two institutional families. */
export function hasEnglishTypography(theme: ThemePack | undefined): boolean {
  return theme?.templateLanguage === 'english'
    && Boolean(theme.manifest.capabilities?.includes('institutional-report'))
}

export function applyEnglishTypography(theme: ThemePack, language?: 'chinese' | 'english'): ThemePack {
  if (language !== 'english' || !theme.manifest.capabilities?.includes('institutional-report') || hasEnglishTypography(theme)) return theme
  const combined = theme.manifest.capabilities.includes('combined-title-band')
  const overrides: Partial<Record<TextStyleRole, TypographyOverride>> = {
    deckTitle: { fontFamily: 'Arial', fontSizePt: combined ? 44 : 46, bold: true, lineHeight: 104 },
    deckSubtitle: { fontFamily: 'Arial', fontSizePt: 18, lineHeight: 108 },
    slideTitle: { fontFamily: 'Arial', fontSizePt: 26, bold: true, lineHeight: 104 },
    sectionTitle: { fontFamily: 'Arial', fontSizePt: 22, bold: true, lineHeight: 104 },
    bodyTitle: { fontFamily: 'Arial', fontSizePt: 20, bold: true, lineHeight: 108 },
    body: { fontFamily: 'Arial', fontSizePt: 17, lineHeight: 112 },
    caption: { fontFamily: 'Arial', fontSizePt: 12, lineHeight: 108 },
    reference: { fontFamily: 'Arial', fontSizePt: 14, lineHeight: 110 },
    metricLabel: { fontFamily: 'Arial' },
    emphasis: { fontFamily: 'Arial', fontSizePt: 64, bold: true, lineHeight: 104 },
  }
  const typography = { ...theme.tokens.typography }
  for (const [role, override] of Object.entries(overrides)) {
    typography[role as TextStyleRole] = { ...typography[role as TextStyleRole], ...override }
  }
  // Reserve two lines without letting the generic two-line recipe double the
  // header again. Original logo anchors, background art and footer stay fixed.
  const titleZone = combined
    ? { x: 144, y: 8, w: 884, h: 80 }
    : { x: 147, y: 8, w: 860, h: 80 }
  return { ...theme, templateLanguage: 'english',
    tokens: { ...theme.tokens, typography, geometry: { ...theme.tokens.geometry, titleZone } },
    style: { ...theme.style, fontFamily: 'Arial', typography },
  }
}

// Arial advances in em, ASCII U+0020..U+007E. These are numeric metrics, not
// bundled font files. A bold heading is materially wider than regular copy;
// a generic "Latin character = 0.46 em" budget underestimates it.
const ARIAL_ADVANCES = {
  regular: [0.278,0.278,0.355,0.556,0.556,0.889,0.667,0.191,0.333,0.333,0.389,0.584,0.278,0.333,0.278,0.278,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.278,0.278,0.584,0.584,0.584,0.556,1.015,0.667,0.667,0.722,0.722,0.667,0.611,0.778,0.722,0.278,0.5,0.667,0.556,0.833,0.722,0.778,0.667,0.778,0.722,0.667,0.611,0.722,0.667,0.944,0.667,0.667,0.611,0.278,0.278,0.278,0.469,0.556,0.333,0.556,0.556,0.5,0.556,0.556,0.278,0.556,0.556,0.222,0.222,0.5,0.222,0.833,0.556,0.556,0.556,0.556,0.333,0.5,0.278,0.556,0.5,0.722,0.5,0.5,0.5,0.334,0.26,0.334,0.584],
  bold: [0.278,0.333,0.474,0.556,0.556,0.889,0.722,0.238,0.333,0.333,0.389,0.584,0.278,0.333,0.278,0.278,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.556,0.333,0.333,0.584,0.584,0.584,0.611,0.975,0.722,0.722,0.722,0.722,0.667,0.611,0.778,0.722,0.278,0.556,0.722,0.611,0.833,0.722,0.778,0.667,0.778,0.722,0.667,0.611,0.722,0.667,0.944,0.667,0.667,0.611,0.333,0.278,0.333,0.584,0.556,0.333,0.556,0.611,0.556,0.611,0.556,0.333,0.611,0.611,0.278,0.278,0.556,0.278,0.889,0.611,0.611,0.611,0.611,0.389,0.556,0.333,0.611,0.556,0.778,0.556,0.556,0.5,0.389,0.28,0.389,0.584],
}

/** Word boundaries and real regular/bold advances determine English wraps. */
export function englishTextLines(value: string, width: number, fontSizePt: number, bold = false): number {
  const capacity = Math.max(0.1, width / (fontSizePt * 96 / 72 * 1.025))
  const advances = bold ? ARIAL_ADVANCES.bold : ARIAL_ADVANCES.regular
  let lines = 0
  for (const paragraph of value.split(/\r\n|\r|\n/)) {
    let used = 0
    let count = 1
    for (const word of paragraph.match(/\S+|[ \t]+/g) ?? []) {
      const units = [...word].reduce((sum, char) => sum + (advances[char.codePointAt(0)! - 32] ?? weightedTextUnits(char)), 0)
      if (/^\s+$/.test(word)) { used += units; continue }
      if (used > 0 && used + units > capacity) { count++; used = 0 }
      // Very long URLs/identifiers can wrap inside the word in PowerPoint.
      const whole = Math.max(0, Math.ceil(units / capacity) - 1)
      count += whole
      used += units - whole * capacity
    }
    lines += count
  }
  return Math.max(1, lines)
}

export function englishTextHeight(value: string | undefined, width: number, fontSizePt: number, lineHeight = 108, paragraphAfterPt = 0, bold = false): number {
  if (!value) return 0
  return Math.ceil(englishTextLines(value, width, fontSizePt, bold) * fontSizePt * 96 / 72 * 1.18 * Math.max(1, lineHeight / 100)
    + value.split(/\r\n|\r|\n/).length * paragraphAfterPt * 96 / 72 + 4)
}

export function fitEnglishFont(value: string | undefined, box: ElementBox, maximum: number, minimum: number, lineHeight = 108, inset = 0, bold = false): number {
  let size = maximum
  while (size > minimum && englishTextHeight(value, box.w - inset * 2, size, lineHeight, 0, bold) > box.h - inset * 2) size--
  return size
}

export function englishRoleHeight(value: string | undefined, role: TextStyleRole, width: number, theme: ThemePack, size?: number): number {
  const style = resolveTextStyle(role, theme.style)
  if (role === 'slideTitle' && (size ?? style.fontSizePt) <= 26) {
    return englishSlideTitleHeight(value, width, size ?? style.fontSizePt)
  }
  return englishTextHeight(value, width, size ?? style.fontSizePt, style.lineHeight, style.paragraphAfterPt, style.bold)
}

/** Compact Arial heading frames use explicit 104% leading and zero vertical insets.
 * Do not apply the conservative body-copy 18% reserve again to this fixed header. */
export function englishSlideTitleHeight(value: string | undefined, width: number, size: number): number {
  return value ? Math.ceil(englishTextLines(value, width, size, true) * size * 96 / 72 * 1.04 + 4) : 0
}

/** Two deliberate tiers, not a different heading size for each page. */
export function fitEnglishSlideTitle(value: string | undefined, box: ElementBox, base = 26): { fontSizePt: number; fits: boolean } {
  const compact = Math.min(base, 24)
  for (const fontSizePt of [base, compact]) {
    if (englishSlideTitleHeight(value, box.w, fontSizePt) <= box.h) return { fontSizePt, fits: true }
  }
  return { fontSizePt: compact, fits: false }
}
