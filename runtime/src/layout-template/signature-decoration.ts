import { createHash } from 'node:crypto'
import type { NormalizedDeckPlan } from '../contracts.ts'
import type { ThemePack } from '../theme/contracts.ts'
import type { LayoutRecipe } from './contracts.ts'
import { THREE_POINT_ORNAMENTS, type ThreePointOrnamentId } from './signature-ornaments.ts'

export type ThreePointSignatureStyle = NonNullable<LayoutRecipe['trioSignatureStyle']>

/** One hue with consistent opaque light/mid/dark planes, matching the approved geometry. */
export function signaturePalette(theme: ThemePack) {
  const primary = theme.tokens.colors.primary
  const lighten = (white: number): string => '#' + [1, 3, 5].map((offset) => {
    const channel = Number.parseInt(primary.slice(offset, offset + 2), 16)
    return Math.round(channel * (1 - white) + 255 * white).toString(16).padStart(2, '0')
  }).join('')
  return { primary, medium: lighten(0.60), light: lighten(0.90), solid: lighten(0.30), tint: lighten(0.945) }
}

export function signatureSvg(ornamentId: ThreePointOrnamentId, theme: ThemePack): string {
  const ornament = THREE_POINT_ORNAMENTS.find(({ id }) => id === ornamentId)
  if (!ornament) throw new Error('Unknown three-point ornament: ' + ornamentId)
  const colors = signaturePalette(theme)
  const art = ornament.art.replaceAll('__PRIMARY__', colors.primary)
    .replaceAll('__MEDIUM__', colors.medium).replaceAll('__LIGHT__', colors.light)
    .replaceAll('__SOLID_MID__', colors.solid)
  return '<svg xmlns="http://www.w3.org/2000/svg" width="240" height="420" viewBox="0 0 240 420">' + art + '</svg>'
}

/** Approved SVG uses the existing image path; all text and frame elements remain native. */
export function attachSignatureDecoration(
  deck: NormalizedDeckPlan,
  theme: ThemePack,
  ornamentId: ThreePointOrnamentId,
): string {
  const svg = signatureSvg(ornamentId, theme)
  const bytes = Buffer.from(svg, 'utf8')
  const sha256 = createHash('sha256').update(bytes).digest('hex')
  const id = 'renderer-three-ornament-' + theme.manifest.id + '-' + (theme.color ?? 'default') + '-' + ornamentId + '-' + sha256.slice(0, 12)
  if (deck.assets[id]) return id
  deck.assets[id] = {
    id,
    src: 'data:image/svg+xml;base64,' + bytes.toString('base64'),
    width: 240,
    height: 420,
    mime: 'image/svg+xml',
    sha256,
    origin: 'brand',
    alt: 'Abstract academic ornament ' + ornamentId,
    sourceSlideId: 'theme:' + theme.manifest.id,
  }
  return id
}
