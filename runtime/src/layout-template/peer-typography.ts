import type { DeckStyle, NormalizedSlide, PageSpecV2, SpecText } from '../contracts.ts'
import { resolveTextStyle } from '../style.ts'
import type { LayoutDefinition } from './contracts.ts'

export interface PeerTypographyGroup {
  id: 'headings' | 'explanations'
  styleRole: 'bodyTitle' | 'body'
  contentRefs: string[]
}

/** Generic parallel text compositions share visual levels across themes.
 * Academic evidence, metric, quotation and synthesis recipes retain their
 * deliberate hierarchy. Source presentation roles remain unchanged.
 */
export function peerTypographyGroups(slide: NormalizedSlide, layout: LayoutDefinition, parallelEvidence = false): PeerTypographyGroup[] {
  const kinds = ['text-grid', 'text-list', 'supporting-illustration', ...(parallelEvidence ? ['media-side', 'media-full', 'media-grid'] : [])]
  if (slide.type !== 'content' || !kinds.includes(layout.recipe.kind)) return []
  const points = slide.blocks.filter((block) => block.kind === 'text')
  if (points.length < 2 || points.some((block) => !block.titleRef || !block.bodyRef)) return []
  return [
    { id: 'headings', styleRole: 'bodyTitle', contentRefs: points.map((block) => block.titleRef!) },
    { id: 'explanations', styleRole: 'body', contentRefs: points.map((block) => block.bodyRef!) },
  ]
}

/** A renderer-local projection makes measurement and compilation use the
 * same peer roles; the persisted SlidePlan and its semantic roles are intact.
 */
export function peerTypographySlide(slide: NormalizedSlide, layout: LayoutDefinition, parallelEvidence = false): NormalizedSlide {
  if (!peerTypographyGroups(slide, layout, parallelEvidence).length) return slide
  return { ...slide, blocks: slide.blocks.map((block) => (
    block.kind === 'text' ? {
      ...block, presentationRole: 'body' as const,
      // Inline emphasis remains available inside otherwise uniform peers.
      ...(block.emphasis ? { emphasis: block.emphasis.filter((item) => item.kind === 'inline') } : {}),
    } : block
  )) }
}

export function peerFontSizeDifferences(
  page: PageSpecV2,
  groups: readonly PeerTypographyGroup[],
  style: DeckStyle,
): { group: PeerTypographyGroup; minimumPt: number; maximumPt: number; sizes: number[]; elementIndex: number }[] {
  return groups.flatMap((group) => {
    const refs = new Set(group.contentRefs)
    const texts = page.elements.flatMap((element, index) => (
      element.type === 'text' && refs.has(element.contentRef) ? [{ element, index }] : []
    ))
    const sizes = texts.map(({ element }) => resolveTextStyle(element.styleRole, style, {
      ...(element.fontSizePt === undefined ? {} : { fontSizePt: element.fontSizePt }),
    }).fontSizePt)
    const minimumPt = Math.min(...sizes)
    const maximumPt = Math.max(...sizes)
    return sizes.length >= 2 && maximumPt - minimumPt > 0.01
      ? [{ group, minimumPt, maximumPt, sizes, elementIndex: texts[0]!.index }]
      : []
  })
}

export function peerTextElements(page: { elements: PageSpecV2['elements'] }, group: PeerTypographyGroup): SpecText[] {
  const refs = new Set(group.contentRefs)
  return page.elements.filter((element): element is SpecText => element.type === 'text' && refs.has(element.contentRef))
}
