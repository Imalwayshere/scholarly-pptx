import { resolveContentRef, type NormalizedBlock, type NormalizedDeckPlan, type NormalizedSlide } from '../contracts.ts'
import type { LayoutFeatures } from './contracts.ts'

export type VisualBlock = Extract<NormalizedBlock, { kind: 'image' | 'chart' }>
export type SupportingTextBlock = Extract<NormalizedBlock, { kind: 'text' | 'reference' }>

function textUnits(value: string | undefined): number {
  if (!value) return 0
  return [...value].reduce((sum, char) => {
    if (/\s/.test(char)) return sum + 0.25
    if (/[\u3400-\u9fff]/.test(char)) return sum + 1
    // Latin glyphs in the bundled Source Han/Arial title fonts are materially
    // narrower than a CJK ideograph. Lowercase letters use the observed narrow
    // factor, while uppercase acronyms and digits retain extra width so titles
    // such as "WMDP / RMU / MaxEnt" are not falsely collapsed to one line.
    if (/[A-Z]/.test(char)) return sum + 0.62
    if (/[a-z]/.test(char)) return sum + 0.46
    if (/[0-9]/.test(char)) return sum + 0.55
    return sum + 0.5
  }, 0)
}

export function isVisualBlock(block: NormalizedBlock): block is VisualBlock {
  return block.kind === 'image' || block.kind === 'chart'
}

export function isSupportingTextBlock(block: NormalizedBlock): block is SupportingTextBlock {
  return block.kind === 'text' || block.kind === 'reference'
}

export function analyzeSlideFeatures(deck: NormalizedDeckPlan, slide: NormalizedSlide): LayoutFeatures {
  const title = slide.titleRef ? resolveContentRef(slide, slide.titleRef) : undefined
  const textBlocks = slide.blocks.filter(isSupportingTextBlock)
  const visualBlocks = slide.blocks.filter(isVisualBlock)
  const supportingIllustrationCount = visualBlocks.filter(
    (block) => block.kind === 'image' && block.visualRole === 'supporting-illustration',
  ).length
  const allText = slide.sectionNavigationOnly
    ? [...new Set([...slide.requiredContentRefs, ...(slide.navigationItemRefs ?? [])])]
        .map((ref) => resolveContentRef(slide, ref))
        .filter((value): value is string => Boolean(value))
    : Object.values(slide.contentRefs)
  const hasCaption = visualBlocks.some((block) => Boolean(block.bodyRef))
  const blockKindCounts: Record<string, number> = {}
  const presentationRoleCounts: Record<string, number> = {}
  for (const block of slide.blocks) {
    blockKindCounts[block.kind] = (blockKindCounts[block.kind] ?? 0) + 1
    const role = 'presentationRole' in block ? block.presentationRole : undefined
    if (role) presentationRoleCounts[role] = (presentationRoleCounts[role] ?? 0) + 1
  }
  const tableBlocks = slide.blocks.filter((block) => block.kind === 'table')
  const tableNativeRows = tableBlocks.map((block) =>
    block.cellRefs.length + 1 + Number(Boolean(block.captionRef)) + Number(Boolean(block.takeawayRef)))
  const hasAddressedHighlight = (block: (typeof tableBlocks)[number]) => Boolean(
    block.highlight && (
      (block.highlight.rows?.length ?? 0) > 0 ||
      (block.highlight.columns?.length ?? 0) > 0 ||
      (block.highlight.cells?.length ?? 0) > 0
    ),
  )
  return {
    slideType: slide.type,
    titleUnits: textUnits(title),
    textBlockCount: textBlocks.length,
    visualCount: visualBlocks.length,
    chartCount: visualBlocks.filter((block) => block.kind === 'chart').length,
    totalTextUnits: allText.reduce((sum, value) => sum + textUnits(value), 0),
    hasCaption,
    language: deck.language,
    blockKindCounts,
    presentationRoleCounts,
    metricCount: blockKindCounts.metric ?? 0,
    tableCount: tableBlocks.length,
    tableColumnCount: Math.max(0, ...tableBlocks.map((block) => block.headerRefs.length)),
    tableNativeRowCount: Math.max(0, ...tableNativeRows),
    tableTakeawayCount: tableBlocks.filter((block) => Boolean(block.takeawayRef)).length,
    tableHighlightCount: tableBlocks.filter(hasAddressedHighlight).length,
    supportingIllustrationCount,
  }
}

export function weightedTextUnits(value: string | undefined): number {
  return textUnits(value)
}
