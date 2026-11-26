import { getSlideBlock, type ElementBox, type NormalizedDeckPlan, type NormalizedSlide, type PageElement, type PageSpecV2 } from '../contracts.ts'
import { validatePageSpec } from '../layout/validate.ts'
import type { ThemePack } from '../theme/contracts.ts'
import type { LayoutTemplate } from './contracts.ts'
import { peerFontSizeDifferences, peerTypographyGroups } from './peer-typography.ts'
import { hasEnglishTypography } from '../theme/english-typography.ts'

function inside(box: ElementBox, area: ElementBox): boolean {
  return box.x >= area.x && box.y >= area.y && box.x + box.w <= area.x + area.w && box.y + box.h <= area.y + area.h
}

function isFooter(element: PageElement): boolean {
  return element.type === 'text' && /(?:^|[._-])(page(?:[._-]?number)?|footer)$/i.test(element.contentRef)
}

function snapped(value: number, grid: number): boolean {
  return Math.abs(value / grid - Math.round(value / grid)) < 0.001
}

export function validateCompiledPage(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme: ThemePack,
  layout: LayoutTemplate,
  spec: PageSpecV2,
  expectedTitleBox?: ElementBox,
): string[] {
  const errors: string[] = []
  const pageValidation = validatePageSpec(deck, slide, spec, theme.style)
  errors.push(...pageValidation.errors)
  errors.push(...pageValidation.warnings.map((warning) => `non-decorative overlap: ${warning}`))
  for (const mismatch of peerFontSizeDifferences(spec, peerTypographyGroups(slide, layout, hasEnglishTypography(theme)), theme.style)) {
    errors.push(`peer ${mismatch.group.id} have inconsistent font sizes: ${mismatch.sizes.join(', ')}pt`)
  }
  const title = slide.titleRef ? spec.elements.find((element) => (
    (element.type === 'text' && element.contentRef === slide.titleRef) ||
    (element.type === 'template-object' && element.bindings.some((binding) => binding.contentRef === slide.titleRef))
  )) : undefined
  if (expectedTitleBox) {
    const titleBox = title?.type === 'template-object'
      ? title.bindings.find((binding) => binding.contentRef === slide.titleRef)?.box
      : title
    if (!titleBox) errors.push('expected title element is missing')
    else if (titleBox.x !== expectedTitleBox.x || titleBox.y !== expectedTitleBox.y || titleBox.w !== expectedTitleBox.w || titleBox.h !== expectedTitleBox.h) {
      errors.push('title box does not match the layout title zone')
    }
  }
  const safeArea = theme.tokens.geometry.safeArea
  // Reference-derived special pages use measured integer-pixel anchors rather
  // than the generic 4px body grid. Body layouts keep the normal grid contract.
  const grid = layout.recipe.special ? 1 : theme.tokens.geometry.gridSize
  for (const element of spec.elements) {
    if ((element.type === 'shape' || element.type === 'image' || element.type === 'template-object') && element.decorative) continue
    if (element.type === 'template-object' && layout.recipe.special) continue
    if (isFooter(element)) continue
    if (!inside(element, safeArea)) errors.push(`element ${element.type} is outside theme safeArea`)
    for (const value of [element.x, element.y, element.w, element.h]) {
      if (!snapped(value, grid)) errors.push(`element ${element.type} at ${element.x},${element.y},${element.w},${element.h} is not snapped to ${grid}px grid`)
    }
  }
  if (!hasEnglishTypography(theme) && layout.recipe.titleLines === 1 && title?.type === 'text' && title.allowMultiLine) errors.push('single-line layout enables title wrapping')
  const tableRecipe = layout.recipe.academic?.table
  if (tableRecipe) {
    const tables = spec.elements.filter((element) => element.type === 'table')
    if (tables.length !== 1) errors.push('academic table recipe must emit exactly one native table element')
    const element = tables[0]
    const block = element ? getSlideBlock(slide, element.blockRef) : undefined
    if (element && block?.kind !== 'table') errors.push(`academic table recipe references a non-table block: ${element.blockRef}`)
    if (block?.kind === 'table') {
      const nativeRows = block.cellRefs.length + 1 + Number(Boolean(block.captionRef)) + Number(Boolean(block.takeawayRef))
      if (block.headerRefs.length > tableRecipe.maxColumns || nativeRows > tableRecipe.maxRows) {
        errors.push(`academic table exceeds ${tableRecipe.maxColumns} columns or ${tableRecipe.maxRows} native rows`)
      }
      if (tableRecipe.takeawayPlacement && !block.takeawayRef) errors.push('academic takeaway recipe requires a stable takeawayRef')
      const hasHighlight = Boolean(
        (block.highlight?.rows?.length ?? 0) > 0 ||
        (block.highlight?.columns?.length ?? 0) > 0 ||
        (block.highlight?.cells?.length ?? 0) > 0,
      )
      if (tableRecipe.highlightEncoding && !hasHighlight) errors.push('academic highlight recipe requires an addressed table highlight')
    }
  }
  return [...new Set(errors)]
}
