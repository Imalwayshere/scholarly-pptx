import {
  CANVAS_HEIGHT, CANVAS_WIDTH, resolveContentRef,
  type ElementBox, type NormalizedDeckPlan, type NormalizedSlide,
  type PageElement, type SpecTemplateObject,
} from '../contracts.ts'
import type { ThemePack } from '../theme/contracts.ts'

export function addReferenceShell(
  elements: PageElement[],
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  theme: ThemePack,
  titleBox?: ElementBox,
): boolean {
  const templates = theme.localObjectTemplate?.templates
  if (!templates) return false
  const section = slide.type === 'section'
  const contents = slide.type === 'contents'
  const kind = slide.type === 'content' || slide.type === 'reference' ? 'body' : slide.type
  const itemRefs = section ? slide.navigationItemRefs ?? [] : contents ? slide.blocks.map((block) => (
    block.kind === 'reference' ? block.bodyRef : block.kind === 'text' ? block.titleRef ?? block.bodyRef : undefined
  )) : []
  const exact = contents ? `agent-contents-${itemRefs.length}`
    : section ? `agent-section-${itemRefs.length}-active-${(slide.navigationActiveIndex ?? 0) + 1}`
    : undefined
  const templateId = exact && templates[exact] ? exact : `agent-${kind}`
  const definition = templates[templateId]
  if (!definition) return false

  const cover = slide.coverInfoRefs
  const refs: Record<string, string | undefined> = {
    title: slide.titleRef,
    subtitle: slide.subtitleRef,
    institution: cover?.institutionRef,
    presenter: cover?.presenterRef,
    supervisor: cover?.supervisorRef,
    date: cover?.defenseDateRef,
    guide: cover?.guideTextRef,
    'guide-label': cover?.guideLabelRef,
    'section-index': `${slide.id}.section-index`,
    'section-label': `${slide.id}.section-label`,
    'navigator-heading': `${slide.id}.navigator-heading`,
    'body-index': `${slide.id}.body-navigation-index`,
    'page-number': `${slide.id}.page-number`,
  }
  if (templateId === exact) {
    itemRefs.forEach((ref, index) => {
      refs[`item-${index + 1}`] = ref
      refs[`index-${index + 1}`] = section
        ? `${slide.id}.navigation-index-${String(index + 1).padStart(2, '0')}`
        : `${slide.blocks[index]!.id}.navigation-index`
    })
  }
  const bindings: SpecTemplateObject['bindings'] = []
  for (const [slot, binding] of Object.entries(definition.bindings)) {
    const contentRef = refs[slot]
    if (!contentRef || resolveContentRef(slide, contentRef) === undefined) continue
    bindings.push({
      slot, contentRef,
      ...(kind === 'body' && slot === 'title' && titleBox && !binding.descendantShapeId
        ? { box: titleBox } : {}),
    })
  }
  const bound = new Set(bindings.map((binding) => binding.contentRef))
  const remaining = elements.filter((element) => {
    if (element.type === 'text') return !bound.has(element.contentRef)
    if (element.type === 'image' && definition.brand && element.assetId === deck.brandAssetId) return false
    return element.type !== 'shape' || !element.decorative || (kind === 'contents' && templateId !== exact)
  })
  elements.splice(0, elements.length, {
    type: 'template-object', templateId, bindings, decorative: true,
    x: 0, y: 0, w: CANVAS_WIDTH, h: CANVAS_HEIGHT,
  }, ...remaining)
  if (definition.brand && deck.brandAssetId) {
    elements.push({ type: 'image', assetId: deck.brandAssetId, fit: 'contain',
      decorative: true, ...definition.brand.box })
  }
  return true
}
