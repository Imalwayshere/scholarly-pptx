import {
  resolveContentRef,
  type NormalizedDeckPlan,
  type NormalizedSlide,
  type TextBlock,
} from '../contracts.ts'
import type { StandaloneContentsPolicy, ThemePack } from './contracts.ts'

export interface OmittedStructureSlide {
  slideId: string
  sourceIndex: number
  type: 'contents'
}

export interface DeckStructureDecision {
  policy: StandaloneContentsPolicy
  applied: boolean
  inputSlideCount: number
  outputSlideCount: number
  omittedSlides: OmittedStructureSlide[]
  reason: string
}

export interface DeckStructureResult {
  deck: NormalizedDeckPlan
  decision: DeckStructureDecision
}

function navigationValues(slide: NormalizedSlide): string[] {
  return (slide.navigationItemRefs ?? []).map((ref) => {
    const value = resolveContentRef(slide, ref)
    if (!value) throw new Error(`${slide.id}: section navigation contains an unresolved content reference`)
    return value
  })
}

function contentsValues(slide: NormalizedSlide): string[] {
  return slide.blocks.map((block) => {
    if (block.kind === 'reference') return slide.contentRefs[block.bodyRef]
    if (block.kind === 'text') {
      const ref = block.titleRef || block.bodyRef
      return ref ? slide.contentRefs[ref] : undefined
    }
    throw new Error(`${slide.id}: standalone contents cannot be omitted because it contains a ${block.kind} block`)
  }).filter((value): value is string => Boolean(value))
}

function sameValues(left: string[], right: string[]): boolean {
  return left.length === right.length && left.every((value, index) => value === right[index])
}

function navigationOnlySection(slide: NormalizedSlide): NormalizedSlide {
  if (slide.type !== 'section') return slide
  const agendaBlocks = slide.blocks.filter((block): block is TextBlock => (
    block.kind === 'text' && block.id.startsWith(`${slide.id}.agenda-`)
  ))
  const agendaIds = new Set(agendaBlocks.map((block) => block.id))
  const semanticRefs = new Set(agendaBlocks.flatMap((block) => (
    [block.titleRef, block.bodyRef].filter((ref): ref is string => Boolean(ref))
  )))
  if (slide.subtitleRef) semanticRefs.add(slide.subtitleRef)
  // These source values remain in contentRefs for audit. The copied section
  // shells show only the complete chapter navigator, without a subtitle or
  // subsection agenda, and the manual fallback must follow the same contract.
  return {
    ...slide,
    sectionNavigationOnly: true,
    subtitleRef: undefined,
    blocks: slide.blocks.filter((block) => !agendaIds.has(block.id)),
    requiredBlockRefs: slide.requiredBlockRefs.filter((id) => !agendaIds.has(id)),
    requiredContentRefs: slide.requiredContentRefs.filter((ref) => !semanticRefs.has(ref)),
  }
}

/**
 * Apply a theme's narrowly scoped structure policy after normalization. The
 * normalizer has already copied the global chapter list into each section, so
 * removing the redundant contents slide cannot erase the navigator source.
 */
export function applyThemeDeckStructure(deck: NormalizedDeckPlan, theme: ThemePack): DeckStructureResult {
  const policy = theme.manifest.deckStructure?.standaloneContents ?? 'keep'
  // The forum cover intentionally has only a title and top ribbon. If the
  // ribbon has its own label, keep the removed subtitle in source contentRefs
  // for audit without requiring a visible copy below the title.
  const coverSlides = deck.slides.map((slide) => {
    if (slide.type !== 'cover' || !theme.manifest.capabilities?.includes('forum-report-cover')
      || theme.localObjectTemplate?.templates['cover-shell']?.bindings['subtitle']
      || !slide.subtitleRef || !slide.coverInfoRefs?.guideLabelRef) return slide
    return { ...slide, requiredContentRefs: slide.requiredContentRefs.filter((ref) => ref !== slide.subtitleRef) }
  })
  const coverDeck = coverSlides.every((slide, index) => slide === deck.slides[index])
    ? deck
    : { ...deck, slides: coverSlides }
  const structuredDeck = policy === 'keep'
    ? coverDeck
    : { ...coverDeck, slides: coverSlides.map(navigationOnlySection) }
  const unchanged = (reason: string): DeckStructureResult => ({
    deck: structuredDeck,
    decision: {
      policy,
      applied: false,
      inputSlideCount: deck.slides.length,
      outputSlideCount: deck.slides.length,
      omittedSlides: [],
      reason,
    },
  })
  if (policy === 'keep') return unchanged('theme keeps standalone contents slides')

  const contentsSlides = structuredDeck.slides.filter((slide) => slide.type === 'contents')
  if (contentsSlides.length === 0) return unchanged('deck already starts chapters without a standalone contents slide')
  if (contentsSlides.length > 1) {
    throw new Error('theme deck structure cannot omit contents safely: multiple standalone contents slides were supplied')
  }
  const sectionSlides = structuredDeck.slides.filter((slide) => slide.type === 'section')
  if (sectionSlides.length === 0) {
    throw new Error('theme deck structure cannot omit contents safely: no section navigation slides were supplied')
  }

  const contentsSlide = contentsSlides[0]!
  const expectedNavigation = contentsValues(contentsSlide)
  if (expectedNavigation.length === 0) {
    throw new Error('theme deck structure cannot omit contents safely: standalone contents has no chapter entries')
  }
  const sectionTitles = sectionSlides.map((section) => (
    section.titleRef ? resolveContentRef(section, section.titleRef) : undefined
  )).filter((value): value is string => Boolean(value))
  if (!sameValues(sectionTitles, expectedNavigation)) {
    throw new Error('theme deck structure cannot omit contents safely: chapter entries and section slides differ')
  }
  for (const section of sectionSlides) {
    const actualNavigation = navigationValues(section)
    if (!sameValues(actualNavigation, expectedNavigation)) {
      throw new Error(`${section.id}: section navigation does not preserve the standalone contents chapter list`)
    }
    const title = section.titleRef ? resolveContentRef(section, section.titleRef) : undefined
    const activeIndex = section.navigationActiveIndex
    if (!title || activeIndex === undefined || actualNavigation[activeIndex] !== title) {
      throw new Error(`${section.id}: section navigation does not highlight its own chapter title`)
    }
  }

  const slides = structuredDeck.slides.filter((slide) => slide !== contentsSlide).map((slide, index) => {
    const pageNumberRef = `${slide.id}.page-number`
    if (slide.derivedContentRefs[pageNumberRef] === undefined) return slide
    return {
      ...slide,
      derivedContentRefs: { ...slide.derivedContentRefs, [pageNumberRef]: String(index + 1) },
    }
  })
  return {
    deck: { ...structuredDeck, slides },
    decision: {
      policy,
      applied: true,
      inputSlideCount: deck.slides.length,
      outputSlideCount: slides.length,
      omittedSlides: [{ slideId: contentsSlide.id, sourceIndex: contentsSlide.sourceIndex, type: 'contents' }],
      reason: 'standalone contents was redundant because every section preserves the complete chapter navigator',
    },
  }
}
