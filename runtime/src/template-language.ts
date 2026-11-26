import { resolveContentRef, type NormalizedDeckPlan, type NormalizedSlide } from './contracts.ts'
import { coverCreditRef } from './cover-credits.ts'

export type TemplateLanguage = 'chinese' | 'english'

export const ENGLISH_COVER_CREDITS = [
  { key: 'presenter', value: 'Presenter: XXX' },
  { key: 'affiliation', value: 'Affiliation: XXX' },
  { key: 'date', value: 'Date: XXX' },
] as const

// Only conventional template labels are localized. Paper copy and custom
// headings remain intact, including Chinese copy in an English template.
const CONTENTS_LABELS: Record<string, string> = {
  '目录': 'Contents',
  '汇报提纲': 'Agenda',
}
const REFERENCE_LABELS: Record<string, string> = { '参考文献': 'References' }
const END_LABELS: Record<string, string> = {
  '谢谢': 'Thank You',
  '谢谢大家': 'Thank You',
  '谢谢观看': 'Thank You',
  '感谢观看': 'Thank You',
  '感谢聆听': 'Thank You',
  '谢谢聆听': 'Thank You',
  '感谢各位领导专家敬请批评指正': 'Thank You',
  '致谢': 'Acknowledgments',
  '欢迎提问': 'Questions',
  '敬请批评指正': 'Questions and Feedback',
  '请批评指正': 'Questions and Feedback',
  '欢迎批评指正': 'Questions and Feedback',
}

function localizedLabel(slide: NormalizedSlide, ref: string | undefined, labels: Record<string, string>): string | undefined {
  if (!ref) return ref
  const original = resolveContentRef(slide, ref)
  const translated = original && labels[original.replace(/\s|[！!。:：，,]/g, '')]
  if (!translated) return ref
  const localizedRef = `${ref}.template-english`
  slide.derivedContentRefs[localizedRef] = translated
  slide.requiredContentRefs = slide.requiredContentRefs.map((required) => required === ref ? localizedRef : required)
  return localizedRef
}

/** A renderer-only projection. The uploaded SlidePlan and source refs never change. */
export function applyTemplateLanguage(deck: NormalizedDeckPlan, requested?: TemplateLanguage): NormalizedDeckPlan {
  const hasChineseSource = deck.slides.some(slide => Object.values(slide.contentRefs).some(value => /[\u3400-\u9fff]/.test(value)))
  const templateLanguage = requested ?? (deck.language === 'en' && !hasChineseSource ? 'english' : 'chinese')
  if (templateLanguage === 'chinese') return { ...deck, templateLanguage }
  const slides = deck.slides.map((source): NormalizedSlide => {
    const slide = { ...source, derivedContentRefs: { ...source.derivedContentRefs }, requiredContentRefs: [...source.requiredContentRefs] }
    for (const [ref, value] of Object.entries(slide.derivedContentRefs)) {
      if (value === '机构名称') slide.derivedContentRefs[ref] = 'Institution'
      if (value === '汇报人') slide.derivedContentRefs[ref] = 'Presenter'
      if (value === '汇报提纲') slide.derivedContentRefs[ref] = 'AGENDA'
      const organization = /^合作单位 (\d+)$/.exec(value)
      if (organization) slide.derivedContentRefs[ref] = `Partner ${organization[1]}`
    }
    if (slide.type === 'cover') {
      for (const credit of ENGLISH_COVER_CREDITS) slide.derivedContentRefs[coverCreditRef(slide.id, credit.key)] = credit.value
    }
    if (slide.type === 'section') {
      slide.derivedContentRefs[`${slide.id}.navigator-heading-stacked`] = [...'AGENDA'].join('\n')
    }
    if (slide.type === 'contents') {
      slide.titleRef = localizedLabel(slide, slide.titleRef, CONTENTS_LABELS)
    }
    if (slide.type === 'reference') {
      slide.titleRef = localizedLabel(slide, slide.titleRef, REFERENCE_LABELS)
    }
    if (slide.type === 'end') {
      slide.titleRef = localizedLabel(slide, slide.titleRef, END_LABELS)
      slide.subtitleRef = localizedLabel(slide, slide.subtitleRef, END_LABELS)
    }
    return slide
  })
  return { ...deck, slides, templateLanguage }
}
