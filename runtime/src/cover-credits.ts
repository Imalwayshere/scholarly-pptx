export const FIXED_COVER_CREDITS = [
  { key: 'presenter', value: '汇报人 ：XXX' },
  { key: 'affiliation', value: '所属单位：XXX' },
  { key: 'date', value: '汇报日期：XXX' },
] as const

export type CoverCreditKey = (typeof FIXED_COVER_CREDITS)[number]['key']

export function coverCreditRef(slideId: string, key: CoverCreditKey): string {
  return `${slideId}.fixed-cover-${key}`
}
