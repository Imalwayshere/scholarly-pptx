import type { NormalizedDeckPlan } from './contracts.ts'

export type BrandLogoSelection =
  | { mode: 'template' }
  | { mode: 'none' }
  | { mode: 'upload'; src: string; width: number; height: number; mime: string; sha256: string }

/** Apply a job-level logo choice after normalization, without changing the upstream SlidePlan. */
export function applyBrandLogoSelection(
  deck: NormalizedDeckPlan,
  selection: BrandLogoSelection | undefined,
  themeId: string,
): NormalizedDeckPlan {
  if (!selection || selection.mode === 'template') return deck

  const previousBrandAssetId = deck.brandAssetId
  for (const slide of deck.slides) {
    if (slide.type !== 'cover') continue
    // H175 uses this text as part of its lockup. The other two families also
    // show institution text as separate cover/footer metadata, so retain it.
    if (themeId === 'formal-defense-blue' && slide.coverInfoRefs?.institutionRef) {
      slide.requiredContentRefs = slide.requiredContentRefs.filter((ref) => ref !== slide.coverInfoRefs!.institutionRef)
    }
    const coverLogoIds = new Set([`${slide.id}.cover-logo`, `${slide.id}.cover-logo-lockup`])
    const removedAssetIds = slide.blocks.flatMap((block) => (
      coverLogoIds.has(block.id) && block.kind === 'image' ? [block.assetId] : []
    ))
    slide.blocks = slide.blocks.filter((block) => !coverLogoIds.has(block.id))
    slide.requiredBlockRefs = slide.requiredBlockRefs.filter((id) => !coverLogoIds.has(id))
    slide.requiredAssetIds = slide.requiredAssetIds.filter((id) => !removedAssetIds.includes(id))
  }
  if (previousBrandAssetId && !deck.slides.some((slide) => slide.blocks.some((block) => (
    block.kind === 'image' && block.assetId === previousBrandAssetId
  )))) delete deck.assets[previousBrandAssetId]
  deck.brandAssetId = undefined
  deck.brandLogoMode = selection.mode
  if (selection.mode === 'none') return deck

  if (!selection.src || !selection.sha256 || selection.width < 1 || selection.height < 1) {
    throw new Error('uploaded logo metadata is incomplete')
  }
  const cover = deck.slides.find((slide) => slide.type === 'cover')
  const sourceSlideId = cover?.id ?? deck.slides[0]?.id
  if (!sourceSlideId) throw new Error('uploaded logo requires a non-empty deck')
  let assetId = 'user-uploaded-logo'
  for (let index = 2; deck.assets[assetId]; index += 1) assetId = `user-uploaded-logo-${index}`
  deck.assets[assetId] = {
    id: assetId,
    src: selection.src,
    width: selection.width,
    height: selection.height,
    mime: selection.mime,
    sha256: selection.sha256,
    origin: 'brand',
    alt: '用户上传的 LOGO',
    sourceSlideId,
  }
  deck.brandAssetId = assetId
  if (cover) {
    // A job-level upload replaces the complete source brand region. `contain`
    // centers both compact emblems and wide lockups inside that same region.
    const blockId = `${cover.id}.cover-logo-lockup`
    cover.blocks.push({ kind: 'image', id: blockId, assetId })
    cover.requiredBlockRefs.push(blockId)
    cover.requiredAssetIds.push(assetId)
  }
  return deck
}
