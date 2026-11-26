import {
  openPptx,
  type GroupElement,
  type SlideElement,
} from '../../third_party/genoffice/pptx-engine/src/index.ts'
import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import JSZip from 'jszip'
import type { BuildManifest, NormalizedDeckPlan } from '../contracts.ts'

export interface PptxVerification {
  ok: boolean
  errors: string[]
  warnings: string[]
  slideCount: number
}

function slideText(slide: Awaited<ReturnType<typeof openPptx>>['deck']['slides'][number]): string {
  const parts: string[] = []
  const collect = (element: SlideElement): void => {
    const textBody = 'text' in element ? element.text : undefined
    for (const paragraph of textBody?.paragraphs ?? []) {
      parts.push(paragraph.runs.map((run) => run.text).join(''))
    }
    if (element.type === 'table') {
      for (const row of element.rows) {
        for (const cell of row) {
          for (const paragraph of cell.text?.paragraphs ?? []) {
            parts.push(paragraph.runs.map((run) => run.text).join(''))
          }
        }
      }
    }
    if (element.type === 'group') {
      for (const child of (element as GroupElement).children) collect(child)
    }
  }
  for (const element of slide.elements) collect(element)
  return parts.join('\n')
}

async function verifyOpenXmlPackage(bytes: Uint8Array): Promise<string[]> {
  const errors: string[] = []
  const zip = await JSZip.loadAsync(bytes)
  const contentTypesFile = zip.file('[Content_Types].xml')
  if (!contentTypesFile) return ['PPTX is missing [Content_Types].xml']
  const contentTypes = await contentTypesFile.async('string')
  if (!/^\s*<\?xml[^>]*\?>\s*<Types\b/.test(contentTypes) || !/<\/Types>\s*$/.test(contentTypes)) {
    errors.push('[Content_Types].xml does not have one valid Types document element')
  }

  const xmlEntries = Object.values(zip.files).filter(
    (entry) => !entry.dir && (entry.name.endsWith('.xml') || entry.name.endsWith('.rels')),
  )
  for (const entry of xmlEntries) {
    const xml = await entry.async('string')
    if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(xml)) {
      errors.push(`${entry.name} contains XML-invalid control characters`)
    }
    if (!/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(entry.name)) continue
    const owner = entry.name.replace('/_rels/', '/').replace(/\.rels$/, '')
    for (const relationship of xml.matchAll(/<Relationship\b([^>]*)\/>/g)) {
      const attributes = relationship[1] || ''
      if (/\bTargetMode="External"/i.test(attributes)) continue
      const target = /\bTarget="([^"]+)"/.exec(attributes)?.[1]
      if (!target) continue
      const targetPath = posix.normalize(posix.join(posix.dirname(owner), target))
      if (!zip.file(targetPath)) errors.push(`${entry.name} points to missing part ${targetPath}`)
    }
  }
  return errors
}

export async function verifyPptxRoundTrip(
  bytes: Uint8Array,
  deck: NormalizedDeckPlan,
  manifest: BuildManifest,
): Promise<PptxVerification> {
  const errors: string[] = []
  const warnings: string[] = []
  errors.push(...(await verifyOpenXmlPackage(bytes)))
  const packageZip = await JSZip.loadAsync(bytes)
  const reopened = await openPptx(bytes)
  if (reopened.deck.slides.length !== deck.slides.length) {
    errors.push(`PPTX has ${reopened.deck.slides.length} slides; expected ${deck.slides.length}`)
  }

  for (let index = 0; index < Math.min(reopened.deck.slides.length, deck.slides.length); index++) {
    const normalized = deck.slides[index]!
    const actualText = slideText(reopened.deck.slides[index]!).replace(/\s+/g, ' ')
    const recorded = manifest.slides[index]
    for (const ref of normalized.requiredContentRefs) {
      const expected = normalized.contentRefs[ref]?.replace(/\s+/g, ' ').trim()
      const representedBySourceOutline = recorded?.outlinedContentRefs?.includes(ref) ?? false
      if (expected && !actualText.includes(expected) && !representedBySourceOutline) {
        errors.push(`${normalized.id}: PPTX text is missing contentRef ${ref}`)
      }
    }
    if (!recorded || recorded.slideId !== normalized.id) errors.push(`${normalized.id}: build manifest slide mapping is missing`)
    for (const ref of normalized.requiredContentRefs) {
      if (!recorded?.contentRefs.includes(ref)) errors.push(`${normalized.id}: manifest is missing contentRef ${ref}`)
    }
    for (const blockId of normalized.requiredBlockRefs) {
      const block = normalized.blocks.find((candidate) => candidate.id === blockId)
      if ((block?.kind === 'chart' || block?.kind === 'table') && !recorded?.blockRefs.includes(blockId)) {
        errors.push(`${normalized.id}: manifest is missing ${block.kind} block ${blockId}`)
      }
    }
    const requiredTableCount = normalized.blocks.filter(
      (block) => block.kind === 'table' && normalized.requiredBlockRefs.includes(block.id),
    ).length
    const actualTableCount = reopened.deck.slides[index]!.elements.filter((element) => element.type === 'table').length
    if (actualTableCount < requiredTableCount) {
      errors.push(`${normalized.id}: PPTX has ${actualTableCount} native tables; expected at least ${requiredTableCount}`)
    }
    for (const assetId of normalized.requiredAssetIds) {
      if (!recorded?.assetIds.includes(assetId)) errors.push(`${normalized.id}: manifest is missing asset ${assetId}`)
      const asset = deck.assets[assetId]
      const expectedName = asset?.origin === 'generated-illustration'
        ? `AI supporting illustration ${assetId}`
        : asset?.origin === 'brand'
          ? `Brand logo ${assetId}`
          : `Paper figure ${assetId}`
      const picture = reopened.deck.slides[index]!.elements.find(
        (element) => element.type === 'picture' && element.name === expectedName,
      )
      if (!picture || picture.type !== 'picture') {
        errors.push(`${normalized.id}: PPTX is missing picture object for asset ${assetId}`)
        continue
      }
      if (asset?.origin === 'generated-illustration') {
        if (!picture.mediaRef.toLowerCase().endsWith('.png')) {
          errors.push(`${normalized.id}: generated illustration ${assetId} is not stored as PNG media`)
          continue
        }
        const media = packageZip.file(picture.mediaRef)
        if (!media) {
          errors.push(`${normalized.id}: generated illustration media part is missing for ${assetId}`)
          continue
        }
        if (asset.sha256) {
          const mediaBytes = await media.async('uint8array')
          const actualSha256 = createHash('sha256').update(mediaBytes).digest('hex')
          if (actualSha256 !== asset.sha256) {
            errors.push(`${normalized.id}: generated illustration hash mismatch for ${assetId}`)
          }
        }
      }
    }
    warnings.push(...(recorded?.warnings ?? []).map((warning) => `${normalized.id}: ${warning}`))
  }

  return {
    ok: errors.length === 0,
    errors: [...new Set(errors)],
    warnings: [...new Set(warnings)],
    slideCount: reopened.deck.slides.length,
  }
}
