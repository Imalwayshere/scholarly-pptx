import {
  CANVAS_HEIGHT,
  CANVAS_WIDTH,
  getSlideBlock,
  resolveContentRef,
  type DeckStyle,
  type ElementBox,
  type NormalizedBlock,
  type NormalizedDeckPlan,
  type NormalizedSlide,
  type PageElement,
  type PageSpecV2,
} from '../contracts.ts'
import { weightedTextUnits } from '../layout-template/features.ts'
import { resolveTextStyle } from '../style.ts'

export interface ValidationResult {
  ok: boolean
  errors: string[]
  warnings: string[]
}

function isObject(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value)
}

function boxesOverlap(a: ElementBox, b: ElementBox): boolean {
  return a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y
}

function boxContains(container: ElementBox, content: ElementBox): boolean {
  return content.x >= container.x && content.y >= container.y &&
    content.x + content.w <= container.x + container.w &&
    content.y + content.h <= container.y + container.h
}

function intentionalContainerOverlap(a: PageElement, b: PageElement): boolean {
  if (
    a.type === 'text' && b.type === 'text' &&
    a.overlapGroup && a.overlapGroup === b.overlapGroup
  ) return true
  if (a.type === 'shape' && a.contentContainer && b.type !== 'shape') return boxContains(a, b)
  if (b.type === 'shape' && b.contentContainer && a.type !== 'shape') return boxContains(b, a)
  return false
}

function relevantRefs(block: NormalizedBlock): string[] {
  if (block.kind === 'reference') return [block.bodyRef]
  if (block.kind === 'metric') {
    return [block.valueRef, block.unitRef, block.labelRef, block.contextRef, block.comparisonRef]
      .filter((ref): ref is string => Boolean(ref))
  }
  if (block.kind === 'table') {
    return [block.captionRef, ...block.headerRefs, ...block.cellRefs.flat(), block.takeawayRef]
      .filter((ref): ref is string => Boolean(ref))
  }
  return [block.titleRef, block.bodyRef].filter((ref): ref is string => Boolean(ref))
}

function parseJsonObject(raw: string): unknown {
  const cleaned = raw.replace(/^\s*```(?:json)?/i, '').replace(/```\s*$/i, '').trim()
  try {
    return JSON.parse(cleaned)
  } catch {
    const start = cleaned.indexOf('{')
    const end = cleaned.lastIndexOf('}')
    if (start >= 0 && end > start) return JSON.parse(cleaned.slice(start, end + 1))
    throw new Error('model response does not contain a JSON object')
  }
}

export function parsePageSpec(raw: string): PageSpecV2 {
  const value = parseJsonObject(raw)
  if (!isObject(value) || !Array.isArray(value.elements)) throw new Error('PageSpec must contain an elements array')
  return value as unknown as PageSpecV2
}

export function validatePageSpec(
  deck: NormalizedDeckPlan,
  slide: NormalizedSlide,
  spec: PageSpecV2,
  style?: DeckStyle,
): ValidationResult {
  const errors: string[] = []
  const warnings: string[] = []
  if (spec.version !== 2) errors.push('version must be 2')
  if (spec.slideId !== slide.id) errors.push(`slideId must be ${slide.id}`)
  if (!Array.isArray(spec.elements) || spec.elements.length === 0) errors.push('elements must not be empty')
  if (spec.elements.length > 64) errors.push('elements exceeds the 64 element limit')

  const seenContentRefs = new Set<string>()
  const seenBlockRefs = new Set<string>()
  const seenAssetIds = new Set<string>()
  const foreground: Array<{ index: number; element: PageElement }> = []

  spec.elements.forEach((element, index) => {
    if (!element || typeof element !== 'object') {
      errors.push(`element ${index + 1} is not an object`)
      return
    }
    for (const field of ['x', 'y', 'w', 'h'] as const) {
      if (!Number.isFinite(element[field])) errors.push(`element ${index + 1}.${field} must be finite`)
    }
    if (element.w <= 0 || element.h <= 0) errors.push(`element ${index + 1} must have positive width and height`)
    if (element.x < 0 || element.y < 0 || element.x + element.w > CANVAS_WIDTH || element.y + element.h > CANVAS_HEIGHT) {
      errors.push(`element ${index + 1} is outside the ${CANVAS_WIDTH}x${CANVAS_HEIGHT} canvas`)
    }

    if (element.type === 'text') {
      if (resolveContentRef(slide, element.contentRef) === undefined) errors.push(`unknown contentRef: ${element.contentRef}`)
      else seenContentRefs.add(element.contentRef)
      if (element.fontSizePt !== undefined && (element.fontSizePt < 10 || element.fontSizePt > 160)) {
        errors.push(`contentRef ${element.contentRef} fontSizePt must be between 10 and 160`)
      }
      if (style) {
        const value = resolveContentRef(slide, element.contentRef) || ''
        const role = element.styleRole
        const fontSizePt = element.fontSizePt ?? resolveTextStyle(role, style).fontSizePt
        const pixelsPerEm = fontSizePt * (96 / 72)
        const units = weightedTextUnits(value)
        const explicitLines = Math.max(1, value.split(/\r?\n/).length)
        const isTitleRole = ['deckTitle', 'slideTitle', 'sectionTitle'].includes(role)
        const lineHeightFactor = isTitleRole ? 1.05 : 1.18
        const isVerticalText = element.textDirection === 'east-asian-vertical' || element.textDirection === 'rotate-270'
        if (isVerticalText) {
          // Vertical and rotated labels consume the box height as their line
          // length. Treat overflow as additional columns, not wrapped
          // horizontal title lines.
          const capacityPerColumn = Math.max(1, element.h / pixelsPerEm)
          const estimatedColumns = Math.max(explicitLines, Math.ceil(units / capacityPerColumn))
          const requiredWidth = estimatedColumns * pixelsPerEm * lineHeightFactor
          if (requiredWidth > element.w + 4) {
            errors.push(
              `contentRef ${element.contentRef} needs about ${Math.ceil(requiredWidth)}px width at ${fontSizePt}pt in vertical text, but only ${Math.floor(element.w)}px is available`,
            )
          }
          foreground.push({ index, element })
          return
        }
        const horizontalInsetsPx = ((element.insetsPt?.l ?? 0) + (element.insetsPt?.r ?? 0)) * (96 / 72)
        const effectiveTextWidth = Math.max(1, element.w - horizontalInsetsPx)
        const capacityPerLine = Math.max(1, effectiveTextWidth / pixelsPerEm)
        const estimatedLines = Math.max(explicitLines, Math.ceil(units / capacityPerLine))
        const requiredHeight = estimatedLines * fontSizePt * (96 / 72) * lineHeightFactor
        // Allow a small renderer rounding tolerance while still rejecting
        // boxes that are materially too short after line wrapping.
        if (requiredHeight > element.h + 4) {
          errors.push(
            `contentRef ${element.contentRef} needs about ${Math.ceil(requiredHeight)}px height at ${fontSizePt}pt, but only ${Math.floor(element.h)}px is available`,
          )
        }
        if (isTitleRole && estimatedLines > 1 && !element.allowMultiLine) {
          errors.push(`contentRef ${element.contentRef} is a one-line title but would wrap to ${estimatedLines} lines`)
        }
      }
      foreground.push({ index, element })
    } else if (element.type === 'image') {
      if (!deck.assets[element.assetId]) errors.push(`unknown assetId: ${element.assetId}`)
      else seenAssetIds.add(element.assetId)
      if (element.contentRef) {
        if (resolveContentRef(slide, element.contentRef) === undefined) errors.push(`unknown contentRef: ${element.contentRef}`)
        else seenContentRefs.add(element.contentRef)
      }
      if (element.fit && element.fit !== 'contain' && element.fit !== 'cover' && element.fit !== 'stretch') {
        errors.push(`invalid image fit: ${element.fit}`)
      }
      if (element.srcRect) {
        const { l, t, r, b } = element.srcRect
        if ([l, t, r, b].some((value) => !Number.isFinite(value) || value < 0 || value >= 1)) {
          errors.push(`invalid image srcRect for ${element.assetId}`)
        }
        if (l + r >= 1 || t + b >= 1) errors.push(`image srcRect removes the full asset: ${element.assetId}`)
      }
      if (!element.decorative) foreground.push({ index, element })
    } else if (element.type === 'chart' || element.type === 'table') {
      const block = getSlideBlock(slide, element.blockRef)
      if (!block) errors.push(`unknown blockRef: ${element.blockRef}`)
      else if (element.type === 'chart' && block.kind !== 'chart') errors.push(`${element.blockRef} is not a chart block`)
      else if (element.type === 'table' && block.kind !== 'table') errors.push(`${element.blockRef} is not a table block`)
      else {
        seenBlockRefs.add(element.blockRef)
        if (block.kind === 'table') relevantRefs(block).forEach((ref) => seenContentRefs.add(ref))
      }
      foreground.push({ index, element })
    } else if (element.type === 'template-object') {
      if (!/^[a-z0-9][a-z0-9-]{0,63}$/.test(element.templateId)) {
        errors.push(`element ${index + 1} templateId must be a lowercase slug`)
      }
      if (!Array.isArray(element.bindings)) errors.push(`element ${index + 1}.bindings must be an array`)
      const slots = new Set<string>()
      for (const binding of element.bindings ?? []) {
        if (!/^[a-z0-9][a-z0-9-]{0,63}$/.test(binding.slot)) {
          errors.push(`element ${index + 1} binding slot must be a lowercase slug`)
        }
        if (slots.has(binding.slot)) errors.push(`element ${index + 1} repeats template binding slot ${binding.slot}`)
        slots.add(binding.slot)
        if (resolveContentRef(slide, binding.contentRef) === undefined) {
          errors.push(`unknown contentRef: ${binding.contentRef}`)
        } else {
          seenContentRefs.add(binding.contentRef)
        }
        if (binding.box) {
          const box = binding.box
          if (![box.x, box.y, box.w, box.h].every(Number.isFinite) || box.w <= 0 || box.h <= 0) {
            errors.push(`element ${index + 1} binding ${binding.slot} has invalid geometry`)
          } else if (box.x < 0 || box.y < 0 || box.x + box.w > CANVAS_WIDTH || box.y + box.h > CANVAS_HEIGHT) {
            errors.push(`element ${index + 1} binding ${binding.slot} is outside the canvas`)
          }
        }
        if (binding.fontSizePt !== undefined && (!Number.isFinite(binding.fontSizePt) || binding.fontSizePt < 8 || binding.fontSizePt > 120)) {
          errors.push(`element ${index + 1} binding ${binding.slot} has invalid fontSizePt`)
        }
        if (binding.wrap !== undefined && typeof binding.wrap !== 'boolean') {
          errors.push(`element ${index + 1} binding ${binding.slot} has invalid wrap`)
        }
      }
      const placementSlots = new Set<string>()
      for (const placement of element.placements ?? []) {
        if (!/^[a-z0-9][a-z0-9-]{0,63}$/.test(placement.slot)) {
          errors.push(`element ${index + 1} placement slot must be a lowercase slug`)
        }
        if (placementSlots.has(placement.slot)) errors.push(`element ${index + 1} repeats template placement slot ${placement.slot}`)
        placementSlots.add(placement.slot)
        if (![placement.x, placement.y, placement.w, placement.h].every(Number.isFinite) || placement.w <= 0 || placement.h <= 0) {
          errors.push(`element ${index + 1} placement ${placement.slot} has invalid geometry`)
        } else if (
          placement.x < 0 || placement.y < 0 ||
          placement.x + placement.w > CANVAS_WIDTH || placement.y + placement.h > CANVAS_HEIGHT
        ) {
          errors.push(`element ${index + 1} placement ${placement.slot} is outside the canvas`)
        }
      }
      if (!element.decorative) foreground.push({ index, element })
    } else if (element.type === 'shape') {
      if (!element.decorative) foreground.push({ index, element })
    } else {
      errors.push(`element ${index + 1} has unsupported type`)
    }
  })

  for (const ref of slide.requiredContentRefs) {
    if (!seenContentRefs.has(ref)) errors.push(`required contentRef is missing: ${ref}`)
  }
  for (const assetId of slide.requiredAssetIds) {
    if (!seenAssetIds.has(assetId)) errors.push(`required assetId is missing: ${assetId}`)
  }
  for (const blockId of slide.requiredBlockRefs) {
    const block = getSlideBlock(slide, blockId)
    if (!block) continue
    if (block.kind === 'chart' && !seenBlockRefs.has(blockId)) errors.push(`required chart block is missing: ${blockId}`)
    if (block.kind === 'table' && !seenBlockRefs.has(blockId)) errors.push(`required table block is missing: ${blockId}`)
    if (block.kind === 'image' && !seenAssetIds.has(block.assetId)) errors.push(`required image block is missing: ${blockId}`)
    for (const ref of relevantRefs(block)) {
      if (!seenContentRefs.has(ref) && slide.requiredContentRefs.includes(ref)) {
        errors.push(`required block content is missing: ${ref}`)
      }
    }
  }

  for (let i = 0; i < foreground.length; i++) {
    for (let j = i + 1; j < foreground.length; j++) {
      const a = foreground[i]!
      const b = foreground[j]!
      if (boxesOverlap(a.element, b.element) && !intentionalContainerOverlap(a.element, b.element)) {
        warnings.push(`elements ${a.index + 1} and ${b.index + 1} overlap`)
      }
    }
  }

  if (spec.draftOverflow) {
    // Only capacity is soft. Missing refs, data, assets, invalid geometry,
    // unsupported types and unsafe fonts are still hard errors.
    const soft = errors.filter((error) => /^contentRef .* (needs about|is a one-line title)/.test(error))
    warnings.push(...soft.map((error) => `draft needs manual text adjustment: ${error}`))
    for (const error of soft) errors.splice(errors.indexOf(error), 1)
  }
  return { ok: errors.length === 0, errors: [...new Set(errors)], warnings: [...new Set(warnings)] }
}
