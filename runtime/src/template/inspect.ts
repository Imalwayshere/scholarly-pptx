import {
  elementCNvPrId,
  elementDurableId,
  listMasterParts,
  listSlideLayouts,
  openPptx,
  parseMasterPart,
  type SlideElement,
} from '../../third_party/genoffice/pptx-engine/src/index.ts'
import type {
  TemplateElementInfo,
  TemplateInspection,
  TemplateLayoutInfo,
  TemplateMasterPartInfo,
  TemplatePlaceholderInfo,
  TemplateSampleSlideInfo,
  TemplateUploadOptions,
} from './contracts.ts'
import { validateTemplateUpload } from './validate.ts'

const FUNCTIONAL_PLACEHOLDER_TYPES = new Set(['ftr', 'sldnum', 'dt'])

function readAttribute(attributes: string, name: string): string | undefined {
  return new RegExp(`\\b${name}\\s*=\\s*(["'])([\\s\\S]*?)\\1`, 'i').exec(attributes)?.[2]
}

/**
 * Read all OOXML placeholder descriptors from a part. The vendored engine's
 * listSlideLayouts intentionally excludes `pic`, `ftr`, `dt`, and `sldNum`; a
 * TemplateProfile needs to know they exist even though v1 cannot fill empty
 * picture placeholders.
 */
function readPartPlaceholders(xml: string): TemplatePlaceholderInfo[] {
  const unique = new Map<string, TemplatePlaceholderInfo>()
  for (const match of xml.matchAll(/<p:ph\b([^>]*)\/?>/gi)) {
    const attributes = match[1] ?? ''
    const type = readAttribute(attributes, 'type') ?? 'body'
    const index = readAttribute(attributes, 'idx') ?? ''
    const lowerType = type.toLocaleLowerCase('en-US')
    const functional = FUNCTIONAL_PLACEHOLDER_TYPES.has(lowerType)
    const placeholder: TemplatePlaceholderInfo = {
      type,
      index,
      functional,
      supportedForV1: !functional && lowerType !== 'pic',
    }
    unique.set(`${lowerType}\u0000${index}`, placeholder)
  }
  return [...unique.values()]
}

function elementPlaceholder(element: SlideElement): TemplatePlaceholderInfo | undefined {
  const match = /<p:ph\b([^>]*)\/?>/i.exec(element.anchor.originalXml)
  if (!match) return undefined
  const type = readAttribute(match[1] ?? '', 'type') ?? element.placeholder ?? 'body'
  const index = readAttribute(match[1] ?? '', 'idx') ?? ''
  const lowerType = type.toLocaleLowerCase('en-US')
  const functional = FUNCTIONAL_PLACEHOLDER_TYPES.has(lowerType)
  return {
    type,
    index,
    functional,
    supportedForV1: !functional && lowerType !== 'pic',
  }
}

function inspectElement(element: SlideElement): TemplateElementInfo {
  const type = element.type
  const stableRef = elementDurableId(element) ?? undefined
  const cNvPrRef = elementCNvPrId(element) ?? undefined
  const placeholder = elementPlaceholder(element)
  const run = element.type === 'text' || element.type === 'shape'
    ? element.text?.paragraphs.flatMap((paragraph) => paragraph.runs)[0]
    : undefined
  return {
    ...(stableRef ? { stableRef } : {}),
    ...(cNvPrRef ? { cNvPrRef } : {}),
    ...(cNvPrRef ? { shapeId: Number(cNvPrRef.slice(2)) } : {}),
    ...(element.name ? { name: element.name } : {}),
    type,
    ...(placeholder ? { placeholder } : {}),
    box: { ...element.transform.offset },
    hasText: (element.type === 'text' || element.type === 'shape') && Boolean(element.text?.paragraphs.length),
    ...(element.type === 'group' ? { children: element.children.map(inspectElement) } : {}),
    ...(run ? { textStyle: { font: run.fontFamily, sizePt: run.fontSize, bold: run.bold } } : {}),
  }
}

function inspectMasterParts(opened: Awaited<ReturnType<typeof openPptx>>): TemplateMasterPartInfo[] {
  return listMasterParts(opened.archive).map((part) => {
    const parsed = parseMasterPart(opened.archive, part.partPath)
    if (!parsed) throw new Error(`template part cannot be parsed: ${part.partPath}`)
    return {
      partPath: part.partPath,
      kind: part.kind,
      name: part.name,
      ...(part.kind === 'layout' && parsed.masterPath ? { masterPath: parsed.masterPath } : {}),
      elementCount: parsed.elements.length,
      elements: parsed.elements.map(inspectElement),
      placeholders: readPartPlaceholders(opened.archive.readText(part.partPath) ?? ''),
    }
  })
}

function inspectLayouts(opened: Awaited<ReturnType<typeof openPptx>>): TemplateLayoutInfo[] {
  return listSlideLayouts(opened.archive).map((layout) => {
    const parsed = parseMasterPart(opened.archive, layout.path)
    return {
      path: layout.path,
      name: layout.name,
      layoutType: layout.layoutType,
      ...(parsed?.masterPath ? { masterPath: parsed.masterPath } : {}),
      placeholders: readPartPlaceholders(opened.archive.readText(layout.path) ?? ''),
    }
  })
}

function inspectSampleSlides(opened: Awaited<ReturnType<typeof openPptx>>): TemplateSampleSlideInfo[] {
  return opened.deck.slides.map((slide, sourceIndex) => {
    const chain = opened.archive.resolveSlideChain(slide.path)
    return {
      sourceIndex,
      sourceSlidePath: slide.path,
      ...(chain.layoutPath ? { layoutPath: chain.layoutPath } : {}),
      ...(chain.masterPath ? { masterPath: chain.masterPath } : {}),
      ...(chain.themePath ? { themePath: chain.themePath } : {}),
      elementCount: slide.elements.length,
      elements: slide.elements.map(inspectElement),
    }
  })
}

/**
 * Inspect a safe PPTX template without mutating it. The returned structure is
 * intentionally suitable for a future TemplateProfile, but not a rendering
 * command: user approval still decides which exemplar slide and slot are used.
 */
export async function inspectTemplatePptx(
  bytes: Uint8Array,
  options: TemplateUploadOptions = {},
): Promise<TemplateInspection> {
  const safety = await validateTemplateUpload(bytes, options)
  const opened = await openPptx(bytes)
  if (!opened.deck.slides.length) throw new Error('template PPTX has no slides')

  return {
    schemaVersion: 1,
    safety,
    canvas: { ...opened.deck.size },
    masters: inspectMasterParts(opened),
    layouts: inspectLayouts(opened),
    sampleSlides: inspectSampleSlides(opened),
  }
}
