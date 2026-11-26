import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import {
  elementCNvPrId, openPptx, parseMasterPart,
  type SlideElement,
} from '../../third_party/genoffice/pptx-engine/src/index.ts'
import { CANVAS_HEIGHT, CANVAS_WIDTH, type ElementBox } from '../contracts.ts'
import type { ThemeNativeObjectTemplateManifest, ThemeNativeTextBindingManifest } from '../theme/contracts.ts'
import { loadThemePack, starterThemePath } from '../theme/registry.ts'
import { parseThemeManifest, parseThemeTokens } from '../theme/validate.ts'
import { buildShellPackage, type ShellPage } from './shell-package.ts'
import { validateTemplateUpload } from './validate.ts'

interface PageMapping {
  sourceSlide: number
  keepShapeIds: number[]
  bindings?: Record<string, ThemeNativeTextBindingManifest>
  layoutShapeIds?: number[]
  masterShapeIds?: number[]
  brand?: { shapeId?: number; box?: ElementBox }
}

interface TemplateMapping {
  id: string
  name: string
  version: string
  description?: string
  pages: Record<string, PageMapping>
  tokens?: unknown
}

const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex').toUpperCase()
const shapeId = (element: SlideElement) => Number(elementCNvPrId(element)?.slice(2))

function findShape(elements: SlideElement[], id: number): SlideElement | undefined {
  for (const element of elements) {
    if (shapeId(element) === id) return element
    if (element.type === 'group') {
      const child = findShape(element.children, id)
      if (child) return child
    }
  }
}

function selectedShapes(elements: SlideElement[], ids: readonly number[], label: string): SlideElement[] {
  return ids.map((id) => {
    const element = elements.find((candidate) => shapeId(candidate) === id)
    if (!element) throw new Error(`${label}: top-level shape ${id} does not exist`)
    return element
  })
}

function editableShape(element: SlideElement): boolean {
  if (element.type === 'group') return element.children.every(editableShape)
  return element.type === 'shape' || element.type === 'text' || element.type === 'picture'
}

export async function authorTemplate(input: string, mappingPath: string, output: string) {
  const mapping: TemplateMapping = JSON.parse((await readFile(mappingPath, 'utf8')).replace(/^\uFEFF/, ''))
  const bytes = await readFile(input)
  await validateTemplateUpload(bytes, { fileName: basename(input) })
  const opened = await openPptx(bytes)
  const { cx, cy } = opened.deck.size
  if (Math.abs(cx / cy - CANVAS_WIDTH / CANVAS_HEIGHT) > 0.002) {
    throw new Error('reference template must use a 16:9 slide canvas')
  }
  const boxOf = (element: SlideElement): ElementBox => {
    const box = element.transform.offset
    return {
      x: Math.round(box.x / cx * CANVAS_WIDTH),
      y: Math.round(box.y / cy * CANVAS_HEIGHT),
      w: Math.round(box.cx / cx * CANVAS_WIDTH),
      h: Math.round(box.cy / cy * CANVAS_HEIGHT),
    }
  }
  const entries = Object.entries(mapping.pages)
  const sourceNumbers = [...new Set(entries.map(([, page]) => page.sourceSlide))].sort((a, b) => a - b)
  const shellPages = new Map<number, ShellPage>()
  const templates: Record<string, ThemeNativeObjectTemplateManifest> = {}
  const starter = await loadThemePack(starterThemePath)
  const tokens = mapping.tokens ? parseThemeTokens(mapping.tokens) : structuredClone(starter.tokens)
  const copyReceipt = []
  for (const [role, page] of entries) {
    const source = opened.deck.slides[page.sourceSlide - 1]
    if (!source) throw new Error(`${role}: reference page ${page.sourceSlide} does not exist`)
    const kept = selectedShapes(source.elements, page.keepShapeIds, role)
    const chain = opened.archive.resolveSlideChain(source.path)
    const inheritance = [
      [chain.layoutPath, page.layoutShapeIds ?? []],
      [chain.masterPath, page.masterShapeIds ?? []],
    ] as const
    for (const [path, ids] of inheritance) {
      if (!ids.length) continue
      const part = path && parseMasterPart(opened.archive, path)
      if (!part) throw new Error(`${role}: selected inherited shapes have no source layout or master`)
      kept.push(...selectedShapes(part.elements, ids, role))
    }
    if (kept.some((element) => !editableShape(element))) {
      throw new Error(`${role}: copy only native shapes, text, pictures and their groups. Rebuild tables, charts or other objects as SlidePlan content.`)
    }

    const topShapes = selectedShapes(source.elements, page.keepShapeIds, role)
    const bindings = page.bindings ?? {}
    for (const [slot, binding] of Object.entries(bindings)) {
      const shape = topShapes.find((element) => shapeId(element) === binding.shapeId)
      const target = shape && binding.descendantShapeId !== undefined && shape.type === 'group'
        ? findShape(shape.children, binding.descendantShapeId) : shape
      if (!target || ((target.type !== 'text' && target.type !== 'shape') || !target.text)) {
        throw new Error(`${role}.${slot}: binding needs a retained native text shape`)
      }
      if (binding.descendantText !== undefined) {
        throw new Error(`${role}.${slot}: use descendantShapeId for a group child`)
      }
      if (role === 'body' && slot === 'title' && !mapping.tokens && !binding.descendantShapeId) {
        const box = boxOf(target)
        const grid = tokens.geometry.gridSize
        const snap = (value: number) => Math.round(value / grid) * grid
        tokens.geometry.titleZone = { x: snap(box.x), y: snap(box.y), w: snap(box.w), h: snap(box.h) }
        const run = target.text.paragraphs.flatMap((paragraph) => paragraph.runs)[0]
        if (run?.fontSize) tokens.typography.slideTitle = {
          ...tokens.typography.slideTitle, fontSizePt: run.fontSize, fontFamily: run.fontFamily,
        }
      }
    }
    const existingBrand = page.brand?.shapeId === undefined ? undefined
      : selectedShapes(topShapes, [page.brand.shapeId], `${role}.brand`)[0]
    const brandBox = page.brand?.box ?? (existingBrand ? boxOf(existingBrand) : undefined)
    if (page.brand && !brandBox) throw new Error(`${role}.brand needs a retained shapeId or a box`)

    const merged = shellPages.get(page.sourceSlide) ?? { path: source.path, kept: [], bindings: {} }
    merged.kept = [...new Set([...merged.kept, ...page.keepShapeIds])]
    merged.layoutKept = [...(merged.layoutKept ?? []), ...(page.layoutShapeIds ?? [])]
    merged.masterKept = [...(merged.masterKept ?? []), ...(page.masterShapeIds ?? [])]
    for (const [slot, binding] of Object.entries(bindings)) merged.bindings[`${role}/${slot}`] = binding
    shellPages.set(page.sourceSlide, merged)

    templates[`agent-${role}`] = {
      sourceSlide: sourceNumbers.indexOf(page.sourceSlide) + 1,
      ...(entries.filter(([, item]) => item.sourceSlide === page.sourceSlide).length > 1 && topShapes.length
        ? { keepShapeIds: page.keepShapeIds } : {}),
      bindings,
      ...(brandBox ? { brand: { ...(existingBrand ? { shapeId: shapeId(existingBrand) } : {}), box: brandBox } } : {}),
    }
    copyReceipt.push({ role, sourcePage: page.sourceSlide, kept: page.keepShapeIds, bindings,
      ...(page.layoutShapeIds?.length ? { layout: page.layoutShapeIds } : {}),
      ...(page.masterShapeIds?.length ? { master: page.masterShapeIds } : {}) })
  }

  const shell = await buildShellPackage(opened, sourceNumbers.map((number) => shellPages.get(number)!))
  const safety = await validateTemplateUpload(shell, { fileName: 'native-shell.pptx' })
  const reopened = await openPptx(shell)
  if (reopened.deck.slides.length !== sourceNumbers.length) {
    throw new Error('sanitized template did not reopen with all selected source pages')
  }
  const manifest = parseThemeManifest({
    schemaVersion: 1,
    id: mapping.id, name: mapping.name, version: mapping.version, description: mapping.description,
    source: 'user-json',
    canvas: { width: CANVAS_WIDTH, height: CANVAS_HEIGHT, aspectRatio: '16:9' },
    tokens: 'tokens.json',
    layoutFamily: 'builtin-constrained-v1',
    capabilities: ['native-object-copy-v1'],
    localObjectTemplate: { file: 'native-shell.pptx', sha256: hash(shell), templates },
  }, 'user-json')
  parseThemeTokens(tokens)

  await mkdir(dirname(output), { recursive: true })
  await mkdir(output)
  await mkdir(join(output, 'assets'))
  const json = (value: unknown) => `${JSON.stringify(value, null, 2)}\n`
  await Promise.all([
    writeFile(join(output, 'assets', 'native-shell.pptx'), shell),
    writeFile(join(output, 'manifest.json'), json(manifest), 'utf8'),
    writeFile(join(output, 'tokens.json'), json(tokens), 'utf8'),
    writeFile(join(output, 'provenance.json'), json({
      sourceSha256: hash(bytes), shellSha256: hash(shell), selectedPages: copyReceipt, safety,
    }), 'utf8'),
  ])
  return { path: output, id: manifest.id, version: manifest.version, copiedPages: copyReceipt }
}
