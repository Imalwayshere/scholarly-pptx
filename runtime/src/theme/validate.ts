import type { TextStyleRole, TypographyOverride } from '../contracts.ts'
import type {
  ThemeDecorationRole,
  ThemeColor,
  ThemeColorVariantManifest,
  ThemeDeckStructure,
  ThemeDecorations,
  ThemeGeometry,
  ThemeLocalAssetManifest,
  ThemeLocalObjectTemplateManifest,
  ThemeLocalObjectTemplateVariantManifest,
  ThemeNativeObjectTemplateManifest,
  ThemeManifest,
  ThemeMediaReadabilityTokens,
  ThemeMediaTokens,
  ThemeTokens,
} from './contracts.ts'
import { THEME_COLORS } from './contracts.ts'

const STYLE_ROLES: TextStyleRole[] = [
  'deckTitle',
  'deckSubtitle',
  'slideTitle',
  'sectionTitle',
  'sectionSubtitle',
  'bodyTitle',
  'body',
  'caption',
  'reference',
  'footer',
  'emphasis',
  'claim',
  'metricValue',
  'metricLabel',
  'navigationIndex',
  'sectionIndex',
  'callout',
  'quote',
  'limitation',
]

export const DEFAULT_MEDIA_READABILITY: ThemeMediaReadabilityTokens = Object.freeze({
  wideRatio: 2.4,
  minPrimaryDisplayedHeight: 220,
  minGridDisplayedHeight: 160,
  minFrameUtilization: 0.42,
})

function record(value: unknown): Record<string, unknown> | undefined {
  return value && typeof value === 'object' && !Array.isArray(value) ? (value as Record<string, unknown>) : undefined
}

function string(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim()) throw new Error(`${name} must be a non-empty string`)
  return value.trim()
}

function number(value: unknown, name: string, minimum = 0): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < minimum) {
    throw new Error(`${name} must be a finite number >= ${minimum}`)
  }
  return value
}

function color(value: unknown, name: string): string {
  const result = string(value, name).replace(/^#/, '')
  if (!/^[0-9a-f]{6}$/i.test(result)) throw new Error(`${name} must be a #RRGGBB color`)
  return `#${result.toUpperCase()}`
}

function relativeFile(value: unknown, name: string): string | undefined {
  if (value === undefined) return undefined
  const result = string(value, name).replace(/\\/g, '/')
  if (result.startsWith('/') || result.includes('..') || result.includes(':')) throw new Error(`${name} must be a safe relative path`)
  return result
}

function capabilities(value: unknown): string[] | undefined {
  if (value === undefined) return undefined
  if (!Array.isArray(value)) throw new Error('manifest.capabilities must be an array')
  const result = value.map((item, index) => string(item, `manifest.capabilities[${index}]`))
  if (result.some((item) => !/^[a-z0-9][a-z0-9-]{0,63}$/.test(item))) {
    throw new Error('manifest.capabilities entries must be lowercase slugs')
  }
  if (new Set(result).size !== result.length) throw new Error('manifest.capabilities must not contain duplicates')
  return result
}

function deckStructure(value: unknown): ThemeDeckStructure | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (!source) throw new Error('manifest.deckStructure must be an object')
  const standaloneContents = source.standaloneContents
  if (standaloneContents !== 'keep' && standaloneContents !== 'omit-when-section-navigation') {
    throw new Error('manifest.deckStructure.standaloneContents must be keep or omit-when-section-navigation')
  }
  return { standaloneContents }
}

function localAssets(value: unknown): Record<string, ThemeLocalAssetManifest> | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (!source) throw new Error('manifest.localAssets must be an object')
  const result: Record<string, ThemeLocalAssetManifest> = {}
  for (const [key, raw] of Object.entries(source)) {
    if (!/^[a-z0-9][a-z0-9-]{0,63}$/.test(key)) {
      throw new Error(`manifest.localAssets key ${key} must be a lowercase slug`)
    }
    const asset = record(raw)
    if (!asset) throw new Error(`manifest.localAssets.${key} must be an object`)
    const file = relativeFile(asset.file, `manifest.localAssets.${key}.file`)
    if (!file || file.includes('/')) {
      throw new Error(`manifest.localAssets.${key}.file must be a filename without directories`)
    }
    const sha256 = string(asset.sha256, `manifest.localAssets.${key}.sha256`).toUpperCase()
    if (!/^[0-9A-F]{64}$/.test(sha256)) {
      throw new Error(`manifest.localAssets.${key}.sha256 must be 64 hexadecimal characters`)
    }
    const mime = asset.mime
    if (mime !== 'image/png' && mime !== 'image/jpeg') {
      throw new Error(`manifest.localAssets.${key}.mime must be image/png or image/jpeg`)
    }
    result[key] = {
      file,
      sha256,
      mime,
      width: number(asset.width, `manifest.localAssets.${key}.width`, 1),
      height: number(asset.height, `manifest.localAssets.${key}.height`, 1),
      alt: string(asset.alt, `manifest.localAssets.${key}.alt`),
    }
  }
  return result
}

function positiveInteger(value: unknown, name: string, maximum: number): number {
  const result = number(value, name, 1)
  if (!Number.isInteger(result) || result > maximum) {
    throw new Error(`${name} must be an integer between 1 and ${maximum}`)
  }
  return result
}

function slug(value: string, name: string): string {
  if (!/^[a-z0-9][a-z0-9-]{0,63}$/.test(value)) throw new Error(`${name} must be a lowercase slug`)
  return value
}

function localObjectTemplate(value: unknown): ThemeLocalObjectTemplateManifest | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (!source) throw new Error('manifest.localObjectTemplate must be an object')
  const file = relativeFile(source.file, 'manifest.localObjectTemplate.file')
  if (!file || file.includes('/') || !file.toLowerCase().endsWith('.pptx')) {
    throw new Error('manifest.localObjectTemplate.file must be a .pptx filename without directories')
  }
  const sha256 = string(source.sha256, 'manifest.localObjectTemplate.sha256').toUpperCase()
  if (!/^[0-9A-F]{64}$/.test(sha256)) {
    throw new Error('manifest.localObjectTemplate.sha256 must be 64 hexadecimal characters')
  }
  const rawTemplates = record(source.templates)
  if (!rawTemplates || Object.keys(rawTemplates).length === 0) {
    throw new Error('manifest.localObjectTemplate.templates must be a non-empty object')
  }
  if (Object.keys(rawTemplates).length > 32) {
    throw new Error('manifest.localObjectTemplate.templates exceeds the 32-template limit')
  }

  const templates: Record<string, ThemeNativeObjectTemplateManifest> = {}
  for (const [templateId, rawTemplate] of Object.entries(rawTemplates)) {
    slug(templateId, `manifest.localObjectTemplate.templates key ${templateId}`)
    const template = record(rawTemplate)
    if (!template) throw new Error(`manifest.localObjectTemplate.templates.${templateId} must be an object`)
    const rawBindings = record(template.bindings)
    if (!rawBindings) throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings must be an object`)
    const bindings: ThemeNativeObjectTemplateManifest['bindings'] = {}
    for (const [slot, rawBinding] of Object.entries(rawBindings)) {
      slug(slot, `manifest.localObjectTemplate.templates.${templateId}.bindings key ${slot}`)
      const binding = record(rawBinding)
      if (!binding) throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings.${slot} must be an object`)
      const mode = binding.mode
      if (mode !== 'replace-entire' && mode !== 'replace-run' && mode !== 'replace-run-tail') {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.mode is unsupported`)
      }
      const runIndex = binding.runIndex === undefined
        ? undefined
        : positiveInteger(Number(binding.runIndex) + 1, `manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.runIndex+1`, 256) - 1
      if (mode !== 'replace-entire' && runIndex === undefined) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.runIndex is required`)
      }
      if (binding.preserveLeadingWhitespace !== undefined && typeof binding.preserveLeadingWhitespace !== 'boolean') {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.preserveLeadingWhitespace must be boolean`)
      }
      if (mode === 'replace-entire' && binding.preserveLeadingWhitespace) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.preserveLeadingWhitespace requires a run mode`)
      }
      if (binding.descendantText !== undefined && binding.descendantShapeId !== undefined) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.bindings.${slot} must use only one descendant selector`)
      }
      bindings[slot] = {
        shapeId: positiveInteger(binding.shapeId, `manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.shapeId`, 1_000_000),
        ...(binding.descendantText === undefined
          ? {}
          : { descendantText: string(binding.descendantText, `manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.descendantText`) }),
        ...(binding.descendantShapeId === undefined
          ? {}
          : {
              descendantShapeId: positiveInteger(
                binding.descendantShapeId,
                `manifest.localObjectTemplate.templates.${templateId}.bindings.${slot}.descendantShapeId`,
                1_000_000,
              ),
            }),
        mode,
        ...(runIndex === undefined ? {} : { runIndex }),
        ...(binding.preserveLeadingWhitespace === undefined
          ? {}
          : { preserveLeadingWhitespace: binding.preserveLeadingWhitespace }),
      }
    }

    let keepShapeIds: number[] | undefined
    if (template.keepShapeIds !== undefined) {
      if (!Array.isArray(template.keepShapeIds) || template.keepShapeIds.length === 0) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.keepShapeIds must be a non-empty array`)
      }
      keepShapeIds = template.keepShapeIds.map((value, index) => (
        positiveInteger(value, `manifest.localObjectTemplate.templates.${templateId}.keepShapeIds[${index}]`, 1_000_000)
      ))
      if (new Set(keepShapeIds).size !== keepShapeIds.length) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.keepShapeIds must not contain duplicates`)
      }
    }

    let excludeShapeIds: number[] | undefined
    if (template.excludeShapeIds !== undefined) {
      if (keepShapeIds || !Array.isArray(template.excludeShapeIds) || template.excludeShapeIds.length === 0) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.excludeShapeIds requires a non-empty array without keepShapeIds`)
      }
      excludeShapeIds = template.excludeShapeIds.map((value, index) => (
        positiveInteger(value, `manifest.localObjectTemplate.templates.${templateId}.excludeShapeIds[${index}]`, 1_000_000)
      ))
      if (new Set(excludeShapeIds).size !== excludeShapeIds.length) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.excludeShapeIds must not contain duplicates`)
      }
      if (Object.values(bindings).some((binding) => excludeShapeIds!.includes(binding.shapeId))) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.excludeShapeIds must not exclude a bound shape`)
      }
    }

    let inheritedShapeIds: number[] | undefined
    if (template.inheritedShapeIds !== undefined) {
      if (!Array.isArray(template.inheritedShapeIds) || !template.inheritedShapeIds.length) {
        throw new Error(`manifest.localObjectTemplate.templates.${templateId}.inheritedShapeIds must be a non-empty array`)
      }
      inheritedShapeIds = template.inheritedShapeIds.map((value, index) =>
        positiveInteger(value, `manifest.localObjectTemplate.templates.${templateId}.inheritedShapeIds[${index}]`, 1_000_000))
    }

    let placements: ThemeNativeObjectTemplateManifest['placements']
    if (template.placements !== undefined) {
      const rawPlacements = record(template.placements)
      if (!rawPlacements) throw new Error(`manifest.localObjectTemplate.templates.${templateId}.placements must be an object`)
      placements = {}
      for (const [slot, rawPlacement] of Object.entries(rawPlacements)) {
        slug(slot, `manifest.localObjectTemplate.templates.${templateId}.placements key ${slot}`)
        const placement = record(rawPlacement)
        if (!placement) throw new Error(`manifest.localObjectTemplate.templates.${templateId}.placements.${slot} must be an object`)
        placements[slot] = {
          shapeId: positiveInteger(placement.shapeId, `manifest.localObjectTemplate.templates.${templateId}.placements.${slot}.shapeId`, 1_000_000),
        }
      }
    }
    const brand = template.brand === undefined ? undefined : record(template.brand)
    if (template.brand !== undefined && !brand) throw new Error(`template ${templateId}.brand must be an object`)
    const box = brand && record(brand.box)
    if (brand && !box) throw new Error(`template ${templateId}.brand.box must be an object`)
    templates[templateId] = {
      sourceSlide: positiveInteger(template.sourceSlide, `manifest.localObjectTemplate.templates.${templateId}.sourceSlide`, 512),
      ...(keepShapeIds ? { keepShapeIds } : {}),
      ...(excludeShapeIds ? { excludeShapeIds } : {}),
      ...(inheritedShapeIds ? { inheritedShapeIds } : {}),
      bindings,
      ...(placements ? { placements } : {}),
      ...(box ? { brand: {
        ...(brand?.shapeId === undefined ? {} : { shapeId: positiveInteger(brand.shapeId, 'brand.shapeId', 1_000_000) }),
        box: {
          x: number(box.x, 'brand.box.x', 0), y: number(box.y, 'brand.box.y', 0),
          w: number(box.w, 'brand.box.w', 1), h: number(box.h, 'brand.box.h', 1),
        },
      } } : {}),
    }
  }
  return { file, sha256, templates }
}

function themeColor(value: unknown, name: string): ThemeColor {
  if (typeof value !== 'string' || !THEME_COLORS.includes(value as ThemeColor)) {
    throw new Error(`${name} must be red, blue, green, or purple`)
  }
  return value as ThemeColor
}

function localObjectTemplateVariant(
  value: unknown,
  name: string,
): ThemeLocalObjectTemplateVariantManifest | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (!source) throw new Error(`${name} must be an object`)
  if (source.templates !== undefined) {
    const parsed = localObjectTemplate(source)
    if (!parsed) throw new Error(`${name} must be an object`)
    return parsed
  }
  const file = relativeFile(source.file, `${name}.file`)
  if (!file || file.includes('/') || !file.toLowerCase().endsWith('.pptx')) {
    throw new Error(`${name}.file must be a .pptx filename without directories`)
  }
  const sha256 = string(source.sha256, `${name}.sha256`).toUpperCase()
  if (!/^[0-9A-F]{64}$/.test(sha256)) {
    throw new Error(`${name}.sha256 must be 64 hexadecimal characters`)
  }
  return { file, sha256 }
}

function colorVariants(
  value: unknown,
): Partial<Record<ThemeColor, ThemeColorVariantManifest>> | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (!source || Object.keys(source).length === 0) {
    throw new Error('manifest.colorVariants must be a non-empty object')
  }
  const result: Partial<Record<ThemeColor, ThemeColorVariantManifest>> = {}
  for (const [rawColor, rawVariant] of Object.entries(source)) {
    const colorName = themeColor(rawColor, `manifest.colorVariants key ${rawColor}`)
    const variant = record(rawVariant)
    if (!variant) throw new Error(`manifest.colorVariants.${rawColor} must be an object`)
    result[colorName] = {
      label: string(variant.label, `manifest.colorVariants.${rawColor}.label`),
      name: variant.name === undefined ? undefined : string(variant.name, `manifest.colorVariants.${rawColor}.name`),
      description: variant.description === undefined
        ? undefined
        : string(variant.description, `manifest.colorVariants.${rawColor}.description`),
      tokens: relativeFile(variant.tokens, `manifest.colorVariants.${rawColor}.tokens`)!,
      preview: relativeFile(variant.preview, `manifest.colorVariants.${rawColor}.preview`),
      localAssets: localAssets(variant.localAssets),
      localObjectTemplate: localObjectTemplateVariant(
        variant.localObjectTemplate,
        `manifest.colorVariants.${rawColor}.localObjectTemplate`,
      ),
    }
  }
  return result
}

function typography(value: unknown): Partial<Record<TextStyleRole, TypographyOverride>> {
  const source = record(value)
  if (!source) throw new Error('tokens.typography must be an object')
  const result: Partial<Record<TextStyleRole, TypographyOverride>> = {}
  for (const role of STYLE_ROLES) {
    const raw = source[role]
    if (raw === undefined) continue
    const style = record(raw)
    if (!style) throw new Error(`tokens.typography.${role} must be an object`)
    const item: TypographyOverride = {}
    if (style.fontFamily !== undefined) item.fontFamily = string(style.fontFamily, `tokens.typography.${role}.fontFamily`)
    if (style.fontSizePt !== undefined) {
      const size = number(style.fontSizePt, `tokens.typography.${role}.fontSizePt`, 8)
      if (size > 160) throw new Error(`tokens.typography.${role}.fontSizePt must be <= 160`)
      item.fontSizePt = size
    }
    if (style.bold !== undefined) {
      if (typeof style.bold !== 'boolean') throw new Error(`tokens.typography.${role}.bold must be boolean`)
      item.bold = style.bold
    }
    if (style.color !== undefined) item.color = color(style.color, `tokens.typography.${role}.color`)
    if (style.lineHeight !== undefined) item.lineHeight = number(style.lineHeight, `tokens.typography.${role}.lineHeight`, 80)
    if (style.paragraphAfterPt !== undefined) item.paragraphAfterPt = number(style.paragraphAfterPt, `tokens.typography.${role}.paragraphAfterPt`, 0)
    result[role] = item
  }
  return result
}

function geometry(value: unknown): ThemeGeometry {
  const source = record(value)
  if (!source) throw new Error('tokens.geometry must be an object')
  const titleZone = record(source.titleZone)
  const safeArea = record(source.safeArea)
  if (!titleZone || !safeArea) throw new Error('tokens.geometry.titleZone and safeArea are required')
  const result: ThemeGeometry = {
    outerMarginX: number(source.outerMarginX, 'tokens.geometry.outerMarginX'),
    outerMarginTop: number(source.outerMarginTop, 'tokens.geometry.outerMarginTop'),
    outerMarginBottom: number(source.outerMarginBottom, 'tokens.geometry.outerMarginBottom'),
    titleZone: {
      x: number(titleZone.x, 'tokens.geometry.titleZone.x'),
      y: number(titleZone.y, 'tokens.geometry.titleZone.y'),
      w: number(titleZone.w, 'tokens.geometry.titleZone.w', 1),
      h: number(titleZone.h, 'tokens.geometry.titleZone.h', 1),
    },
    titleRuleGap: number(source.titleRuleGap, 'tokens.geometry.titleRuleGap'),
    titleToContentGap: number(source.titleToContentGap, 'tokens.geometry.titleToContentGap'),
    contentBottomY: number(source.contentBottomY, 'tokens.geometry.contentBottomY', 1),
    gutter: number(source.gutter, 'tokens.geometry.gutter'),
    gridSize: number(source.gridSize, 'tokens.geometry.gridSize', 1),
    safeArea: {
      x: number(safeArea.x, 'tokens.geometry.safeArea.x'),
      y: number(safeArea.y, 'tokens.geometry.safeArea.y'),
      w: number(safeArea.w, 'tokens.geometry.safeArea.w', 1),
      h: number(safeArea.h, 'tokens.geometry.safeArea.h', 1),
    },
  }
  if (result.titleZone.x + result.titleZone.w > 1280 || result.titleZone.y + result.titleZone.h > 720) {
    throw new Error('tokens.geometry.titleZone must fit the 1280x720 canvas')
  }
  if (result.safeArea.x + result.safeArea.w > 1280 || result.safeArea.y + result.safeArea.h > 720) {
    throw new Error('tokens.geometry.safeArea must fit the 1280x720 canvas')
  }
  if (result.contentBottomY > result.safeArea.y + result.safeArea.h) {
    throw new Error('tokens.geometry.contentBottomY must be inside safeArea')
  }
  return result
}

function media(value: unknown): ThemeMediaTokens {
  const source = record(value)
  if (!source) throw new Error('tokens.media must be an object')
  const defaultFit = source.defaultFit
  if (defaultFit !== 'contain' && defaultFit !== 'cover') throw new Error('tokens.media.defaultFit must be contain or cover')
  return {
    defaultFit,
    captionGap: number(source.captionGap, 'tokens.media.captionGap'),
    borderWidthPt: number(source.borderWidthPt, 'tokens.media.borderWidthPt'),
    borderColor: color(source.borderColor, 'tokens.media.borderColor'),
    readability: readability(source.readability),
  }
}

function readability(value: unknown): ThemeMediaReadabilityTokens {
  if (value === undefined) return { ...DEFAULT_MEDIA_READABILITY }
  const source = record(value)
  if (!source) throw new Error('tokens.media.readability must be an object')

  const wideRatio = source.wideRatio === undefined
    ? DEFAULT_MEDIA_READABILITY.wideRatio
    : number(source.wideRatio, 'tokens.media.readability.wideRatio', 1)
  if (wideRatio > 4) throw new Error('tokens.media.readability.wideRatio must be <= 4')

  const minPrimaryDisplayedHeight = source.minPrimaryDisplayedHeight === undefined
    ? DEFAULT_MEDIA_READABILITY.minPrimaryDisplayedHeight
    : number(source.minPrimaryDisplayedHeight, 'tokens.media.readability.minPrimaryDisplayedHeight', 80)
  if (minPrimaryDisplayedHeight > 720) {
    throw new Error('tokens.media.readability.minPrimaryDisplayedHeight must be <= 720')
  }

  const minGridDisplayedHeight = source.minGridDisplayedHeight === undefined
    ? DEFAULT_MEDIA_READABILITY.minGridDisplayedHeight
    : number(source.minGridDisplayedHeight, 'tokens.media.readability.minGridDisplayedHeight', 48)
  if (minGridDisplayedHeight > minPrimaryDisplayedHeight) {
    throw new Error('tokens.media.readability.minGridDisplayedHeight must be <= minPrimaryDisplayedHeight')
  }

  const minFrameUtilization = source.minFrameUtilization === undefined
    ? DEFAULT_MEDIA_READABILITY.minFrameUtilization
    : number(source.minFrameUtilization, 'tokens.media.readability.minFrameUtilization', 0.1)
  if (minFrameUtilization > 1) throw new Error('tokens.media.readability.minFrameUtilization must be <= 1')

  return { wideRatio, minPrimaryDisplayedHeight, minGridDisplayedHeight, minFrameUtilization }
}

function boundedInteger(value: unknown, name: string, maximum: number, fallback: number): number {
  if (value === undefined) return fallback
  const result = number(value, name)
  if (!Number.isInteger(result) || result > maximum) {
    throw new Error(`${name} must be an integer between 0 and ${maximum}`)
  }
  return result
}

function decoration(value: unknown, name: string): ThemeDecorations[ThemeDecorationRole] {
  const source = record(value)
  if (!source) throw new Error(`${name} must be an object`)
  const size = number(source.size, `${name}.size`, 1)
  if (size > 720) throw new Error(`${name}.size must be <= 720`)
  return { color: color(source.color, `${name}.color`), size }
}

function decorations(value: unknown): ThemeDecorations | undefined {
  if (value === undefined) return undefined
  const source = record(value)
  if (!source) throw new Error('tokens.decorations must be an object')
  if (typeof source.enabled !== 'boolean') throw new Error('tokens.decorations.enabled must be boolean')

  const result: ThemeDecorations = {
    enabled: source.enabled,
    contentMaxShapes: boundedInteger(source.contentMaxShapes, 'tokens.decorations.contentMaxShapes', 16, 2),
    specialMaxShapes: boundedInteger(source.specialMaxShapes, 'tokens.decorations.specialMaxShapes', 24, 4),
    cover: decoration(source.cover, 'tokens.decorations.cover'),
    section: decoration(source.section, 'tokens.decorations.section'),
    content: decoration(source.content, 'tokens.decorations.content'),
    list: decoration(source.list, 'tokens.decorations.list'),
    figure: decoration(source.figure, 'tokens.decorations.figure'),
    end: decoration(source.end, 'tokens.decorations.end'),
  }
  return result
}

export function parseThemeManifest(value: unknown, source: ThemeManifest['source']): ThemeManifest {
  const raw = record(value)
  if (!raw) throw new Error('theme manifest must be an object')
  if (raw.schemaVersion !== 1) throw new Error('theme manifest schemaVersion must be 1')
  const id = string(raw.id, 'manifest.id')
  if (!/^[a-z0-9][a-z0-9-]{0,63}$/.test(id)) throw new Error('manifest.id must be a lowercase slug')
  const canvas = record(raw.canvas)
  if (!canvas || canvas.width !== 1280 || canvas.height !== 720 || canvas.aspectRatio !== '16:9') {
    throw new Error('manifest.canvas must be 1280x720 16:9')
  }
  const requestedSource = raw.source
  if (requestedSource !== source) throw new Error(`manifest.source must be ${source}`)
  if (raw.layoutFamily !== 'builtin-constrained-v1') throw new Error('manifest.layoutFamily is not supported')
  const variants = colorVariants(raw.colorVariants)
  const defaultColor = raw.defaultColor === undefined
    ? undefined
    : themeColor(raw.defaultColor, 'manifest.defaultColor')
  if (variants && defaultColor === undefined) {
    throw new Error('manifest.defaultColor is required when colorVariants are configured')
  }
  if (!variants && defaultColor !== undefined) {
    throw new Error('manifest.colorVariants are required when defaultColor is configured')
  }
  if (variants && defaultColor && !variants[defaultColor]) {
    throw new Error('manifest.defaultColor must identify a configured color variant')
  }
  return {
    schemaVersion: 1,
    id,
    name: string(raw.name, 'manifest.name'),
    description: raw.description === undefined ? undefined : string(raw.description, 'manifest.description'),
    version: string(raw.version, 'manifest.version'),
    source,
    canvas: { width: 1280, height: 720, aspectRatio: '16:9' },
    tokens: relativeFile(raw.tokens, 'manifest.tokens')!,
    preview: relativeFile(raw.preview, 'manifest.preview'),
    layoutFamily: 'builtin-constrained-v1',
    capabilities: capabilities(raw.capabilities),
    deckStructure: deckStructure(raw.deckStructure),
    templatePptx: relativeFile(raw.templatePptx, 'manifest.templatePptx'),
    localAssets: localAssets(raw.localAssets),
    localObjectTemplate: localObjectTemplate(raw.localObjectTemplate),
    defaultColor,
    colorVariants: variants,
  }
}

export function parseThemeTokens(value: unknown): ThemeTokens {
  const raw = record(value)
  if (!raw) throw new Error('theme tokens must be an object')
  const colors = record(raw.colors)
  if (!colors) throw new Error('tokens.colors must be an object')
  return {
    colors: {
      background: color(colors.background, 'tokens.colors.background'),
      surface: color(colors.surface, 'tokens.colors.surface'),
      primary: color(colors.primary, 'tokens.colors.primary'),
      secondary: color(colors.secondary, 'tokens.colors.secondary'),
      text: color(colors.text, 'tokens.colors.text'),
      mutedText: color(colors.mutedText, 'tokens.colors.mutedText'),
      inverseText: color(colors.inverseText, 'tokens.colors.inverseText'),
      rule: color(colors.rule, 'tokens.colors.rule'),
    },
    typography: typography(raw.typography),
    geometry: geometry(raw.geometry),
    media: media(raw.media),
    decorations: decorations(raw.decorations),
  }
}
