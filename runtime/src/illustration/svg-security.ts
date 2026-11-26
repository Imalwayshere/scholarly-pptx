import { createHash } from 'node:crypto'
import { Resvg } from '@resvg/resvg-js'
import { XMLParser, XMLValidator } from 'fast-xml-parser'

export const SVG_SANITIZER_VERSION = 'trainppt-safe-svg-v1'
export const SVG_RASTERIZER_VERSION = '@resvg/resvg-js@2.6.2'

export const MAX_SVG_INPUT_BYTES = 100 * 1024

const MAX_MODEL_RESPONSE_BYTES = 128 * 1024
const MAX_PALETTE_COLORS = 16
const MAX_ELEMENTS = 160
const MAX_DEPTH = 8
const MAX_ATTRIBUTES_PER_ELEMENT = 16
const MAX_PATH_COMMANDS = 800
const MAX_TOTAL_PATH_BYTES = 48 * 1024
const MAX_POINTS_PER_ELEMENT = 512
const MAX_ABSOLUTE_COORDINATE = 100_000
const MAX_RENDER_DIMENSION = 2_400
const MAX_RENDER_PIXELS = 4_000_000

const ELEMENTS = new Set(['svg', 'g', 'path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon'])
const DRAWABLE_ELEMENTS = new Set(['path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon'])
const COMMON_ATTRIBUTES = new Set([
  'fill',
  'stroke',
  'stroke-width',
  'opacity',
  'fill-opacity',
  'stroke-opacity',
  'stroke-linecap',
  'stroke-linejoin',
  'stroke-dasharray',
  'fill-rule',
])
const ELEMENT_ATTRIBUTES: Record<string, ReadonlySet<string>> = {
  svg: new Set(['xmlns', 'viewBox', 'width', 'height', 'preserveAspectRatio', ...COMMON_ATTRIBUTES]),
  g: COMMON_ATTRIBUTES,
  path: new Set(['d', ...COMMON_ATTRIBUTES]),
  rect: new Set(['x', 'y', 'width', 'height', 'rx', 'ry', ...COMMON_ATTRIBUTES]),
  circle: new Set(['cx', 'cy', 'r', ...COMMON_ATTRIBUTES]),
  ellipse: new Set(['cx', 'cy', 'rx', 'ry', ...COMMON_ATTRIBUTES]),
  line: new Set(['x1', 'y1', 'x2', 'y2', ...COMMON_ATTRIBUTES]),
  polyline: new Set(['points', ...COMMON_ATTRIBUTES]),
  polygon: new Set(['points', ...COMMON_ATTRIBUTES]),
}
const NUMERIC_ATTRIBUTES = new Set([
  'x',
  'y',
  'x1',
  'y1',
  'x2',
  'y2',
  'cx',
  'cy',
  'r',
  'rx',
  'ry',
  'width',
  'height',
  'stroke-width',
  'opacity',
  'fill-opacity',
  'stroke-opacity',
])
const NON_NEGATIVE_ATTRIBUTES = new Set(['r', 'rx', 'ry', 'width', 'height', 'stroke-width'])
const OPACITY_ATTRIBUTES = new Set(['opacity', 'fill-opacity', 'stroke-opacity'])
const PATH_DATA_PATTERN = /^[MmLlHhVvCcSsQqTtAaZz0-9eE+.,\-\s]+$/
const NUMBER_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/
const LIST_PATTERN = /^[0-9eE+.,\-\s]+$/
const HEX_COLOR_PATTERN = /^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/
const FORBIDDEN_MARKUP_PATTERN = /<!|<\?|<\s*\/?\s*(?:script|style|text|foreignObject|image|use|animate|animateTransform|animateMotion|set|filter|fe[A-Za-z0-9]*)\b/i
const FORBIDDEN_ATTRIBUTE_PATTERN = /\s(?:on[a-z]+|href|xlink:href|style|class|id|filter|mask|clip-path)\s*=/i
const FORBIDDEN_VALUE_PATTERN = /(?:url\s*\(|data\s*:|https?\s*:|javascript\s*:|vbscript\s*:|file\s*:|\\\\|\/\/)/i

type OrderedXmlNode = Record<string, unknown> & { ':@'?: Record<string, unknown> }

export type SvgResponseFormat = 'json' | 'svg'

export interface SecureSvgRenderOptions {
  palette: string[]
  width: number
  height: number
}

export interface SecureSvgRenderResult {
  sanitizedSvg: string
  svgBytes: Uint8Array
  pngBytes: Uint8Array
  svgSha256: string
  pngSha256: string
  width: number
  height: number
}

export class SvgSecurityError extends Error {
  readonly code: string

  constructor(code: string, message: string) {
    super(message)
    this.name = 'SvgSecurityError'
    this.code = code
  }
}

interface SanitizeContext {
  palette: Map<string, string>
  width: number
  height: number
  elementCount: number
  totalPathBytes: number
}

interface PaintContext {
  fill: string
  stroke: string
}

function reject(code: string, message: string): never {
  throw new SvgSecurityError(code, message)
}

function sha256(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex')
}

function validateRasterizedPng(bytes: Uint8Array, width: number, height: number): void {
  const buffer = Buffer.from(bytes)
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10])
  if (buffer.length < 33 || !buffer.subarray(0, 8).equals(signature)) {
    reject('invalid_png', 'Offline rasterizer did not return a valid PNG')
  }
  if (buffer.toString('ascii', 12, 16) !== 'IHDR') reject('invalid_png', 'Rasterized PNG is missing IHDR metadata')
  if (buffer.readUInt32BE(16) !== width || buffer.readUInt32BE(20) !== height) {
    reject('invalid_png', 'Rasterized PNG dimensions do not match the fixed SVG canvas')
  }
  const colorType = buffer[25]
  if (colorType !== 4 && colorType !== 6) {
    reject('invalid_png', 'Rasterized PNG must retain an alpha channel for a transparent background')
  }
}

function validateRasterizedPixels(pixels: Uint8Array, width: number, height: number): void {
  const expected = width * height * 4
  if (pixels.byteLength !== expected) reject('invalid_png', 'Rasterized RGBA pixel buffer has an unexpected size')
  let transparent = 0
  let painted = 0
  for (let offset = 3; offset < pixels.byteLength; offset += 4) {
    const alpha = pixels[offset]!
    if (alpha <= 8) transparent += 1
    if (alpha >= 16) painted += 1
  }
  const pixelCount = width * height
  if (transparent / pixelCount < 0.1) {
    reject('opaque_background', 'Generated illustration must leave at least 10% of the canvas fully transparent')
  }
  if (painted / pixelCount < 0.002) {
    reject('blank_illustration', 'Generated illustration does not contain enough visible artwork')
  }
}

function utf8Bytes(value: string): number {
  return Buffer.byteLength(value, 'utf8')
}

function normalizeColor(value: string): string {
  const match = value.trim().match(HEX_COLOR_PATTERN)
  if (!match) reject('invalid_palette', 'Palette colors must use three- or six-digit hexadecimal notation')
  const digits = match[1]!
  const expanded = digits.length === 3 ? [...digits].map((part) => `${part}${part}`).join('') : digits
  return `#${expanded.toUpperCase()}`
}

function buildPalette(colors: string[]): Map<string, string> {
  if (!Array.isArray(colors) || colors.length === 0 || colors.length > MAX_PALETTE_COLORS) {
    reject('invalid_palette', `Palette must contain between 1 and ${MAX_PALETTE_COLORS} colors`)
  }
  const result = new Map<string, string>()
  for (const color of colors) {
    if (typeof color !== 'string') reject('invalid_palette', 'Palette colors must be strings')
    const normalized = normalizeColor(color)
    result.set(normalized.toLowerCase(), normalized)
  }
  return result
}

function validateRenderSize(width: number, height: number): void {
  if (!Number.isInteger(width) || !Number.isInteger(height) || width <= 0 || height <= 0) {
    reject('invalid_canvas', 'SVG render dimensions must be positive integers')
  }
  if (width > MAX_RENDER_DIMENSION || height > MAX_RENDER_DIMENSION || width * height > MAX_RENDER_PIXELS) {
    reject('invalid_canvas', 'SVG render dimensions exceed the offline rasterizer limit')
  }
}

function requireBoundedSvg(svg: string): string {
  if (typeof svg !== 'string') reject('invalid_svg', 'SVG input must be a string')
  if (utf8Bytes(svg) > MAX_SVG_INPUT_BYTES) reject('svg_too_large', 'SVG input exceeds the 100 KiB limit')
  const trimmed = svg.trim()
  if (!trimmed.startsWith('<svg') || !trimmed.endsWith('</svg>')) {
    reject('invalid_svg', 'Expected one plain SVG document without prose or Markdown fences')
  }
  if (FORBIDDEN_MARKUP_PATTERN.test(trimmed)) reject('forbidden_markup', 'SVG contains forbidden markup')
  if (FORBIDDEN_ATTRIBUTE_PATTERN.test(trimmed)) reject('forbidden_attribute', 'SVG contains a forbidden attribute')
  if (trimmed.includes('&')) reject('forbidden_entity', 'SVG entities are not allowed')
  return trimmed
}

/**
 * Extracts an SVG string from a strict JSON object shaped exactly as {"svg":"..."}.
 * Markdown fences, extra keys, arrays, null, and trailing prose are rejected.
 */
export function extractSvgFromStrictJson(response: string): string {
  if (typeof response !== 'string') reject('invalid_response', 'Model response must be a string')
  if (utf8Bytes(response) > MAX_MODEL_RESPONSE_BYTES) reject('response_too_large', 'Model response exceeds the size limit')
  let parsed: unknown
  try {
    parsed = JSON.parse(response)
  } catch {
    reject('invalid_json', 'Model response must be strict JSON without Markdown fences')
  }
  if (parsed === null || Array.isArray(parsed) || typeof parsed !== 'object') {
    reject('invalid_json_shape', 'Model response must be an object shaped exactly as {"svg":"..."}')
  }
  const record = parsed as Record<string, unknown>
  const keys = Object.keys(record)
  if (keys.length !== 1 || keys[0] !== 'svg' || typeof record.svg !== 'string') {
    reject('invalid_json_shape', 'Model response must contain only one string field named svg')
  }
  return requireBoundedSvg(record.svg)
}

/** Extracts a plain SVG response; wrappers, XML declarations, and surrounding prose are rejected. */
export function extractPlainSvg(response: string): string {
  if (typeof response !== 'string') reject('invalid_response', 'Model response must be a string')
  if (utf8Bytes(response) > MAX_SVG_INPUT_BYTES) reject('svg_too_large', 'SVG input exceeds the 100 KiB limit')
  return requireBoundedSvg(response)
}

export function extractSvgResponse(response: string, format: SvgResponseFormat): string {
  if (format === 'json') return extractSvgFromStrictJson(response)
  if (format === 'svg') return extractPlainSvg(response)
  return reject('invalid_response_format', 'SVG response format must be json or svg')
}

function orderedNodeName(node: OrderedXmlNode): string {
  const names = Object.keys(node).filter((key) => key !== ':@')
  if (names.length !== 1) reject('invalid_svg_tree', 'Each SVG node must contain exactly one element')
  return names[0]!
}

function escapeAttribute(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

function parseNumber(value: string, name: string): number {
  const trimmed = value.trim()
  if (!NUMBER_PATTERN.test(trimmed)) reject('invalid_number', `Attribute ${name} must be a finite number`)
  const number = Number(trimmed)
  if (!Number.isFinite(number) || Math.abs(number) > MAX_ABSOLUTE_COORDINATE) {
    reject('invalid_number', `Attribute ${name} exceeds the numeric limit`)
  }
  if (NON_NEGATIVE_ATTRIBUTES.has(name) && number < 0) {
    reject('invalid_number', `Attribute ${name} cannot be negative`)
  }
  if (OPACITY_ATTRIBUTES.has(name) && (number < 0 || number > 1)) {
    reject('invalid_number', `Attribute ${name} must be between 0 and 1`)
  }
  if (name === 'stroke-width' && number > 100) {
    reject('invalid_number', 'Attribute stroke-width exceeds the rendering limit')
  }
  return number
}

function sanitizeNumber(value: string, name: string): string {
  const number = parseNumber(value, name)
  return Object.is(number, -0) ? '0' : String(number)
}

function numericTokens(value: string, name: string): number[] {
  if (!LIST_PATTERN.test(value)) reject('invalid_number_list', `Attribute ${name} contains invalid characters`)
  const tokens = value.trim().split(/[\s,]+/).filter(Boolean)
  if (tokens.length === 0) reject('invalid_number_list', `Attribute ${name} cannot be empty`)
  return tokens.map((token) => parseNumber(token, name))
}

function sanitizePoints(value: string): string {
  const values = numericTokens(value, 'points')
  if (values.length < 4 || values.length % 2 !== 0 || values.length / 2 > MAX_POINTS_PER_ELEMENT) {
    reject('complexity_limit', 'Polyline and polygon points must contain a bounded set of coordinate pairs')
  }
  return values.map((value) => (Object.is(value, -0) ? '0' : String(value))).join(' ')
}

function sanitizeDashArray(value: string): string {
  if (value.trim().toLowerCase() === 'none') return 'none'
  const values = numericTokens(value, 'stroke-dasharray')
  if (values.length > 32 || values.some((number) => number < 0)) {
    reject('complexity_limit', 'Stroke dash arrays exceed the allowed complexity')
  }
  return values.map(String).join(' ')
}

function sanitizePathData(value: string, context: SanitizeContext): string {
  const trimmed = value.trim().replace(/\s+/g, ' ')
  if (!trimmed || !PATH_DATA_PATTERN.test(trimmed)) reject('invalid_path', 'Path data contains unsupported syntax')
  const commandCount = (trimmed.match(/[MmLlHhVvCcSsQqTtAaZz]/g) || []).length
  if (commandCount === 0 || commandCount > MAX_PATH_COMMANDS) {
    reject('complexity_limit', 'Path command count exceeds the allowed complexity')
  }
  const numbers = trimmed.match(/[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/g) || []
  for (const number of numbers) parseNumber(number, 'd')
  context.totalPathBytes += utf8Bytes(trimmed)
  if (context.totalPathBytes > MAX_TOTAL_PATH_BYTES) reject('complexity_limit', 'Total path data exceeds the allowed complexity')
  return trimmed
}

function sanitizeColor(value: string, context: SanitizeContext, name: string): string {
  const trimmed = value.trim()
  if (trimmed.toLowerCase() === 'none') return 'none'
  const normalized = normalizeColor(trimmed)
  const paletteColor = context.palette.get(normalized.toLowerCase())
  if (!paletteColor) reject('color_not_allowed', `Attribute ${name} uses a color outside the supplied palette`)
  return paletteColor
}

function sanitizeAttribute(name: string, rawValue: unknown, context: SanitizeContext): string {
  if (typeof rawValue !== 'string' && typeof rawValue !== 'number') {
    reject('invalid_attribute', `Attribute ${name} must have a scalar value`)
  }
  const value = String(rawValue)
  if (name === 'xmlns') {
    if (value !== 'http://www.w3.org/2000/svg') reject('invalid_namespace', 'Only the standard SVG namespace is allowed')
    return value
  }
  if (FORBIDDEN_VALUE_PATTERN.test(value)) reject('forbidden_value', `Attribute ${name} contains a forbidden value`)
  if (name === 'fill' || name === 'stroke') return sanitizeColor(value, context, name)
  if (NUMERIC_ATTRIBUTES.has(name)) return sanitizeNumber(value, name)
  if (name === 'points') return sanitizePoints(value)
  if (name === 'd') return sanitizePathData(value, context)
  if (name === 'stroke-dasharray') return sanitizeDashArray(value)
  if (name === 'stroke-linecap') {
    if (!['butt', 'round', 'square'].includes(value)) reject('invalid_attribute', 'Unsupported stroke-linecap value')
    return value
  }
  if (name === 'stroke-linejoin') {
    if (!['miter', 'round', 'bevel'].includes(value)) reject('invalid_attribute', 'Unsupported stroke-linejoin value')
    return value
  }
  if (name === 'fill-rule') {
    if (!['nonzero', 'evenodd'].includes(value)) reject('invalid_attribute', 'Unsupported fill-rule value')
    return value
  }
  return value
}

function validateRequiredGeometry(name: string, attributes: Map<string, string>): void {
  const requirements: Record<string, string[]> = {
    path: ['d'],
    rect: ['x', 'y', 'width', 'height'],
    circle: ['cx', 'cy', 'r'],
    ellipse: ['cx', 'cy', 'rx', 'ry'],
    line: ['x1', 'y1', 'x2', 'y2'],
    polyline: ['points'],
    polygon: ['points'],
  }
  for (const required of requirements[name] || []) {
    if (!attributes.has(required)) reject('missing_attribute', `Element ${name} requires attribute ${required}`)
  }
}

function serializeNode(
  node: OrderedXmlNode,
  context: SanitizeContext,
  depth: number,
  inheritedPaint: PaintContext,
): string {
  if (depth > MAX_DEPTH) reject('complexity_limit', 'SVG nesting depth exceeds the allowed complexity')
  const name = orderedNodeName(node)
  if (name === '#text') {
    const text = node[name]
    if (typeof text === 'string' && text.trim() === '') return ''
    return reject('forbidden_text', 'Visible text is not allowed in generated illustrations')
  }
  if (!ELEMENTS.has(name)) reject('forbidden_element', `SVG element ${name} is not allowed`)
  if (name === 'svg' && depth !== 0) reject('forbidden_element', 'Nested SVG elements are not allowed')
  context.elementCount += 1
  if (context.elementCount > MAX_ELEMENTS) reject('complexity_limit', 'SVG element count exceeds the allowed complexity')

  const rawAttributes = node[':@'] || {}
  const attributeEntries = Object.entries(rawAttributes)
  if (attributeEntries.length > MAX_ATTRIBUTES_PER_ELEMENT) {
    reject('complexity_limit', `Element ${name} has too many attributes`)
  }
  const allowedAttributes = ELEMENT_ATTRIBUTES[name]!
  const attributes = new Map<string, string>()
  for (const [attributeName, rawValue] of attributeEntries) {
    if (/^on/i.test(attributeName) || !allowedAttributes.has(attributeName)) {
      reject('forbidden_attribute', `Attribute ${attributeName} is not allowed on ${name}`)
    }
    attributes.set(attributeName, sanitizeAttribute(attributeName, rawValue, context))
  }

  if (name === 'svg') {
    const expectedViewBox = `0 0 ${context.width} ${context.height}`
    if (attributes.get('viewBox') !== expectedViewBox) {
      reject('invalid_viewbox', `Root viewBox must be exactly ${expectedViewBox}`)
    }
    if (attributes.has('xmlns') && attributes.get('xmlns') !== 'http://www.w3.org/2000/svg') {
      reject('invalid_namespace', 'Only the standard SVG namespace is allowed')
    }
    if (attributes.has('width') && Number(attributes.get('width')) !== context.width) {
      reject('invalid_canvas', 'Root width must match the requested fixed canvas')
    }
    if (attributes.has('height') && Number(attributes.get('height')) !== context.height) {
      reject('invalid_canvas', 'Root height must match the requested fixed canvas')
    }
    if (attributes.has('preserveAspectRatio') && attributes.get('preserveAspectRatio') !== 'xMidYMid meet') {
      reject('invalid_aspect_ratio', 'Root preserveAspectRatio must be xMidYMid meet')
    }
    attributes.set('xmlns', 'http://www.w3.org/2000/svg')
    attributes.set('viewBox', expectedViewBox)
    attributes.set('width', String(context.width))
    attributes.set('height', String(context.height))
    attributes.set('preserveAspectRatio', 'xMidYMid meet')
  }

  validateRequiredGeometry(name, attributes)
  const paint: PaintContext = {
    fill: attributes.get('fill') ?? inheritedPaint.fill,
    stroke: attributes.get('stroke') ?? inheritedPaint.stroke,
  }
  if (DRAWABLE_ELEMENTS.has(name)) {
    const visible = name === 'line' ? paint.stroke !== 'none' : paint.fill !== 'none' || paint.stroke !== 'none'
    if (!visible) reject('missing_paint', `Element ${name} must use a palette fill or stroke`)
  }

  const childrenValue = node[name]
  if (!Array.isArray(childrenValue)) reject('invalid_svg_tree', `Element ${name} has an invalid child collection`)
  if (DRAWABLE_ELEMENTS.has(name) && childrenValue.some((child) => {
    const childName = orderedNodeName(child as OrderedXmlNode)
    return childName !== '#text' || String((child as OrderedXmlNode)[childName]).trim() !== ''
  })) {
    reject('invalid_svg_tree', `Drawable element ${name} cannot contain child elements`)
  }
  const children = childrenValue
    .map((child) => serializeNode(child as OrderedXmlNode, context, depth + 1, paint))
    .join('')
  const serializedAttributes = [...attributes.entries()]
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([attributeName, value]) => ` ${attributeName}="${escapeAttribute(value)}"`)
    .join('')
  if (!children && name !== 'svg' && name !== 'g') return `<${name}${serializedAttributes}/>`
  return `<${name}${serializedAttributes}>${children}</${name}>`
}

/**
 * Validates and deterministically reconstructs a small, text-free, palette-bound SVG.
 * The returned string is safe to pass to the local rasterizer; the original input is not retained.
 */
export function sanitizeIllustrationSvg(svg: string, options: SecureSvgRenderOptions): string {
  validateRenderSize(options.width, options.height)
  const bounded = requireBoundedSvg(svg)
  const validation = XMLValidator.validate(bounded, { allowBooleanAttributes: false })
  if (validation !== true) reject('invalid_xml', 'SVG is not well-formed XML')

  const parser = new XMLParser({
    preserveOrder: true,
    ignoreAttributes: false,
    attributeNamePrefix: '',
    allowBooleanAttributes: false,
    processEntities: false,
    trimValues: false,
    parseTagValue: false,
    parseAttributeValue: false,
    maxNestedTags: MAX_DEPTH + 2,
  })
  let parsed: unknown
  try {
    parsed = parser.parse(bounded)
  } catch {
    reject('invalid_xml', 'SVG could not be parsed safely')
  }
  if (!Array.isArray(parsed) || parsed.length !== 1) reject('invalid_svg_tree', 'SVG must contain exactly one root element')
  const root = parsed[0] as OrderedXmlNode
  if (orderedNodeName(root) !== 'svg') reject('invalid_svg_tree', 'SVG root element must be svg')

  const context: SanitizeContext = {
    palette: buildPalette(options.palette),
    width: options.width,
    height: options.height,
    elementCount: 0,
    totalPathBytes: 0,
  }
  return serializeNode(root, context, 0, { fill: 'none', stroke: 'none' })
}

/** Validates, sanitizes, and rasterizes an SVG to a transparent PNG without network access. */
export async function sanitizeAndRasterizeSvg(
  svg: string,
  options: SecureSvgRenderOptions,
): Promise<SecureSvgRenderResult> {
  const sanitizedSvg = sanitizeIllustrationSvg(svg, options)
  const svgBytes = new TextEncoder().encode(sanitizedSvg)
  let pngBytes: Uint8Array
  try {
    const renderer = new Resvg(sanitizedSvg, {
      background: 'rgba(0, 0, 0, 0)',
      fitTo: { mode: 'original' },
    })
    const rendered = renderer.render()
    validateRasterizedPixels(rendered.pixels, options.width, options.height)
    pngBytes = rendered.asPng()
    validateRasterizedPng(pngBytes, options.width, options.height)
  } catch (error) {
    if (error instanceof SvgSecurityError) throw error
    return reject('rasterization_failed', 'Sanitized SVG could not be rasterized')
  }
  return {
    sanitizedSvg,
    svgBytes,
    pngBytes,
    svgSha256: sha256(svgBytes),
    pngSha256: sha256(pngBytes),
    width: options.width,
    height: options.height,
  }
}

/** Parses a strict model response and immediately discards the wrapper after secure rendering. */
export async function sanitizeAndRasterizeSvgResponse(
  response: string,
  format: SvgResponseFormat,
  options: SecureSvgRenderOptions,
): Promise<SecureSvgRenderResult> {
  const svg = extractSvgResponse(response, format)
  return sanitizeAndRasterizeSvg(svg, options)
}
