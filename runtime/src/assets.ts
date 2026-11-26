import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { extname, isAbsolute, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Resvg } from '@resvg/resvg-js'
import { imageSize } from 'image-size'
import type { NormalizedAsset } from './contracts.ts'

const MAX_ASSET_BYTES = 20 * 1024 * 1024
const MAX_SVG_BYTES = 5 * 1024 * 1024
const MAX_SVG_PIXELS = 8_000_000

export interface LoadedAsset {
  bytes: Uint8Array
  ext: string
  mime: string
  width?: number
  height?: number
}

export interface AssetLoadOptions {
  allowedLocalRoots?: string[]
}

function extAndMime(src: string, contentType: string | null, bytes: Uint8Array): { ext: string; mime: string } {
  const header = bytes.subarray(0, 16)
  const ascii = Buffer.from(header).toString('ascii')
  if (header[0] === 0x89 && ascii.slice(1, 4) === 'PNG') return { ext: 'png', mime: 'image/png' }
  if (header[0] === 0xff && header[1] === 0xd8) return { ext: 'jpg', mime: 'image/jpeg' }
  if (ascii.startsWith('GIF8')) return { ext: 'gif', mime: 'image/gif' }
  if (ascii.startsWith('RIFF') && ascii.slice(8, 12) === 'WEBP') return { ext: 'webp', mime: 'image/webp' }
  if (ascii.trimStart().startsWith('<svg') || contentType?.includes('svg')) return { ext: 'svg', mime: 'image/svg+xml' }
  const suffix = extname(new URL(src, 'file:///').pathname).replace('.', '').toLowerCase()
  if (suffix === 'png') return { ext: 'png', mime: 'image/png' }
  if (suffix === 'gif') return { ext: 'gif', mime: 'image/gif' }
  if (suffix === 'webp') return { ext: 'webp', mime: 'image/webp' }
  if (suffix === 'svg') return { ext: 'svg', mime: 'image/svg+xml' }
  return { ext: 'jpg', mime: contentType?.split(';')[0] || 'image/jpeg' }
}

function dimensions(bytes: Uint8Array): { width?: number; height?: number } {
  try {
    const result = imageSize(bytes)
    return {
      width: result.width && result.width > 0 ? result.width : undefined,
      height: result.height && result.height > 0 ? result.height : undefined,
    }
  } catch {
    return {}
  }
}

function preparedImage(bytes: Uint8Array, kind: { ext: string; mime: string }, assetId: string): LoadedAsset {
  if (kind.ext !== 'svg') return { bytes, ...kind, ...dimensions(bytes) }
  if (bytes.length > MAX_SVG_BYTES) throw new Error(`SVG asset ${assetId} exceeds the safe rasterization limit`)
  let svg: string
  try {
    svg = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    throw new Error(`SVG asset ${assetId} is not UTF-8`)
  }
  if (
    /<!DOCTYPE|<script\b|<foreignObject\b|<iframe\b|<object\b|<embed\b|<\?xml-stylesheet|@import/i.test(svg) ||
    /(?:href|src)\s*=\s*["']\s*(?:https?:|file:|\/\/)/i.test(svg) ||
    /url\s*\(\s*["']?\s*(?:https?:|file:|\/\/)/i.test(svg)
  ) throw new Error(`SVG asset ${assetId} contains unsupported external or active content`)
  try {
    const options = { background: 'rgba(0, 0, 0, 0)', fitTo: { mode: 'original' as const } }
    const source = new Resvg(svg, options)
    if (source.imagesToResolve().length) throw new Error('unresolved external image')
    const width = source.width
    const height = source.height
    if (!Number.isFinite(width) || !Number.isFinite(height) || width < 1 || height < 1) {
      throw new Error('invalid canvas dimensions')
    }
    const scale = Math.min(2, 2400 / width, 1800 / height, Math.sqrt(MAX_SVG_PIXELS / (width * height)))
    if (!Number.isFinite(scale) || scale <= 0) throw new Error('invalid rasterization scale')
    const renderer = new Resvg(svg, { ...options, fitTo: { mode: 'zoom', value: scale } })
    if (renderer.imagesToResolve().length) throw new Error('unresolved external image')
    const image = renderer.render()
    if (image.width * image.height > MAX_SVG_PIXELS) throw new Error('rasterized canvas is too large')
    const png = new Uint8Array(image.asPng())
    if (png.length > MAX_ASSET_BYTES) throw new Error('rasterized PNG is too large')
    return { bytes: png, ext: 'png', mime: 'image/png', width: image.width, height: image.height }
  } catch {
    throw new Error(`SVG asset ${assetId} could not be rasterized safely`)
  }
}

function verifyPinnedSha256(asset: NormalizedAsset, bytes: Uint8Array): void {
  if (!asset.sha256) return
  const actual = createHash('sha256').update(bytes).digest('hex').toUpperCase()
  if (actual !== asset.sha256.toUpperCase()) {
    throw new Error(`${asset.id} SHA-256 mismatch: expected ${asset.sha256.toUpperCase()}, got ${actual}`)
  }
}

function localAssetPath(src: string, roots: string[]): string {
  const raw = src.startsWith('file:') ? fileURLToPath(src) : src
  const candidate = resolve(roots[0]!, raw)
  const allowed = roots.some((root) => {
    const subpath = relative(root, candidate)
    return !isAbsolute(subpath) && subpath !== '..' && !subpath.startsWith(`..${sep}`)
  })
  if (!allowed) throw new Error(`local asset is outside allowed roots: ${src}`)
  return candidate
}

export async function loadAsset(asset: NormalizedAsset, options: AssetLoadOptions = {}): Promise<LoadedAsset> {
  const src = asset.src.trim()
  if (src.startsWith('data:image/')) {
    const match = /^data:([^;,]+);base64,(.+)$/s.exec(src)
    if (!match) throw new Error(`invalid image data URL for ${asset.id}`)
    const bytes = new Uint8Array(Buffer.from(match[2]!, 'base64'))
    if (bytes.length > MAX_ASSET_BYTES) throw new Error(`${asset.id} exceeds ${MAX_ASSET_BYTES} bytes`)
    verifyPinnedSha256(asset, bytes)
    const kind = extAndMime(asset.src, match[1]!, bytes)
    return preparedImage(bytes, kind, asset.id)
  }

  const canTryLocal = src.startsWith('file:') || !/^[a-z]+:\/\//i.test(src)
  if (canTryLocal) {
    const path = localAssetPath(src, options.allowedLocalRoots ?? [process.cwd()])
    const bytes = new Uint8Array(await readFile(path))
    if (bytes.length > MAX_ASSET_BYTES) throw new Error(`${asset.id} exceeds ${MAX_ASSET_BYTES} bytes`)
    verifyPinnedSha256(asset, bytes)
    const kind = extAndMime(path, null, bytes)
    return preparedImage(bytes, kind, asset.id)
  }

  if (/^[a-z]+:/i.test(src) && !src.startsWith('file:')) throw new Error(`unsupported asset protocol for ${asset.id}`)
  throw new Error(`asset ${asset.id} was not found in the local asset directory`)
}
