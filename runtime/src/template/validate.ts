import JSZip from 'jszip'
import {
  TemplateValidationError,
  type TemplateSafetyLimits,
  type TemplateSafetyReport,
  type TemplateUploadOptions,
} from './contracts.ts'

const MIB = 1024 * 1024

export const DEFAULT_TEMPLATE_SAFETY_LIMITS: TemplateSafetyLimits = Object.freeze({
  maxInputBytes: 64 * MIB,
  maxEntries: 4096,
  maxSingleEntryUncompressedBytes: 32 * MIB,
  maxTotalUncompressedBytes: 128 * MIB,
  maxCompressionRatio: 100,
  maxPathLength: 512,
})

interface ZipCentralEntry {
  path: string
  directory: boolean
  compressedBytes: number
  uncompressedBytes: number
}

interface ZipPreflight {
  entries: ZipCentralEntry[]
  totalUncompressedBytes: number
  largestEntryUncompressedBytes: number
}

function fail(code: ConstructorParameters<typeof TemplateValidationError>[0], message: string): never {
  throw new TemplateValidationError(code, message)
}

function readU16(bytes: Uint8Array, offset: number): number {
  if (offset < 0 || offset + 2 > bytes.length) fail('INVALID_ZIP', 'ZIP field exceeds the uploaded bytes')
  return bytes[offset]! | (bytes[offset + 1]! << 8)
}

function readU32(bytes: Uint8Array, offset: number): number {
  if (offset < 0 || offset + 4 > bytes.length) fail('INVALID_ZIP', 'ZIP field exceeds the uploaded bytes')
  return (
    bytes[offset]! |
    (bytes[offset + 1]! << 8) |
    (bytes[offset + 2]! << 16) |
    (bytes[offset + 3]! << 24)
  ) >>> 0
}

function hasSignature(bytes: Uint8Array, offset: number, signature: number): boolean {
  return offset >= 0 && offset + 4 <= bytes.length && readU32(bytes, offset) === signature
}

function decodeZipPath(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    fail('ZIP_PATH_INVALID', 'ZIP entry name is not valid UTF-8')
  }
}

function assertSafeZipPath(path: string, limits: TemplateSafetyLimits): void {
  if (!path || path.length > limits.maxPathLength) {
    fail('ZIP_PATH_INVALID', 'ZIP entry path is empty or exceeds the configured limit')
  }
  if (path.includes('\\') || path.includes('\u0000') || /^[\\/]/.test(path) || /^[A-Za-z]:/.test(path)) {
    fail('ZIP_PATH_INVALID', `ZIP entry path is not package-relative: ${path}`)
  }
  const directory = path.endsWith('/')
  const parts = path.split('/')
  if (directory) parts.pop()
  if (!parts.length || parts.some((part) => !part || part === '.' || part === '..')) {
    fail('ZIP_PATH_INVALID', `ZIP entry path traverses outside the package: ${path}`)
  }
  if (/[\u0000-\u001f\u007f]/.test(path)) {
    fail('ZIP_PATH_INVALID', `ZIP entry path contains a control character: ${path}`)
  }
}

function resolveLimits(overrides?: Partial<TemplateSafetyLimits>): TemplateSafetyLimits {
  const limits = { ...DEFAULT_TEMPLATE_SAFETY_LIMITS, ...overrides }
  for (const [key, value] of Object.entries(limits)) {
    if (!Number.isFinite(value) || value <= 0) {
      throw new Error(`invalid template safety limit ${key}`)
    }
  }
  return limits
}

/** Locate the end-of-central-directory record without asking JSZip to inflate any entry. */
function findEocdOffset(bytes: Uint8Array): number {
  const minOffset = Math.max(0, bytes.length - 65_557)
  for (let offset = bytes.length - 22; offset >= minOffset; offset -= 1) {
    if (!hasSignature(bytes, offset, 0x06054b50)) continue
    const commentLength = readU16(bytes, offset + 20)
    if (offset + 22 + commentLength === bytes.length) return offset
  }
  fail('INVALID_ZIP', 'ZIP end-of-central-directory record is missing or malformed')
}

/**
 * Inspect central-directory metadata first. This deliberately rejects ZIP64 and
 * multi-disk packages: a PowerPoint template should not need either, and
 * rejecting them keeps all arithmetic bounded before decompression.
 */
function preflightZip(bytes: Uint8Array, limits: TemplateSafetyLimits): ZipPreflight {
  const eocd = findEocdOffset(bytes)
  const diskNumber = readU16(bytes, eocd + 4)
  const centralDisk = readU16(bytes, eocd + 6)
  const entriesOnDisk = readU16(bytes, eocd + 8)
  const totalEntries = readU16(bytes, eocd + 10)
  const centralSize = readU32(bytes, eocd + 12)
  const centralOffset = readU32(bytes, eocd + 16)

  if (diskNumber !== 0 || centralDisk !== 0 || entriesOnDisk !== totalEntries) {
    fail('ZIP_MULTI_DISK_NOT_ALLOWED', 'multi-disk ZIP packages are not accepted for templates')
  }
  if (totalEntries === 0xffff || centralSize === 0xffffffff || centralOffset === 0xffffffff) {
    fail('ZIP64_NOT_ALLOWED', 'ZIP64 packages are not accepted for templates')
  }
  if (totalEntries > limits.maxEntries) {
    fail('ZIP_ENTRY_LIMIT_EXCEEDED', `ZIP has ${totalEntries} entries; limit is ${limits.maxEntries}`)
  }
  if (centralOffset > eocd || centralSize > eocd - centralOffset) {
    fail('INVALID_ZIP', 'ZIP central directory points outside the package')
  }

  const entries: ZipCentralEntry[] = []
  const seen = new Set<string>()
  let cursor = centralOffset
  let totalUncompressedBytes = 0
  let largestEntryUncompressedBytes = 0

  for (let index = 0; index < totalEntries; index += 1) {
    if (!hasSignature(bytes, cursor, 0x02014b50)) fail('INVALID_ZIP', 'ZIP central-directory entry is malformed')
    const flags = readU16(bytes, cursor + 8)
    const compressedBytes = readU32(bytes, cursor + 20)
    const uncompressedBytes = readU32(bytes, cursor + 24)
    const nameLength = readU16(bytes, cursor + 28)
    const extraLength = readU16(bytes, cursor + 30)
    const commentLength = readU16(bytes, cursor + 32)
    const diskStart = readU16(bytes, cursor + 34)
    const localHeaderOffset = readU32(bytes, cursor + 42)
    const recordEnd = cursor + 46 + nameLength + extraLength + commentLength

    if (recordEnd > centralOffset + centralSize) fail('INVALID_ZIP', 'ZIP central-directory entry exceeds the directory')
    if ((flags & 0x0001) !== 0) fail('ZIP_ENCRYPTED_NOT_ALLOWED', 'encrypted ZIP entries are not accepted')
    if (diskStart !== 0 || compressedBytes === 0xffffffff || uncompressedBytes === 0xffffffff || localHeaderOffset === 0xffffffff) {
      fail('ZIP64_NOT_ALLOWED', 'ZIP64 or split ZIP entry metadata is not accepted')
    }

    const path = decodeZipPath(bytes.subarray(cursor + 46, cursor + 46 + nameLength))
    assertSafeZipPath(path, limits)
    const pathKey = path.toLocaleLowerCase('en-US')
    if (seen.has(pathKey)) fail('ZIP_DUPLICATE_PATH', `ZIP contains a duplicate entry path: ${path}`)
    seen.add(pathKey)

    if (uncompressedBytes > limits.maxSingleEntryUncompressedBytes) {
      fail('ZIP_ENTRY_TOO_LARGE', `ZIP entry ${path} exceeds the per-entry uncompressed limit`)
    }
    totalUncompressedBytes += uncompressedBytes
    if (totalUncompressedBytes > limits.maxTotalUncompressedBytes) {
      fail('ZIP_TOTAL_TOO_LARGE', 'ZIP entries exceed the total uncompressed limit')
    }
    if (uncompressedBytes > 0) {
      if (compressedBytes === 0 || uncompressedBytes / compressedBytes > limits.maxCompressionRatio) {
        fail('ZIP_COMPRESSION_RATIO_EXCEEDED', `ZIP entry ${path} exceeds the compression-ratio limit`)
      }
    }

    // A central-directory record and its local header must agree on the path. This
    // blocks ZIP name-confusion attacks before JSZip sees the package.
    if (localHeaderOffset >= centralOffset || !hasSignature(bytes, localHeaderOffset, 0x04034b50)) {
      fail('INVALID_ZIP', `ZIP entry ${path} has no valid local header`)
    }
    const localNameLength = readU16(bytes, localHeaderOffset + 26)
    const localExtraLength = readU16(bytes, localHeaderOffset + 28)
    const localNameStart = localHeaderOffset + 30
    const localDataStart = localNameStart + localNameLength + localExtraLength
    if (localDataStart > centralOffset || localDataStart + compressedBytes > centralOffset) {
      fail('INVALID_ZIP', `ZIP entry ${path} has compressed data outside the package body`)
    }
    const localPath = decodeZipPath(bytes.subarray(localNameStart, localNameStart + localNameLength))
    if (localPath !== path) fail('ZIP_PATH_INVALID', `ZIP local and central paths differ for ${path}`)

    const directory = path.endsWith('/')
    entries.push({ path, directory, compressedBytes, uncompressedBytes })
    largestEntryUncompressedBytes = Math.max(largestEntryUncompressedBytes, uncompressedBytes)
    cursor = recordEnd
  }

  if (cursor !== centralOffset + centralSize) fail('INVALID_ZIP', 'ZIP central-directory size does not match its entries')
  return { entries, totalUncompressedBytes, largestEntryUncompressedBytes }
}

function checkFileName(fileName: string | undefined): void {
  if (!fileName) return
  const normalized = fileName.trim().toLocaleLowerCase('en-US')
  if (normalized.endsWith('.pptm')) fail('PPTM_NOT_ALLOWED', 'macro-enabled .pptm templates are not accepted')
  if (!normalized.endsWith('.pptx')) fail('UNSUPPORTED_FILE_TYPE', 'only .pptx templates are accepted')
}

function assertSafeEntryNames(entries: ZipCentralEntry[]): void {
  for (const { path, directory } of entries) {
    if (directory) continue
    const normalized = path.toLocaleLowerCase('en-US')
    if (/^ppt\/vba(?:project|data)\.(?:bin|xml)$/.test(normalized)) {
      fail('MACRO_NOT_ALLOWED', `template contains a VBA part: ${path}`)
    }
    if (/^ppt\/activex\//.test(normalized) || /^ppt\/ctrlprops\//.test(normalized)) {
      fail('ACTIVEX_NOT_ALLOWED', `template contains an ActiveX part: ${path}`)
    }
    if (/^ppt\/embeddings\//.test(normalized)) {
      fail('EMBEDDED_OBJECT_NOT_ALLOWED', `template contains an embedded object: ${path}`)
    }
  }
}

function readAttribute(tag: string, name: string): string | undefined {
  const match = new RegExp(`\\b${name}\\s*=\\s*(["'])([\\s\\S]*?)\\1`, 'i').exec(tag)
  return match?.[2]
}

function relationshipOwnerPath(relsPath: string): string | undefined {
  if (relsPath === '_rels/.rels') return ''
  const match = /^(.*)\/_rels\/([^/]+)\.rels$/i.exec(relsPath)
  return match ? `${match[1]}/${match[2]}` : undefined
}

function resolveInternalTarget(ownerPath: string, target: string): string | undefined {
  if (!target || target.includes('\\') || target.startsWith('/') || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(target) || target.startsWith('//')) {
    return undefined
  }
  const parts = ownerPath ? ownerPath.split('/').slice(0, -1) : []
  for (const part of target.split('/')) {
    if (!part || part === '.') continue
    if (part === '..') {
      if (!parts.length) return undefined
      parts.pop()
      continue
    }
    if (part === '.' || /[\u0000-\u001f\u007f]/.test(part)) return undefined
    parts.push(part)
  }
  return parts.join('/') || undefined
}

async function assertSafeRelationships(zip: JSZip, entryPaths: Map<string, string>): Promise<number> {
  let relationshipCount = 0
  for (const path of entryPaths.values()) {
    if (!/(?:^|\/)_(?:rels)\/.*\.rels$/i.test(path)) continue
    const ownerPath = relationshipOwnerPath(path)
    if (ownerPath === undefined) fail('RELATIONSHIP_TARGET_INVALID', `cannot resolve relationship owner for ${path}`)
    const file = zip.file(path)
    if (!file) fail('MISSING_REQUIRED_PART', `ZIP entry disappeared during inspection: ${path}`)
    const xml = await file.async('string')
    for (const match of xml.matchAll(/<Relationship\b[^>]*>/gi)) {
      relationshipCount += 1
      const tag = match[0]
      const type = readAttribute(tag, 'Type') ?? ''
      const target = readAttribute(tag, 'Target') ?? ''
      const targetMode = readAttribute(tag, 'TargetMode')
      if (targetMode?.toLocaleLowerCase('en-US') === 'external') {
        fail('EXTERNAL_RELATIONSHIP_NOT_ALLOWED', `template contains an external relationship in ${path}`)
      }
      if (/(?:vbaproject|oleobject|activex|\/control$|\/package$)/i.test(type)) {
        if (/activex|\/control$/i.test(type)) fail('ACTIVEX_NOT_ALLOWED', `template relationship is an ActiveX/control relationship in ${path}`)
        if (/oleobject|\/package$/i.test(type)) fail('OLE_NOT_ALLOWED', `template relationship is an OLE/package relationship in ${path}`)
        fail('MACRO_NOT_ALLOWED', `template relationship is a VBA relationship in ${path}`)
      }
      const resolved = resolveInternalTarget(ownerPath, target)
      if (!resolved) fail('RELATIONSHIP_TARGET_INVALID', `template relationship target is invalid in ${path}`)
      if (!entryPaths.has(resolved.toLocaleLowerCase('en-US'))) {
        fail('RELATIONSHIP_TARGET_MISSING', `template relationship target is missing: ${resolved}`)
      }
    }
  }
  return relationshipCount
}

async function assertRequiredPptxParts(zip: JSZip): Promise<void> {
  for (const path of ['[Content_Types].xml', '_rels/.rels', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels']) {
    if (!zip.file(path)) fail('MISSING_REQUIRED_PART', `PPTX is missing required part ${path}`)
  }
  const contentTypes = await zip.file('[Content_Types].xml')!.async('string')
  if (!/^\s*<\?xml[^>]*\?>\s*<Types\b/.test(contentTypes) || !/<\/Types>\s*$/.test(contentTypes)) {
    fail('INVALID_CONTENT_TYPES', '[Content_Types].xml is not a valid Types document')
  }
  if (/(?:macroenabled|vbaproject)/i.test(contentTypes)) {
    fail('MACRO_NOT_ALLOWED', '[Content_Types].xml declares a macro-enabled content type')
  }
  if (/oleobject/i.test(contentTypes)) {
    fail('OLE_NOT_ALLOWED', '[Content_Types].xml declares an OLE content type')
  }
  if (/activex/i.test(contentTypes)) {
    fail('ACTIVEX_NOT_ALLOWED', '[Content_Types].xml declares an ActiveX content type')
  }
  if (!/presentationml\.presentation\.main\+xml/i.test(contentTypes)) {
    fail('INVALID_CONTENT_TYPES', '[Content_Types].xml does not declare a presentation main part')
  }
}

/**
 * Validate an uploaded `.pptx` before it reaches GenOffice's parser.
 *
 * The function either returns a report for a safe ordinary PPTX or throws a
 * TemplateValidationError. There is intentionally no "warning and continue"
 * mode: imported templates must fail closed.
 */
export async function validateTemplateUpload(
  bytes: Uint8Array,
  options: TemplateUploadOptions = {},
): Promise<TemplateSafetyReport> {
  const limits = resolveLimits(options.limits)
  checkFileName(options.fileName)
  if (!bytes.byteLength) fail('EMPTY_UPLOAD', 'template upload is empty')
  if (bytes.byteLength > limits.maxInputBytes) {
    fail('INPUT_TOO_LARGE', `template upload exceeds the ${limits.maxInputBytes}-byte limit`)
  }

  const preflight = preflightZip(bytes, limits)
  assertSafeEntryNames(preflight.entries)
  const entryPaths = new Map(
    preflight.entries
      .filter((entry) => !entry.directory)
      .map((entry) => [entry.path.toLocaleLowerCase('en-US'), entry.path]),
  )

  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(bytes, { createFolders: false, checkCRC32: false })
  } catch {
    fail('INVALID_ZIP', 'ZIP package cannot be opened after safety preflight')
  }
  await assertRequiredPptxParts(zip)
  const relationshipCount = await assertSafeRelationships(zip, entryPaths)

  return {
    schemaVersion: 1,
    archiveBytes: bytes.byteLength,
    entryCount: preflight.entries.filter((entry) => !entry.directory).length,
    totalUncompressedBytes: preflight.totalUncompressedBytes,
    largestEntryUncompressedBytes: preflight.largestEntryUncompressedBytes,
    relationshipCount,
    limits,
    blockedFeatures: {
      macros: false,
      ole: false,
      activeX: false,
      embeddings: false,
      externalRelationships: 0,
    },
  }
}

export function isTemplateValidationError(value: unknown): value is TemplateValidationError {
  return value instanceof TemplateValidationError
}
