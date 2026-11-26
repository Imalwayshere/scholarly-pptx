/**
 * Contracts for importing a user-supplied PPTX as a ThemePack source.
 *
 * These types deliberately describe package structure rather than visible slide
 * content. A template inspection must never need to persist the template's
 * sample copy in logs or a generated ThemeProfile.
 */

export interface TemplateSafetyLimits {
  /** Maximum uploaded ZIP size before any decompression. */
  maxInputBytes: number
  /** Maximum central-directory entries. */
  maxEntries: number
  /** Maximum uncompressed bytes represented by one entry. */
  maxSingleEntryUncompressedBytes: number
  /** Maximum sum of all uncompressed entry sizes. */
  maxTotalUncompressedBytes: number
  /** Largest allowed uncompressed/compressed ratio for a non-empty entry. */
  maxCompressionRatio: number
  /** Maximum UTF-8 entry-name length. */
  maxPathLength: number
}

export interface TemplateUploadOptions {
  /**
   * Optional original file name. The bytes remain authoritative, but when a
   * caller has a name we reject non-.pptx files before inspecting the package.
   */
  fileName?: string
  limits?: Partial<TemplateSafetyLimits>
}

export type TemplateValidationCode =
  | 'EMPTY_UPLOAD'
  | 'INPUT_TOO_LARGE'
  | 'UNSUPPORTED_FILE_TYPE'
  | 'PPTM_NOT_ALLOWED'
  | 'INVALID_ZIP'
  | 'ZIP64_NOT_ALLOWED'
  | 'ZIP_MULTI_DISK_NOT_ALLOWED'
  | 'ZIP_ENCRYPTED_NOT_ALLOWED'
  | 'ZIP_ENTRY_LIMIT_EXCEEDED'
  | 'ZIP_ENTRY_TOO_LARGE'
  | 'ZIP_TOTAL_TOO_LARGE'
  | 'ZIP_COMPRESSION_RATIO_EXCEEDED'
  | 'ZIP_PATH_INVALID'
  | 'ZIP_DUPLICATE_PATH'
  | 'MISSING_REQUIRED_PART'
  | 'INVALID_CONTENT_TYPES'
  | 'MACRO_NOT_ALLOWED'
  | 'OLE_NOT_ALLOWED'
  | 'ACTIVEX_NOT_ALLOWED'
  | 'EMBEDDED_OBJECT_NOT_ALLOWED'
  | 'EXTERNAL_RELATIONSHIP_NOT_ALLOWED'
  | 'RELATIONSHIP_TARGET_INVALID'
  | 'RELATIONSHIP_TARGET_MISSING'

export class TemplateValidationError extends Error {
  readonly code: TemplateValidationCode

  constructor(code: TemplateValidationCode, message: string) {
    super(message)
    this.name = 'TemplateValidationError'
    this.code = code
  }
}

export interface TemplateSafetyReport {
  schemaVersion: 1
  archiveBytes: number
  entryCount: number
  totalUncompressedBytes: number
  largestEntryUncompressedBytes: number
  relationshipCount: number
  limits: TemplateSafetyLimits
  blockedFeatures: {
    macros: false
    ole: false
    activeX: false
    embeddings: false
    externalRelationships: 0
  }
}

export interface TemplatePlaceholderInfo {
  /** OOXML placeholder type; omitted type is normalized to body. */
  type: string
  /** OOXML placeholder index; empty for the default title/body slot. */
  index: string
  /** Footer, date and slide-number fields are inherited chrome, not content slots. */
  functional: boolean
  /** Empty picture placeholders need a future native picture-placeholder fill API. */
  supportedForV1: boolean
}

export interface TemplateElementInfo {
  /** Stable PowerPoint cNvPr/creation-id reference, never the runtime engine id. */
  stableRef?: string
  cNvPrRef?: string
  shapeId?: number
  name?: string
  type: 'text' | 'shape' | 'picture' | 'group' | 'table' | 'chart' | 'passthrough'
  placeholder?: TemplatePlaceholderInfo
  box: { x: number; y: number; cx: number; cy: number }
  hasText: boolean
  children?: TemplateElementInfo[]
  textStyle?: { font?: string; sizePt?: number; bold?: boolean }
}

export interface TemplateMasterPartInfo {
  partPath: string
  kind: 'master' | 'layout'
  name: string
  /** Present only for a layout part. */
  masterPath?: string
  elementCount: number
  elements: TemplateElementInfo[]
  placeholders: TemplatePlaceholderInfo[]
}

export interface TemplateLayoutInfo {
  path: string
  name: string
  layoutType: string
  masterPath?: string
  /** Includes picture and functional placeholders, unlike the engine's insertion summary. */
  placeholders: TemplatePlaceholderInfo[]
}

export interface TemplateSampleSlideInfo {
  /** Original slide order in the uploaded template. */
  sourceIndex: number
  /** Stable package part used later as the exemplar-slide lookup key. */
  sourceSlidePath: string
  layoutPath?: string
  masterPath?: string
  themePath?: string
  elementCount: number
  elements: TemplateElementInfo[]
}

export interface TemplateInspection {
  schemaVersion: 1
  safety: TemplateSafetyReport
  canvas: { cx: number; cy: number }
  masters: TemplateMasterPartInfo[]
  layouts: TemplateLayoutInfo[]
  sampleSlides: TemplateSampleSlideInfo[]
}
