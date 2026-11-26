/**
 * Pure, renderer-agnostic guard for deciding whether a raster image remains
 * legible after it is placed with `contain` in a constrained media frame.
 *
 * It deliberately does not inspect pixels or mutate a slide plan. Callers can
 * use `eligible` to remove unsafe side-by-side candidates and use `status` to
 * queue borderline media for rendered visual review.
 */
export type MediaLayoutKind = 'primary' | 'grid' | 'side' | 'full'

export interface MediaReadabilityThresholds {
  /** Images at or above this width / height ratio are treated as wide. */
  wideRatio: number
  /** Minimum contained height for a single primary image. */
  minPrimaryDisplayedHeight: number
  /** Minimum contained height for each image in a grid. */
  minGridDisplayedHeight: number
  /** Minimum displayed-area / media-frame-area ratio. */
  minFrameUtilization: number
}

export const DEFAULT_MEDIA_READABILITY_THRESHOLDS: Readonly<MediaReadabilityThresholds> = Object.freeze({
  wideRatio: 2.4,
  minPrimaryDisplayedHeight: 220,
  minGridDisplayedHeight: 160,
  minFrameUtilization: 0.42,
})

export interface MediaReadabilityInput {
  imageWidth?: number | null
  imageHeight?: number | null
  frameWidth: number
  frameHeight: number
  layout: MediaLayoutKind
  thresholds?: Partial<MediaReadabilityThresholds>
}

export type MediaReadabilityStatus = 'pass' | 'needsVisualReview'

export interface MediaReadabilityAssessment {
  /** This module always evaluates the non-cropping placement mode. */
  fit: 'contain'
  ratio?: number
  displayedWidth?: number
  displayedHeight?: number
  frameUtilization?: number
  /** Whether the layout can remain in the candidate set. */
  eligible: boolean
  status: MediaReadabilityStatus
  reasons: string[]
  thresholds: MediaReadabilityThresholds
}

function isPositiveFinite(value: number | null | undefined): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value > 0
}

function resolvedThresholds(overrides: Partial<MediaReadabilityThresholds> | undefined): MediaReadabilityThresholds {
  const resolved: MediaReadabilityThresholds = { ...DEFAULT_MEDIA_READABILITY_THRESHOLDS }
  if (!overrides) return resolved

  for (const key of Object.keys(resolved) as Array<keyof MediaReadabilityThresholds>) {
    const value = overrides[key]
    if (isPositiveFinite(value)) resolved[key] = value
  }
  return resolved
}

function minimumDisplayedHeight(layout: MediaLayoutKind, thresholds: MediaReadabilityThresholds): number {
  return layout === 'grid' ? thresholds.minGridDisplayedHeight : thresholds.minPrimaryDisplayedHeight
}

/**
 * Evaluate one image-frame pair using contain geometry.
 *
 * Contain is an invariant: the displayed dimensions never exceed the frame,
 * and the image ratio is preserved. Unknown intrinsic image dimensions cannot
 * establish readability and therefore always require a visual review.
 */
export function assessMediaReadability(input: MediaReadabilityInput): MediaReadabilityAssessment {
  const thresholds = resolvedThresholds(input.thresholds)
  const reasons: string[] = []
  const imageWidth = input.imageWidth
  const imageHeight = input.imageHeight
  const frameWidth = input.frameWidth
  const frameHeight = input.frameHeight
  const validImage = isPositiveFinite(imageWidth) && isPositiveFinite(imageHeight)
  const validFrame = isPositiveFinite(frameWidth) && isPositiveFinite(frameHeight)

  if (!validImage) reasons.push('image dimensions are unknown or invalid')
  if (!validFrame) reasons.push('media frame dimensions are unknown or invalid')
  if (!validImage || !validFrame) {
    return {
      fit: 'contain',
      eligible: true,
      status: 'needsVisualReview',
      reasons,
      thresholds,
    }
  }

  const ratio = imageWidth / imageHeight
  const scale = Math.min(frameWidth / imageWidth, frameHeight / imageHeight)
  const displayedWidth = imageWidth * scale
  const displayedHeight = imageHeight * scale
  const frameUtilization = (displayedWidth * displayedHeight) / (frameWidth * frameHeight)
  const requiredHeight = minimumDisplayedHeight(input.layout, thresholds)
  const isWide = ratio >= thresholds.wideRatio
  const heightBelowMinimum = displayedHeight < requiredHeight
  const utilizationBelowMinimum = frameUtilization < thresholds.minFrameUtilization

  if (input.layout === 'side' && isWide) {
    reasons.push(`image ratio ${ratio.toFixed(2)} is wide for a side layout (threshold ${thresholds.wideRatio.toFixed(2)})`)
  }
  if (heightBelowMinimum) {
    reasons.push(`displayed height ${displayedHeight.toFixed(1)} is below the ${requiredHeight.toFixed(1)} minimum`)
  }
  if (utilizationBelowMinimum) {
    reasons.push(`frame utilization ${frameUtilization.toFixed(3)} is below the ${thresholds.minFrameUtilization.toFixed(3)} minimum`)
  }

  const sideFailure = input.layout === 'side' && (isWide || heightBelowMinimum || utilizationBelowMinimum)
  return {
    fit: 'contain',
    ratio,
    displayedWidth,
    displayedHeight,
    frameUtilization,
    eligible: !sideFailure,
    status: reasons.length === 0 ? 'pass' : 'needsVisualReview',
    reasons,
    thresholds,
  }
}
