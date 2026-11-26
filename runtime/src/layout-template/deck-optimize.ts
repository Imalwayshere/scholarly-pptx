/**
 * Deterministic, deck-level layout sequence optimization.
 *
 * This module deliberately depends on a small injected candidate contract so
 * it can be integrated before the richer layout-recipe schema is finalized.
 * Candidate eligibility remains the caller's responsibility; this optimizer
 * only enforces semantic equivalence and deck-level diversity.
 */

export interface DeckLayoutCandidate {
  layoutId: string
  /** A coarse visual outline such as single, two-column, media-full, or stacked. */
  silhouette: string
  /** Candidates may only replace one another when this stable semantic key matches. */
  semanticKey?: string
  /** Higher is better. The value must be finite; ties are resolved canonically. */
  baseScore?: number
  /** Exact signature treatment key; a second use is never allowed. */
  oncePerDeckKey?: string
}

export interface DeckLayoutPage {
  slideId: string
  candidates: readonly DeckLayoutCandidate[]
  /** A user/upstream hard override. It is never changed to improve diversity. */
  hardLockedLayoutId?: string
  /** When present, candidates with another or missing semantic key are ineligible. */
  requiredSemanticKey?: string
}

export interface DeckLayoutOptimizationOptions {
  maxSameLayoutRun?: number
  maxSameSilhouetteRun?: number
  /** Soft cost applied for each repeated layout transition within the hard limit. */
  repeatLayoutPenalty?: number
  /** Soft cost applied for each repeated silhouette transition within the hard limit. */
  repeatSilhouettePenalty?: number
  /**
   * `error` preserves the diversity limits as hard constraints. `best-effort`
   * is intended for diagnostic or migration use and reports every relaxation.
   */
  onUnsatisfiable?: 'error' | 'best-effort'
}

export type DeckLayoutSelectionSource = 'automatic' | 'hard-lock' | 'single-candidate' | 'best-effort'

export interface OptimizedDeckLayoutSelection {
  slideId: string
  layoutId: string
  silhouette: string
  semanticKey?: string
  baseScore: number
  source: DeckLayoutSelectionSource
}

export interface DeckLayoutDiversityViolation {
  slideId: string
  pageIndex: number
  kind: 'layout-run' | 'silhouette-run'
  key: string
  actualRun: number
  limit: number
  /** Hard locks and a sole eligible candidate are explicit policy exceptions. */
  reason: Exclude<DeckLayoutSelectionSource, 'automatic'>
  allowedException: boolean
}

export interface OptimizedDeckLayoutResult {
  selections: OptimizedDeckLayoutSelection[]
  violations: DeckLayoutDiversityViolation[]
  /** True when every violation is an explicit hard-lock or sole-candidate exception. */
  constraintsSatisfied: boolean
  score: number
}

export class DeckLayoutOptimizationError extends Error {
  readonly slideId?: string

  constructor(message: string, slideId?: string) {
    super(message)
    this.name = 'DeckLayoutOptimizationError'
    this.slideId = slideId
  }
}

interface CanonicalPage {
  slideId: string
  candidates: DeckLayoutCandidate[]
  forcedSource?: 'hard-lock' | 'single-candidate'
}

interface PathState {
  selections: OptimizedDeckLayoutSelection[]
  violations: DeckLayoutDiversityViolation[]
  score: number
  pathKey: string
  lastLayoutId?: string
  layoutRun: number
  lastSilhouette?: string
  silhouetteRun: number
  usedOncePerDeck: string[]
}

const DEFAULT_OPTIONS: Required<DeckLayoutOptimizationOptions> = {
  maxSameLayoutRun: 2,
  maxSameSilhouetteRun: 3,
  repeatLayoutPenalty: 0.25,
  repeatSilhouettePenalty: 0.08,
  onUnsatisfiable: 'error',
}

function compareCanonicalText(left: string, right: string): number {
  if (left === right) return 0
  return left < right ? -1 : 1
}

function positiveInteger(value: number, name: string): number {
  if (!Number.isInteger(value) || value < 1) {
    throw new DeckLayoutOptimizationError(`${name} must be a positive integer`)
  }
  return value
}

function nonNegativeFinite(value: number, name: string): number {
  if (!Number.isFinite(value) || value < 0) {
    throw new DeckLayoutOptimizationError(`${name} must be a non-negative finite number`)
  }
  return value
}

function normalizedOptions(options: DeckLayoutOptimizationOptions): Required<DeckLayoutOptimizationOptions> {
  const merged = { ...DEFAULT_OPTIONS, ...options }
  return {
    ...merged,
    maxSameLayoutRun: positiveInteger(merged.maxSameLayoutRun, 'maxSameLayoutRun'),
    maxSameSilhouetteRun: positiveInteger(merged.maxSameSilhouetteRun, 'maxSameSilhouetteRun'),
    repeatLayoutPenalty: nonNegativeFinite(merged.repeatLayoutPenalty, 'repeatLayoutPenalty'),
    repeatSilhouettePenalty: nonNegativeFinite(merged.repeatSilhouettePenalty, 'repeatSilhouettePenalty'),
  }
}

function canonicalCandidate(candidate: DeckLayoutCandidate, slideId: string): DeckLayoutCandidate {
  const layoutId = candidate.layoutId.trim()
  const silhouette = candidate.silhouette.trim()
  if (!layoutId) throw new DeckLayoutOptimizationError(`${slideId}: candidate layoutId must not be empty`, slideId)
  if (!silhouette) throw new DeckLayoutOptimizationError(`${slideId}: candidate ${layoutId} silhouette must not be empty`, slideId)
  const baseScore = candidate.baseScore ?? 0
  if (!Number.isFinite(baseScore)) {
    throw new DeckLayoutOptimizationError(`${slideId}: candidate ${layoutId} baseScore must be finite`, slideId)
  }
  const oncePerDeckKey = candidate.oncePerDeckKey?.trim()
  if (candidate.oncePerDeckKey !== undefined && !oncePerDeckKey) {
    throw new DeckLayoutOptimizationError(`${slideId}: candidate ${layoutId} oncePerDeckKey must not be empty`, slideId)
  }
  return {
    layoutId,
    silhouette,
    ...(candidate.semanticKey === undefined ? {} : { semanticKey: candidate.semanticKey }),
    baseScore,
    ...(oncePerDeckKey ? { oncePerDeckKey } : {}),
  }
}

function canonicalPage(page: DeckLayoutPage): CanonicalPage {
  const slideId = page.slideId.trim()
  if (!slideId) throw new DeckLayoutOptimizationError('slideId must not be empty')

  const byLayoutId = new Map<string, DeckLayoutCandidate>()
  for (const rawCandidate of page.candidates) {
    const candidate = canonicalCandidate(rawCandidate, slideId)
    const previous = byLayoutId.get(candidate.layoutId)
    if (previous) {
      const same = previous.silhouette === candidate.silhouette
        && previous.semanticKey === candidate.semanticKey
        && previous.baseScore === candidate.baseScore
        && previous.oncePerDeckKey === candidate.oncePerDeckKey
      if (!same) {
        throw new DeckLayoutOptimizationError(
          `${slideId}: duplicate candidate ${candidate.layoutId} has conflicting metadata`,
          slideId,
        )
      }
      continue
    }
    byLayoutId.set(candidate.layoutId, candidate)
  }

  let candidates = [...byLayoutId.values()]
  if (page.requiredSemanticKey !== undefined) {
    candidates = candidates.filter((candidate) => candidate.semanticKey === page.requiredSemanticKey)
  }
  candidates.sort((a, b) => compareCanonicalText(a.layoutId, b.layoutId) || compareCanonicalText(a.silhouette, b.silhouette))

  if (candidates.length === 0) {
    const suffix = page.requiredSemanticKey === undefined
      ? ''
      : ` for semantic key ${page.requiredSemanticKey}`
    throw new DeckLayoutOptimizationError(`${slideId}: no eligible layout candidates${suffix}`, slideId)
  }

  if (page.hardLockedLayoutId) {
    const locked = candidates.find((candidate) => candidate.layoutId === page.hardLockedLayoutId)
    if (!locked) {
      throw new DeckLayoutOptimizationError(
        `${slideId}: hard-locked layout ${page.hardLockedLayoutId} is not an eligible candidate`,
        slideId,
      )
    }
    return { slideId, candidates: [locked], forcedSource: 'hard-lock' }
  }

  return {
    slideId,
    candidates,
    ...(candidates.length === 1 ? { forcedSource: 'single-candidate' as const } : {}),
  }
}

function stateKey(state: PathState): string {
  return [state.lastLayoutId ?? '', state.layoutRun, state.lastSilhouette ?? '', state.silhouetteRun, state.usedOncePerDeck.join('\u0003')].join('\u0001')
}

function unallowedViolationCount(state: PathState): number {
  return state.violations.reduce((count, violation) => count + (violation.allowedException ? 0 : 1), 0)
}

/** Return a negative value when `left` is the better deterministic state. */
function compareStates(left: PathState, right: PathState): number {
  const leftUnallowed = unallowedViolationCount(left)
  const rightUnallowed = unallowedViolationCount(right)
  if (leftUnallowed !== rightUnallowed) return leftUnallowed - rightUnallowed
  if (left.violations.length !== right.violations.length) return left.violations.length - right.violations.length
  if (left.score !== right.score) return right.score - left.score
  return compareCanonicalText(left.pathKey, right.pathKey)
}

function transition(
  previous: PathState,
  page: CanonicalPage,
  candidate: DeckLayoutCandidate,
  pageIndex: number,
  options: Required<DeckLayoutOptimizationOptions>,
  bestEffort: boolean,
): PathState | undefined {
  if (candidate.oncePerDeckKey && previous.usedOncePerDeck.includes(candidate.oncePerDeckKey)) return undefined
  const layoutRun = previous.lastLayoutId === candidate.layoutId ? previous.layoutRun + 1 : 1
  const silhouetteRun = previous.lastSilhouette === candidate.silhouette ? previous.silhouetteRun + 1 : 1
  const exceedsLayout = layoutRun > options.maxSameLayoutRun
  const exceedsSilhouette = silhouetteRun > options.maxSameSilhouetteRun
  const source: DeckLayoutSelectionSource = bestEffort
    ? 'best-effort'
    : page.forcedSource ?? 'automatic'
  const mayViolate = source !== 'automatic'
  if ((exceedsLayout || exceedsSilhouette) && !mayViolate) return undefined

  const violations = [...previous.violations]
  if (exceedsLayout) {
    violations.push({
      slideId: page.slideId,
      pageIndex,
      kind: 'layout-run',
      key: candidate.layoutId,
      actualRun: layoutRun,
      limit: options.maxSameLayoutRun,
      reason: source as Exclude<DeckLayoutSelectionSource, 'automatic'>,
      allowedException: source === 'hard-lock' || source === 'single-candidate',
    })
  }
  if (exceedsSilhouette) {
    violations.push({
      slideId: page.slideId,
      pageIndex,
      kind: 'silhouette-run',
      key: candidate.silhouette,
      actualRun: silhouetteRun,
      limit: options.maxSameSilhouetteRun,
      reason: source as Exclude<DeckLayoutSelectionSource, 'automatic'>,
      allowedException: source === 'hard-lock' || source === 'single-candidate',
    })
  }

  const repeatsLayout = previous.lastLayoutId === candidate.layoutId
  const repeatsSilhouette = previous.lastSilhouette === candidate.silhouette
  const score = previous.score
    + (candidate.baseScore ?? 0)
    - (repeatsLayout ? options.repeatLayoutPenalty : 0)
    - (repeatsSilhouette ? options.repeatSilhouettePenalty : 0)
  const selection: OptimizedDeckLayoutSelection = {
    slideId: page.slideId,
    layoutId: candidate.layoutId,
    silhouette: candidate.silhouette,
    ...(candidate.semanticKey === undefined ? {} : { semanticKey: candidate.semanticKey }),
    baseScore: candidate.baseScore ?? 0,
    source,
  }
  const pathKey = previous.pathKey ? `${previous.pathKey}\u0002${candidate.layoutId}` : candidate.layoutId
  return {
    selections: [...previous.selections, selection],
    violations,
    score,
    pathKey,
    lastLayoutId: candidate.layoutId,
    layoutRun,
    lastSilhouette: candidate.silhouette,
    silhouetteRun,
    usedOncePerDeck: candidate.oncePerDeckKey
      ? [...previous.usedOncePerDeck, candidate.oncePerDeckKey].sort(compareCanonicalText)
      : previous.usedOncePerDeck,
  }
}

function nextStates(
  states: Iterable<PathState>,
  page: CanonicalPage,
  pageIndex: number,
  options: Required<DeckLayoutOptimizationOptions>,
  bestEffort: boolean,
): Map<string, PathState> {
  const next = new Map<string, PathState>()
  for (const previous of states) {
    for (const candidate of page.candidates) {
      const candidateState = transition(previous, page, candidate, pageIndex, options, bestEffort)
      if (!candidateState) continue
      const key = stateKey(candidateState)
      const incumbent = next.get(key)
      if (!incumbent || compareStates(candidateState, incumbent) < 0) next.set(key, candidateState)
    }
  }
  return next
}

/**
 * Select a globally coherent sequence while preserving per-slide semantic and
 * hard-lock constraints. The result is independent of candidate input order.
 */
export function optimizeDeckLayouts(
  pages: readonly DeckLayoutPage[],
  options: DeckLayoutOptimizationOptions = {},
): OptimizedDeckLayoutResult {
  const resolved = normalizedOptions(options)
  const canonicalPages = pages.map(canonicalPage)
  let states = new Map<string, PathState>()
  const initial: PathState = {
    selections: [],
    violations: [],
    score: 0,
    pathKey: '',
    layoutRun: 0,
    silhouetteRun: 0,
    usedOncePerDeck: [],
  }
  states.set(stateKey(initial), initial)

  for (let pageIndex = 0; pageIndex < canonicalPages.length; pageIndex += 1) {
    const page = canonicalPages[pageIndex]!
    let next = nextStates(states.values(), page, pageIndex, resolved, false)
    if (next.size === 0 && resolved.onUnsatisfiable === 'best-effort') {
      next = nextStates(states.values(), page, pageIndex, resolved, true)
    }
    if (next.size === 0) {
      throw new DeckLayoutOptimizationError(
        `${page.slideId}: no sequence can satisfy deck-level uniqueness and layout/silhouette run limits`,
        page.slideId,
      )
    }
    states = next
  }

  const best = [...states.values()].sort(compareStates)[0] ?? initial
  return {
    selections: best.selections,
    violations: best.violations,
    constraintsSatisfied: best.violations.every((violation) => violation.allowedException),
    score: best.score,
  }
}
