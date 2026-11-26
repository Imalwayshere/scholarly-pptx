import { mkdir, writeFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import type { AssetLoadOptions } from './assets.ts'
import type { BuildManifest, NormalizedDeckPlan } from './contracts.ts'
import { applyBrandLogoSelection, type BrandLogoSelection } from './branding.ts'
import { prepareDraftDeck, type DraftRecoveryDecision } from './draft-recovery.ts'
import {
  layoutDeck,
} from './layout/index.ts'
import type { LayoutStrategy, QualityStatus } from './layout-template/contracts.ts'
import type {
  AutomatedQualityStatusV3,
  VisualQualityStatusV3,
} from './layout-template/quality-v3.ts'
import { normalizeLegacySlidePlan } from './normalize.ts'
import { applyTemplateLanguage, type TemplateLanguage } from './template-language.ts'
import { buildEditablePptx } from './pptx/build.ts'
import { verifyPptxRoundTrip, type PptxVerification } from './pptx/verify.ts'
import type { ThemePack, ThemeSnapshot } from './theme/contracts.ts'
import { applyThemeDeckStructure, type DeckStructureDecision } from './theme/deck-structure.ts'
import { themeSnapshot } from './theme/registry.ts'
import { applyEnglishTypography } from './theme/english-typography.ts'

export interface PipelineProgress {
  stage: 'normalize' | 'repair' | 'layout' | 'build' | 'verify' | 'write' | 'completed'
  page?: number
  total?: number
  slideId?: string
  detail?: string
}

export interface RenderPipelineOptions {
  outputPath: string
  theme: ThemePack
  language?: TemplateLanguage
  layoutHints?: Readonly<Record<string, string>>
  branding?: BrandLogoSelection
  assetOptions?: AssetLoadOptions
  onProgress?: (event: PipelineProgress) => void
}

export interface RenderPipelineResult {
  outputPath: string
  manifestPath: string
  verificationPath: string
  layoutPlanPath?: string
  themeSnapshotPath: string
  qaReportPath: string
  draftRecoveryPath?: string
  draftRecovery: DraftRecoveryDecision[]
  deck: NormalizedDeckPlan
  manifest: BuildManifest
  verification: PptxVerification
  theme: ThemeSnapshot
  structureDecision: DeckStructureDecision
  layoutStrategy: LayoutStrategy
  /** Compatibility summary retained for existing jobs/API consumers. */
  qualityStatus: QualityStatus
  automatedStatus: AutomatedQualityStatusV3
  visualStatus: VisualQualityStatusV3
  visualReviewCount: number
  visualReviewSlides: string[]
  warnings: string[]
}

function uniqueWarnings(warnings: string[]): string[] {
  return [...new Set(warnings)]
}

export async function renderSlidePlanToPptx(
  legacySlidePlan: unknown,
  options: RenderPipelineOptions,
): Promise<RenderPipelineResult> {
  options.onProgress?.({ stage: 'normalize' })
  const recoveryWarnings: string[] = []
  const deliveryMode = 'draft' as const
  const normalizedDeck = applyTemplateLanguage(normalizeLegacySlidePlan(legacySlidePlan, {
    tolerateStyleErrors: deliveryMode === 'draft', warnings: recoveryWarnings,
    fixedCoverCredits: options.theme.manifest.capabilities?.some((capability) =>
      capability === 'formal-defense' || capability === 'institutional-report') ?? false,
  }), options.language)
  const layoutStrategy = 'constrained-v3' as const
  const theme = applyEnglishTypography(options.theme, normalizedDeck.templateLanguage)
  applyBrandLogoSelection(normalizedDeck, options.branding, theme.manifest.id)
  if (theme.manifest.source === 'user-pptx') {
    throw new Error('user-pptx ThemePack rendering is not available yet; import a JSON theme or use a builtin ThemePack')
  }
  const structured = applyThemeDeckStructure(normalizedDeck, theme)
  options.onProgress?.({
    stage: 'normalize',
    detail: structured.decision.applied
      ? `Applied theme structure policy; omitted ${structured.decision.omittedSlides.length} redundant contents slide`
      : structured.decision.reason,
  })
  const prepared = await prepareDraftDeck(structured.deck, theme, {
    onProgress: (event) => options.onProgress?.({ stage: 'repair', ...event }),
  })
  const { deck, pages: draftPages, decisions: draftRecovery } = prepared
  recoveryWarnings.push(...prepared.warnings)
  const layout = await layoutDeck(deck, {
    theme,
    layoutHints: options.layoutHints,
    draftPages,
    onProgress: (event) => options.onProgress?.({ stage: 'layout', ...event }),
  })
  const built = await buildEditablePptx(deck, layout.pages, {
    style: theme.style,
    theme: {
      id: theme.manifest.id,
      name: theme.manifest.name,
      version: theme.manifest.version,
      source: theme.manifest.source,
      ...(theme.color ? { color: theme.color } : {}),
    },
    layoutStrategy,
    pageLayouts: layout.metadata,
    assetOptions: options.assetOptions,
    nativeObjectTemplate: theme.localObjectTemplate,
    layoutWarnings: [...recoveryWarnings, ...layout.warnings],
    onProgress: (event) => options.onProgress?.({ stage: 'build', ...event }),
  })
  options.onProgress?.({ stage: 'verify' })
  const verification = await verifyPptxRoundTrip(built.bytes, deck, built.manifest)
  if (!verification.ok) throw new Error(`PPTX verification failed: ${verification.errors.join('; ')}`)

  options.onProgress?.({ stage: 'write' })
  await mkdir(dirname(options.outputPath), { recursive: true })
  await writeFile(options.outputPath, built.bytes)
  const manifestPath = `${options.outputPath}.manifest.json`
  const verificationPath = `${options.outputPath}.verification.json`
  const themeSnapshotPath = `${options.outputPath}.theme-snapshot.json`
  const layoutPlanPath = layout.strategy === 'constrained-v3' ? `${options.outputPath}.layout-plan-v3.json` : undefined
  const qaReportPath = `${options.outputPath}.qa-report.json`
  const draftRecoveryPath = deliveryMode === 'draft' ? `${options.outputPath}.draft-recovery.json` : undefined
  const automatedStatus: AutomatedQualityStatusV3 = layout.qualityV3?.automatedStatus
    ?? (draftPages?.size || recoveryWarnings.length ? 'warning' : 'pass')
  const baseVisualStatus: VisualQualityStatusV3 = layout.qualityV3?.visualStatus
    ?? (layout.metadata.some((metadata) => metadata.qualityStatus === 'needsVisualReview') ? 'needsVisualReview' : 'notReviewed')
  const upstreamDraftSlides = deck.slides.filter((slide) => slide.notes?.includes('[Editable draft]')).map((slide) => slide.id)
  const visualStatus: VisualQualityStatusV3 = (draftRecovery.length || upstreamDraftSlides.length) && baseVisualStatus !== 'fail'
    ? 'needsVisualReview'
    : baseVisualStatus
  const layoutVisualReviewSlides = layout.metadata
    .filter((metadata, index) => {
      const pageVisualStatus = layout.qualityV3?.pages[index]?.visualStatus
      const pageAutomatedStatus = layout.qualityV3?.pages[index]?.automatedStatus
      return metadata.qualityStatus === 'needsVisualReview'
        || pageVisualStatus === 'needsVisualReview'
        || pageVisualStatus === 'fail'
        || (pageAutomatedStatus !== undefined && pageAutomatedStatus !== 'pass')
    })
    .map((metadata) => metadata.slideId)
  const reviewSet = new Set([...layoutVisualReviewSlides,
    ...draftRecovery.flatMap((decision) => decision.outputSlideIds), ...upstreamDraftSlides])
  const visualReviewSlides = deck.slides
    .filter((slide) => reviewSet.has(slide.id))
    .map((slide) => slide.id)
  const qualityStatus: QualityStatus = visualReviewSlides.length
    || automatedStatus !== 'pass'
    || visualStatus === 'fail'
    ? 'needsVisualReview'
    : 'pass'
  await writeFile(manifestPath, JSON.stringify(built.manifest, null, 2), 'utf8')
  await writeFile(verificationPath, JSON.stringify(verification, null, 2), 'utf8')
  await writeFile(themeSnapshotPath, JSON.stringify({ ...themeSnapshot(theme), templateLanguage: deck.templateLanguage }, null, 2), 'utf8')
  if (draftRecoveryPath) await writeFile(draftRecoveryPath, JSON.stringify({
    schemaVersion: 1, deliveryMode, decisions: draftRecovery, warnings: uniqueWarnings(recoveryWarnings),
    manualAdjustmentSlides: layout.pages.filter((page) => page.draftOverflow).map((page) => page.slideId),
  }, null, 2), 'utf8')
  if (layoutPlanPath) {
    await writeFile(
      layoutPlanPath,
      JSON.stringify(
        {
          schemaVersion: 1,
          layoutStrategy: layout.strategy,
          theme: {
            id: theme.manifest.id,
            version: theme.manifest.version,
            ...(theme.color ? { color: theme.color } : {}),
          },
          pages: layout.plans,
          ...(layout.compositionSeed ? { compositionSeed: layout.compositionSeed } : {}),
          selectionTrace: layout.selectionTrace,
          optimization: layout.optimization,
          warnings: layout.warnings,
        },
        null,
        2,
      ),
      'utf8',
    )
  }
  await writeFile(
    qaReportPath,
    JSON.stringify(
      {
        schemaVersion: 3,
        deliveryMode,
        draftRecovery,
        templateLanguage: deck.templateLanguage,
        layoutStrategy: layout.strategy,
        theme: {
          id: theme.manifest.id,
          version: theme.manifest.version,
          ...(theme.color ? { color: theme.color } : {}),
        },
        structureDecision: structured.decision,
        // Retained as a conservative compatibility summary for v2 consumers.
        qualityStatus,
        automatedStatus,
        visualStatus,
        visualReviewCount: visualReviewSlides.length,
        visualReviewSlides,
        pages: layout.metadata.map((metadata, index) => ({
          ...metadata,
          sourceIndex: deck.slides[index]!.sourceIndex,
          elementCount: layout.pages[index]!.elements.length,
          warnings: built.manifest.slides[index]?.warnings ?? [],
          ...(layout.selectionTrace?.[index] ? { selectionTrace: layout.selectionTrace[index] } : {}),
          ...(layout.qualityV3?.pages[index] ? { qualityV3: layout.qualityV3.pages[index] } : {}),
        })),
        ...(layout.optimization ? { optimization: layout.optimization } : {}),
        ...(layout.qualityV3
          ? {
              deckQualityV3: {
                thresholds: layout.qualityV3.thresholds,
                diversityRuns: layout.qualityV3.diversityRuns,
                issues: layout.qualityV3.issues,
              },
            }
          : {}),
        warnings: uniqueWarnings([...recoveryWarnings, ...layout.warnings, ...verification.warnings]),
        verification: { ok: verification.ok, errors: verification.errors, warnings: verification.warnings },
      },
      null,
      2,
    ),
    'utf8',
  )
  options.onProgress?.({ stage: 'completed', total: deck.slides.length })
  return {
    outputPath: options.outputPath,
    manifestPath,
    verificationPath,
    ...(layoutPlanPath ? { layoutPlanPath } : {}),
    themeSnapshotPath,
    qaReportPath,
    ...(draftRecoveryPath ? { draftRecoveryPath } : {}),
    draftRecovery,
    deck,
    manifest: built.manifest,
    verification,
    theme: themeSnapshot(theme),
    structureDecision: structured.decision,
    layoutStrategy,
    qualityStatus,
    automatedStatus,
    visualStatus,
    visualReviewCount: visualReviewSlides.length,
    visualReviewSlides,
    warnings: uniqueWarnings([...recoveryWarnings, ...layout.warnings, ...verification.warnings]),
  }
}
