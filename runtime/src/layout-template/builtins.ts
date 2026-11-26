import {
  defineLayoutDefinition,
  type LayoutConstraints,
  type LayoutDefinition,
  type LayoutDefinitionInput,
  type LayoutQaMetadata,
  type LayoutRecipe,
  type LayoutSelectionMetadata,
} from './contracts.ts'

type ConstraintInput = {
  slideTypes: LayoutConstraints['slideTypes']
  textBlocks: number | [number, number]
  visuals: number | [number, number]
  charts: number | [number, number]
  textUnits: number
  titleUnits: number
  blockKinds?: string[]
  presentationRoles?: string[]
  requiredPresentationRoles?: LayoutConstraints['requiredPresentationRoles']
  requiredBlockKinds?: LayoutConstraints['requiredBlockKinds']
  metricCount?: number | [number, number]
  tableCount?: number | [number, number]
  tableColumnCount?: number | [number, number]
  tableNativeRowCount?: number | [number, number]
  tableTakeawayCount?: number | [number, number]
  tableHighlightCount?: number | [number, number]
  supportingIllustrationCount?: number | [number, number]
}

function count(value: number | [number, number]): { min?: number; max: number } {
  return Array.isArray(value) ? { min: value[0], max: value[1] } : { max: value }
}

function accepts(input: ConstraintInput): LayoutConstraints {
  return {
    slideTypes: input.slideTypes,
    textBlocks: count(input.textBlocks),
    visuals: count(input.visuals),
    charts: count(input.charts),
    textUnits: { max: input.textUnits },
    titleUnits: { max: input.titleUnits },
    ...(input.blockKinds ? { blockKinds: input.blockKinds } : {}),
    ...(input.presentationRoles ? { presentationRoles: input.presentationRoles } : {}),
    ...(input.requiredPresentationRoles ? { requiredPresentationRoles: input.requiredPresentationRoles } : {}),
    ...(input.requiredBlockKinds ? { requiredBlockKinds: input.requiredBlockKinds } : {}),
    ...(input.metricCount === undefined ? {} : { metricCount: count(input.metricCount) }),
    ...(input.tableCount === undefined ? {} : { tableCount: count(input.tableCount) }),
    ...(input.tableColumnCount === undefined ? {} : { tableColumnCount: count(input.tableColumnCount) }),
    ...(input.tableNativeRowCount === undefined ? {} : { tableNativeRowCount: count(input.tableNativeRowCount) }),
    ...(input.tableTakeawayCount === undefined ? {} : { tableTakeawayCount: count(input.tableTakeawayCount) }),
    ...(input.tableHighlightCount === undefined ? {} : { tableHighlightCount: count(input.tableHighlightCount) }),
    ...(input.supportingIllustrationCount === undefined ? {} : { supportingIllustrationCount: count(input.supportingIllustrationCount) }),
  }
}

function definition(
  id: string,
  name: string,
  constraints: LayoutConstraints,
  recipe: LayoutRecipe,
  selection: LayoutSelectionMetadata,
  qa: LayoutQaMetadata,
): LayoutDefinition {
  const input: LayoutDefinitionInput = { id, name, constraints, recipe, selection, qa }
  return defineLayoutDefinition(input)
}

const specialQa: LayoutQaMetadata = { decorationBudget: 'special', titlePolicy: 'none' }
const contentQa: LayoutQaMetadata = { decorationBudget: 'content', titlePolicy: 'shared-zone' }
const textKinds = ['text', 'reference']
const mediaKinds = ['image', 'chart', 'text', 'reference']

const threePointArrangements = [
  { id: 'label-rows', name: '题述分栏三行', arrangement: 'label-rows' },
  { id: 'feature-top', name: '上方主论点与下方双列', arrangement: 'feature-top' },
  { id: 'feature-left', name: '左侧主论点与右侧双点', arrangement: 'feature-left' },
  { id: 'feature-right', name: '右侧主论点与左侧双点', arrangement: 'feature-right' },
] as const

function threePointLayoutVariants(listStyle?: 'bullet'): LayoutDefinition[] {
  const arrangements = listStyle ? threePointArrangements.slice(0, 3) : threePointArrangements
  return arrangements.flatMap(({ id, name, arrangement }) =>
    (listStyle ? [1] : [1, 2]).map((titleLines): LayoutDefinition => definition(
      `${listStyle ? 'bullet' : 'text'}-three-${id}${titleLines === 2 ? '-title-two-line' : ''}`,
      `${listStyle ? '项目列表' : '三点说明'}：${name}${titleLines === 2 ? '（长标题）' : ''}`,
      accepts({
        slideTypes: ['content'], textBlocks: [3, 3], visuals: 0, charts: 0,
        textUnits: titleLines === 2 ? 400 : 420,
        titleUnits: titleLines === 2 ? 76 : 38,
        blockKinds: textKinds,
      }),
      {
        kind: 'text-grid', composition: 'text-grid', titleLines: titleLines as 1 | 2,
        exactTextBlocks: 3, trioArrangement: arrangement,
        ...(listStyle ? { listStyle, decorationRole: 'list' as const } : {}),
      },
      {
        family: listStyle ? 'list' : 'text',
        silhouette: `three-${arrangement}`,
        semanticRoles: listStyle ? ['list'] : ['statement'],
        density: arrangement === 'label-rows' ? 'high' : 'medium',
        variantGroup: listStyle ? 'list' : 'text-three',
        scoreAffinity: { contentMultiText: listStyle ? 34 : 28 },
      },
      { ...contentQa, expectedTextBlocks: 3 },
    )),
  )
}

const signatureThreePointStyles = [
  { id: 'flow', name: 'O1 底部细线' },
  { id: 'spine', name: 'O2 书脊侧边' },
  { id: 'folded', name: 'O3 色条纸签' },
  { id: 'corners', name: 'O4 开口角框' },
  { id: 'numbered', name: 'O5 数字边栏' },
  { id: 'outline', name: 'N1 细描边框' },
  { id: 'heading-rule', name: 'N2 标题分隔框' },
  { id: 'opposite-corners', name: 'N3 双角定位框' },
  { id: 'top-band', name: 'N4 顶边浅底框' },
] as const

function signatureThreePointVariants(): LayoutDefinition[] {
  return signatureThreePointStyles.flatMap(({ id, name }) =>
    ([1, 2] as const).map((titleLines) => definition(
      `text-three-signature-${id}${titleLines === 2 ? '-title-two-line' : ''}`,
      `三点学术题签：${name}${titleLines === 2 ? '（长标题）' : ''}`,
      accepts({
        slideTypes: ['content'], textBlocks: [3, 3], visuals: 0, charts: 0,
        textUnits: titleLines === 2 ? 370 : 390,
        titleUnits: titleLines === 2 ? 76 : 38,
        blockKinds: textKinds,
      }),
      {
        kind: 'text-grid', composition: 'text-grid', titleLines,
        exactTextBlocks: 3, trioArrangement: 'signature-side', trioSignatureStyle: id,
      },
      {
        family: 'text',
        silhouette: `three-signature-${id}`,
        semanticRoles: ['statement'],
        density: 'medium',
        variantGroup: 'text-three',
        // Frames may recur; side-ornament uniqueness is enforced separately.
        scoreAffinity: { contentMultiText: 36 },
      },
      { ...contentQa, expectedTextBlocks: 3 },
    )),
  )
}

export const BUILTIN_LAYOUTS: LayoutDefinition[] = [
  definition(
    'cover-minimal',
    '极简封面',
    accepts({ slideTypes: ['cover'], textBlocks: 1, visuals: 1, charts: 0, textUnits: 180, titleUnits: 28 }),
    { kind: 'cover', composition: 'cover', titleLines: 2, decorationRole: 'cover' },
    { family: 'cover', silhouette: 'cover-asymmetric', semanticRoles: ['opening'], density: 'low', excludedThemeCapabilities: ['formal-defense', 'institutional-report'], scoreAffinity: { nonContent: 40 } },
    specialQa,
  ),
  definition(
    'contents-list',
    '目录列表',
    accepts({ slideTypes: ['contents'], textBlocks: [1, 8], visuals: 0, charts: 0, textUnits: 220, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'contents', composition: 'contents', titleLines: 1, decorationRole: 'list' },
    { family: 'contents', silhouette: 'list-vertical', semanticRoles: ['navigation'], density: 'medium', excludedThemeCapabilities: ['formal-defense', 'institutional-report'], scoreAffinity: { nonContent: 40 } },
    contentQa,
  ),
  definition(
    'section-centered',
    '章节过渡',
    accepts({ slideTypes: ['section'], textBlocks: 0, visuals: 1, charts: 0, textUnits: 180, titleUnits: 26 }),
    { kind: 'section', composition: 'section', titleLines: 2, decorationRole: 'section' },
    { family: 'section', silhouette: 'section-centered', semanticRoles: ['transition'], density: 'low', excludedThemeCapabilities: ['formal-defense', 'institutional-report'], scoreAffinity: { nonContent: 40 } },
    specialQa,
  ),
  definition(
    'end-minimal',
    '结束页',
    accepts({ slideTypes: ['end'], textBlocks: 0, visuals: 0, charts: 0, textUnits: 100, titleUnits: 30 }),
    { kind: 'end', composition: 'end', titleLines: 2, decorationRole: 'end' },
    { family: 'end', silhouette: 'statement-centered', semanticRoles: ['closing'], density: 'low', excludedThemeCapabilities: ['formal-defense', 'institutional-report'], scoreAffinity: { nonContent: 40 } },
    specialQa,
  ),
  definition(
    'text-one',
    '单列论点',
    accepts({ slideTypes: ['content'], textBlocks: 1, visuals: 0, charts: 0, textUnits: 360, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 1, columns: 1 },
    { family: 'text', silhouette: 'text-single', semanticRoles: ['statement'], density: 'medium', variantGroup: 'text-one', scoreAffinity: { contentSingleText: 30, contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-one-title-two-line',
    '单列长标题',
    accepts({ slideTypes: ['content'], textBlocks: 1, visuals: 0, charts: 0, textUnits: 340, titleUnits: 76, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 2, columns: 1 },
    { family: 'text', silhouette: 'text-single', semanticRoles: ['statement'], density: 'medium', variantGroup: 'text-one', scoreAffinity: { contentSingleText: 30, contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-two',
    '双列论点',
    accepts({ slideTypes: ['content'], textBlocks: 2, visuals: 0, charts: 0, textUnits: 380, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 1, columns: 2 },
    { family: 'text', silhouette: 'text-two-column', semanticRoles: ['comparison', 'statement'], density: 'medium', variantGroup: 'text-two', scoreAffinity: { contentSingleText: 30, contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-two-balanced',
    '平衡双栏论点',
    accepts({ slideTypes: ['content'], textBlocks: [2, 2], visuals: 0, charts: 0, textUnits: 380, titleUnits: 38, blockKinds: textKinds }),
    {
      kind: 'text-grid',
      composition: 'text-grid',
      titleLines: 1,
      columns: 2,
      blockAlignment: 'balanced',
      exactTextBlocks: 2,
      surfaceBand: { insetY: 48, padding: 24 },
      decorationRole: 'content',
      titleAccent: 'rule-only',
    },
    { family: 'text-balanced', silhouette: 'text-two-band', semanticRoles: ['comparison', 'statement'], density: 'low', scoreAffinity: { contentMultiText: 28 } },
    { ...contentQa, expectedTextBlocks: 2 },
  ),
  definition(
    'text-two-title-two-line',
    '双列长标题',
    accepts({ slideTypes: ['content'], textBlocks: 2, visuals: 0, charts: 0, textUnits: 340, titleUnits: 76, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 2, columns: 2 },
    { family: 'text', silhouette: 'text-two-column', semanticRoles: ['comparison', 'statement'], density: 'medium', variantGroup: 'text-two', scoreAffinity: { contentSingleText: 30, contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-three',
    '三点说明',
    accepts({ slideTypes: ['content'], textBlocks: 3, visuals: 0, charts: 0, textUnits: 180, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 1, columns: 3 },
    { family: 'text', silhouette: 'text-three-column', semanticRoles: ['statement'], density: 'medium', variantGroup: 'text-three', scoreAffinity: { contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-three-title-two-line',
    '三点说明长标题',
    accepts({ slideTypes: ['content'], textBlocks: 3, visuals: 0, charts: 0, textUnits: 160, titleUnits: 76, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 2, columns: 3 },
    { family: 'text', silhouette: 'text-three-column', semanticRoles: ['statement'], density: 'medium', variantGroup: 'text-three', scoreAffinity: { contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-stack-three',
    '纵向三要点',
    accepts({ slideTypes: ['content'], textBlocks: 3, visuals: 0, charts: 0, textUnits: 420, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 1, columns: 1 },
    { family: 'text-stack', silhouette: 'text-stacked', semanticRoles: ['statement'], density: 'high', variantGroup: 'text-three', scoreAffinity: { contentMultiText: 28 } },
    contentQa,
  ),
  definition(
    'text-stack-three-title-two-line',
    '纵向三要点长标题',
    accepts({ slideTypes: ['content'], textBlocks: 3, visuals: 0, charts: 0, textUnits: 400, titleUnits: 76, blockKinds: textKinds }),
    { kind: 'text-grid', composition: 'text-grid', titleLines: 2, columns: 1 },
    { family: 'text-stack', silhouette: 'text-stacked', semanticRoles: ['statement'], density: 'high', variantGroup: 'text-three', scoreAffinity: { contentMultiText: 28 } },
    contentQa,
  ),
  ...threePointLayoutVariants(),
  ...signatureThreePointVariants(),
  definition(
    'bullet-list',
    '项目列表',
    accepts({ slideTypes: ['content'], textBlocks: [2, 3], visuals: 0, charts: 0, textUnits: 420, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-list', composition: 'text-list', titleLines: 1, columns: 1, listStyle: 'bullet', decorationRole: 'list' },
    { family: 'list', silhouette: 'list-vertical', semanticRoles: ['list'], density: 'high', variantGroup: 'list', scoreAffinity: { contentMultiText: 42, contentSingleText: 26 } },
    contentQa,
  ),
  ...threePointLayoutVariants('bullet'),
  definition(
    'numbered-steps',
    '编号步骤',
    accepts({ slideTypes: ['content'], textBlocks: [2, 3], visuals: 0, charts: 0, textUnits: 360, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-list', composition: 'text-list', titleLines: 1, columns: 1, listStyle: 'number', decorationRole: 'list' },
    { family: 'list', silhouette: 'list-vertical', semanticRoles: ['process', 'list'], density: 'medium', variantGroup: 'list', scoreAffinity: { contentMultiText: 34, contentSingleText: 26 } },
    contentQa,
  ),
  definition(
    'process-three-horizontal',
    '横向三步流程',
    accepts({ slideTypes: ['content'], textBlocks: [3, 3], visuals: 0, charts: 0, textUnits: 360, titleUnits: 38, blockKinds: textKinds }),
    {
      kind: 'text-grid',
      composition: 'text-grid',
      titleLines: 1,
      columns: 3,
      listStyle: 'number',
      blockAlignment: 'balanced',
      exactTextBlocks: 3,
      surfaceBand: { insetY: 48, padding: 24 },
      decorationRole: 'list',
      titleAccent: 'rule-only',
    },
    { family: 'process-horizontal', silhouette: 'process-horizontal', semanticRoles: ['process'], density: 'medium', scoreAffinity: { contentMultiText: 28 } },
    { ...contentQa, expectedTextBlocks: 3 },
  ),
  definition(
    'check-list',
    '检查清单',
    accepts({ slideTypes: ['content'], textBlocks: [2, 3], visuals: 0, charts: 0, textUnits: 300, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'text-list', composition: 'text-list', titleLines: 1, columns: 1, listStyle: 'check', decorationRole: 'list' },
    { family: 'list', silhouette: 'list-vertical', semanticRoles: ['list'], density: 'medium', variantGroup: 'list', scoreAffinity: { contentMultiText: 34, contentSingleText: 26 } },
    contentQa,
  ),
  definition(
    'check-list-balanced',
    '平衡检查清单',
    accepts({ slideTypes: ['content'], textBlocks: [3, 3], visuals: 0, charts: 0, textUnits: 300, titleUnits: 38, blockKinds: textKinds }),
    {
      kind: 'text-grid',
      composition: 'text-grid',
      titleLines: 1,
      columns: 3,
      listStyle: 'check',
      blockAlignment: 'balanced',
      exactTextBlocks: 3,
      surfaceBand: { insetY: 48, padding: 24 },
      decorationRole: 'list',
      titleAccent: 'rule-only',
    },
    { family: 'check-horizontal', silhouette: 'check-horizontal', semanticRoles: ['list'], density: 'low', scoreAffinity: { contentMultiText: 28 } },
    { ...contentQa, expectedTextBlocks: 3 },
  ),
  definition(
    'figure-full',
    '全宽科研图',
    accepts({ slideTypes: ['content'], textBlocks: 0, visuals: 1, charts: 1, textUnits: 130, titleUnits: 38, blockKinds: mediaKinds }),
    { kind: 'media-full', composition: 'media-full', titleLines: 1, decorationRole: 'figure' },
    { family: 'figure', silhouette: 'media-full', semanticRoles: ['evidence'], density: 'low', variantGroup: 'figure-full', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'figure-full-title-two-line',
    '全宽科研图长标题',
    accepts({ slideTypes: ['content'], textBlocks: 0, visuals: 1, charts: 1, textUnits: 120, titleUnits: 76, blockKinds: mediaKinds }),
    { kind: 'media-full', composition: 'media-full', titleLines: 2, decorationRole: 'figure' },
    { family: 'figure', silhouette: 'media-full', semanticRoles: ['evidence'], density: 'low', variantGroup: 'figure-full', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'figure-full-with-notes',
    '全宽科研图与要点',
    accepts({ slideTypes: ['content'], textBlocks: [1, 2], visuals: 1, charts: 1, textUnits: 330, titleUnits: 38, blockKinds: mediaKinds }),
    {
      kind: 'media-full',
      composition: 'media-full',
      titleLines: 1,
      notes: { minHeight: 112, maxHeight: 184, heightPerBlock: 84, maxColumns: 2 },
      decorationRole: 'figure',
    },
    { family: 'figure-notes', silhouette: 'media-notes-stacked', semanticRoles: ['evidence', 'discussion'], density: 'medium', variantGroup: 'figure-notes', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'figure-full-with-notes-title-two-line',
    '全宽科研图与要点长标题',
    accepts({ slideTypes: ['content'], textBlocks: [1, 2], visuals: 1, charts: 1, textUnits: 300, titleUnits: 76, blockKinds: mediaKinds }),
    {
      kind: 'media-full',
      composition: 'media-full',
      titleLines: 2,
      notes: { minHeight: 112, maxHeight: 184, heightPerBlock: 84, maxColumns: 2 },
      decorationRole: 'figure',
    },
    { family: 'figure-notes', silhouette: 'media-notes-stacked', semanticRoles: ['evidence', 'discussion'], density: 'medium', variantGroup: 'figure-notes', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'figure-left-text-right',
    '左图右文',
    accepts({ slideTypes: ['content'], textBlocks: [1, 2], visuals: 1, charts: 1, textUnits: 330, titleUnits: 38, blockKinds: mediaKinds }),
    { kind: 'media-side', composition: 'media-left', mediaPosition: 'left', titleLines: 1, decorationRole: 'figure' },
    { family: 'figure-text', silhouette: 'media-left-text-right', semanticRoles: ['evidence', 'discussion'], density: 'medium', variantGroup: 'figure-text', scoreAffinity: { contentWithVisual: 30, sourceIndexParity: 'even' } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'text-left-figure-right',
    '左文右图',
    accepts({ slideTypes: ['content'], textBlocks: [1, 2], visuals: 1, charts: 1, textUnits: 330, titleUnits: 38, blockKinds: mediaKinds }),
    { kind: 'media-side', composition: 'media-right', mediaPosition: 'right', titleLines: 1, decorationRole: 'figure' },
    { family: 'figure-text', silhouette: 'text-left-media-right', semanticRoles: ['evidence', 'discussion'], density: 'medium', variantGroup: 'figure-text', scoreAffinity: { contentWithVisual: 30, sourceIndexParity: 'odd' } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'figure-text-title-two-line',
    '图文长标题',
    accepts({ slideTypes: ['content'], textBlocks: [1, 2], visuals: 1, charts: 1, textUnits: 420, titleUnits: 76, blockKinds: mediaKinds }),
    { kind: 'media-side', composition: 'media-right', mediaPosition: 'right', titleLines: 2, decorationRole: 'figure' },
    { family: 'figure-text', silhouette: 'text-left-media-right', semanticRoles: ['evidence', 'discussion'], density: 'medium', variantGroup: 'figure-text', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'multi-figure-2',
    '双图比较',
    accepts({ slideTypes: ['content'], textBlocks: 0, visuals: 2, charts: 2, textUnits: 140, titleUnits: 38, blockKinds: mediaKinds }),
    { kind: 'media-grid', composition: 'media-grid', titleLines: 1, columns: 2, decorationRole: 'figure' },
    { family: 'figure-grid', silhouette: 'media-grid-two', semanticRoles: ['comparison', 'evidence'], density: 'medium', variantGroup: 'multi-figure-2', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'multi-figure-2-stacked',
    '宽幅双图纵向比较',
    accepts({ slideTypes: ['content'], textBlocks: [0, 0], visuals: 2, charts: 2, textUnits: 140, titleUnits: 38, blockKinds: mediaKinds }),
    { kind: 'media-grid', composition: 'media-grid', titleLines: 1, columns: 1, decorationRole: 'figure' },
    { family: 'figure-grid-stacked', silhouette: 'media-grid-stacked', semanticRoles: ['comparison', 'evidence'], density: 'medium', variantGroup: 'multi-figure-2', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'multi-figure-4',
    '多图证据',
    accepts({ slideTypes: ['content'], textBlocks: 0, visuals: 4, charts: 4, textUnits: 220, titleUnits: 38, blockKinds: mediaKinds }),
    { kind: 'media-grid', composition: 'media-grid', titleLines: 1, columns: 2, decorationRole: 'figure' },
    { family: 'figure-grid', silhouette: 'media-grid-four', semanticRoles: ['comparison', 'evidence'], density: 'high', scoreAffinity: { contentWithVisual: 30 } },
    { ...contentQa, minMediaHeight: 100 },
  ),
  definition(
    'references-list',
    '参考文献',
    accepts({ slideTypes: ['reference'], textBlocks: 8, visuals: 0, charts: 0, textUnits: 700, titleUnits: 38, blockKinds: ['reference'] }),
    { kind: 'references', composition: 'references', titleLines: 1, columns: 1 },
    { family: 'references', silhouette: 'references-list', semanticRoles: ['references'], density: 'high', scoreAffinity: { nonContent: 40 } },
    contentQa,
  ),
  definition(
    'references-grid-2',
    '双栏参考文献',
    accepts({ slideTypes: ['reference'], textBlocks: [5, 8], visuals: 0, charts: 0, textUnits: 1400, titleUnits: 38, blockKinds: ['reference'] }),
    { kind: 'references', composition: 'references', titleLines: 1, columns: 2 },
    { family: 'references', silhouette: 'references-grid-two-column', semanticRoles: ['references'], density: 'high', scoreAffinity: { nonContent: 38 } },
    contentQa,
  ),
]

/**
 * Theme-gated special pages for formal academic defenses. Their composition is
 * declarative and reusable; eligibility is controlled by a theme capability,
 * never by checking a concrete theme ID in the compiler.
 */
export const FORMAL_DEFENSE_SPECIAL_LAYOUTS: LayoutDefinition[] = [
  definition(
    'cover-defense-formal',
    '正式答辩封面',
    accepts({ slideTypes: ['cover'], textBlocks: 1, visuals: 4, charts: 0, textUnits: 180, titleUnits: 76 }),
    { kind: 'cover', composition: 'cover', titleLines: 2, special: { pattern: 'formal-defense-cover' }, decorationRole: 'cover' },
    { family: 'formal-defense-cover', silhouette: 'cover-formal-centered', semanticRoles: ['opening'], density: 'low', requiredThemeCapabilities: ['formal-defense'], scoreAffinity: { nonContent: 70 } },
    specialQa,
  ),
  definition(
    'contents-numbered-rail',
    '编号导览目录',
    accepts({ slideTypes: ['contents'], textBlocks: [1, 8], visuals: 0, charts: 0, textUnits: 260, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'contents', composition: 'contents', titleLines: 1, special: { pattern: 'numbered-rail-contents' }, decorationRole: 'list' },
    { family: 'formal-defense-navigation', silhouette: 'contents-numbered-rail', semanticRoles: ['navigation'], density: 'medium', requiredThemeCapabilities: ['formal-defense'], scoreAffinity: { nonContent: 72 } },
    specialQa,
  ),
  definition(
    'section-indexed-agenda',
    '编号章节与小目录',
    accepts({ slideTypes: ['section'], textBlocks: [0, 6], visuals: 0, charts: 0, textUnits: 280, titleUnits: 34, blockKinds: textKinds }),
    { kind: 'section', composition: 'section', titleLines: 2, special: { pattern: 'numbered-rail-section' }, decorationRole: 'section' },
    { family: 'formal-defense-section', silhouette: 'section-indexed-agenda', semanticRoles: ['transition', 'navigation'], density: 'low', requiredThemeCapabilities: ['formal-defense'], scoreAffinity: { nonContent: 74 } },
    specialQa,
  ),
  definition(
    'end-defense-formal',
    '正式答辩结束页',
    accepts({ slideTypes: ['end'], textBlocks: 0, visuals: 0, charts: 0, textUnits: 120, titleUnits: 34 }),
    { kind: 'end', composition: 'end', titleLines: 2, special: { pattern: 'formal-defense-end' }, decorationRole: 'end' },
    { family: 'formal-defense-end', silhouette: 'end-formal-centered', semanticRoles: ['closing'], density: 'low', requiredThemeCapabilities: ['formal-defense'], scoreAffinity: { nonContent: 70 } },
    specialQa,
  ),
]

/**
 * Signature pages for institutional funding and project-review reports. The
 * finite geometry mirrors an authorized local reference. Reusable text and
 * shapes remain native; optional brand/background pictures are provenance-
 * pinned local assets and are never imported as a source master or slide.
 */
export const INSTITUTIONAL_REPORT_SPECIAL_LAYOUTS: LayoutDefinition[] = [
  definition(
    'cover-institutional-band',
    '机构项目带状封面',
    accepts({ slideTypes: ['cover'], textBlocks: 1, visuals: 4, charts: 0, textUnits: 200, titleUnits: 36 }),
    { kind: 'cover', composition: 'cover', titleLines: 2, special: { pattern: 'institutional-band-cover' }, decorationRole: 'cover' },
    { family: 'institutional-report-cover', silhouette: 'cover-horizontal-band', semanticRoles: ['opening'], density: 'low', requiredThemeCapabilities: ['institutional-report'], scoreAffinity: { nonContent: 78 } },
    specialQa,
  ),
  definition(
    'contents-sidebar-agenda',
    '侧栏圆号汇报提纲',
    accepts({ slideTypes: ['contents'], textBlocks: [1, 6], visuals: 0, charts: 0, textUnits: 300, titleUnits: 38, blockKinds: textKinds }),
    { kind: 'contents', composition: 'contents', titleLines: 1, special: { pattern: 'sidebar-agenda-contents' }, decorationRole: 'list' },
    { family: 'institutional-report-navigation', silhouette: 'contents-sidebar-agenda', semanticRoles: ['navigation'], density: 'medium', requiredThemeCapabilities: ['institutional-report'], scoreAffinity: { nonContent: 80 } },
    specialQa,
  ),
  definition(
    'section-sidebar-agenda',
    '侧栏高亮章节页',
    accepts({ slideTypes: ['section'], textBlocks: 0, visuals: 0, charts: 0, textUnits: 120, titleUnits: 40, blockKinds: textKinds }),
    { kind: 'section', composition: 'section', titleLines: 2, special: { pattern: 'sidebar-agenda-section' }, decorationRole: 'section' },
    { family: 'institutional-report-navigation', silhouette: 'section-sidebar-agenda', semanticRoles: ['transition', 'navigation'], density: 'low', requiredThemeCapabilities: ['institutional-report'], scoreAffinity: { nonContent: 82 } },
    specialQa,
  ),
  definition(
    'end-institutional-band',
    '机构项目带状结束页',
    accepts({ slideTypes: ['end'], textBlocks: 0, visuals: 0, charts: 0, textUnits: 140, titleUnits: 38 }),
    { kind: 'end', composition: 'end', titleLines: 2, special: { pattern: 'institutional-band-end' }, decorationRole: 'end' },
    { family: 'institutional-report-end', silhouette: 'end-horizontal-band', semanticRoles: ['closing'], density: 'low', requiredThemeCapabilities: ['institutional-report'], scoreAffinity: { nonContent: 78 } },
    specialQa,
  ),
]

/**
 * Text remains the primary information surface. The generated illustration is
 * a supporting image object in a controlled mirrored third-width frame or a
 * centered horizontal band, never paper evidence or model-authored geometry.
 */
export const SUPPORTING_ILLUSTRATION_RIGHT_LAYOUT_ID = 'text-led-illustration-third'
export const SUPPORTING_ILLUSTRATION_LEFT_LAYOUT_ID = 'text-led-illustration-left-third'
export const SUPPORTING_ILLUSTRATION_TOP_LAYOUT_ID = 'text-row-illustration-top'
export const SUPPORTING_ILLUSTRATION_BOTTOM_LAYOUT_ID = 'text-row-illustration-bottom'
export const SUPPORTING_ILLUSTRATION_RIGHT_LONG_TITLE_LAYOUT_ID = 'text-led-illustration-third-title-two-line'
export const SUPPORTING_ILLUSTRATION_LEFT_LONG_TITLE_LAYOUT_ID = 'text-led-illustration-left-third-title-two-line'
export const SUPPORTING_ILLUSTRATION_TOP_LONG_TITLE_LAYOUT_ID = 'text-row-illustration-top-title-two-line'
export const SUPPORTING_ILLUSTRATION_BOTTOM_LONG_TITLE_LAYOUT_ID = 'text-row-illustration-bottom-title-two-line'

export const SUPPORTING_ILLUSTRATION_LAYOUTS: LayoutDefinition[] = [
  definition(
    SUPPORTING_ILLUSTRATION_RIGHT_LAYOUT_ID,
    '文字主导与右侧辅助插图',
    accepts({
      slideTypes: ['content'],
      textBlocks: [2, 3],
      visuals: [1, 1],
      charts: [0, 0],
      textUnits: 300,
      titleUnits: 38,
      blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0],
      tableCount: [0, 0],
      supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration',
      composition: 'media-right',
      titleLines: 1,
      listStyle: 'bullet',
      decorationRole: 'list',
      titleAccent: 'rule-only',
      supportingIllustration: {
        variant: 'right-third',
        textPacking: 'distributed-vertical',
        mediaFit: 'contain',
      },
    },
    {
      family: 'text-led-illustration',
      silhouette: 'packed-text-left-illustration-right-third',
      semanticRoles: ['statement'],
      density: 'medium',
      variantGroup: 'text-led-illustration',
      scoreAffinity: { contentWithVisual: 76 },
    },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_RIGHT_LONG_TITLE_LAYOUT_ID,
    '文字主导与右侧辅助插图长标题',
    accepts({
      slideTypes: ['content'], textBlocks: [2, 3], visuals: [1, 1], charts: [0, 0],
      textUnits: 260, titleUnits: 76, blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0], tableCount: [0, 0], supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration', composition: 'media-right', titleLines: 2,
      listStyle: 'bullet', decorationRole: 'list', titleAccent: 'rule-only',
      supportingIllustration: { variant: 'right-third', textPacking: 'distributed-vertical', mediaFit: 'contain' },
    },
    {
      family: 'text-led-illustration', silhouette: 'packed-text-left-illustration-right-third',
      semanticRoles: ['statement'], density: 'medium', variantGroup: 'text-led-illustration',
      scoreAffinity: { contentWithVisual: 76 },
    },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_LEFT_LAYOUT_ID,
    '文字主导与左侧辅助插图',
    accepts({
      slideTypes: ['content'],
      textBlocks: [2, 3],
      visuals: [1, 1],
      charts: [0, 0],
      textUnits: 300,
      titleUnits: 38,
      blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0],
      tableCount: [0, 0],
      supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration',
      composition: 'media-left',
      titleLines: 1,
      listStyle: 'bullet',
      decorationRole: 'list',
      titleAccent: 'rule-only',
      supportingIllustration: {
        variant: 'left-third',
        textPacking: 'distributed-vertical',
        mediaFit: 'contain',
      },
    },
    {
      family: 'text-led-illustration',
      silhouette: 'illustration-left-third-packed-text-right',
      semanticRoles: ['statement'],
      density: 'medium',
      variantGroup: 'text-led-illustration',
      // The mirror is selected through a renderer-owned hard lock after
      // enrichment; the unbound deterministic fallback remains right-first.
      scoreAffinity: { contentWithVisual: 75 },
    },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_LEFT_LONG_TITLE_LAYOUT_ID,
    '文字主导与左侧辅助插图长标题',
    accepts({
      slideTypes: ['content'], textBlocks: [2, 3], visuals: [1, 1], charts: [0, 0],
      textUnits: 260, titleUnits: 76, blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0], tableCount: [0, 0], supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration', composition: 'media-left', titleLines: 2,
      listStyle: 'bullet', decorationRole: 'list', titleAccent: 'rule-only',
      supportingIllustration: { variant: 'left-third', textPacking: 'distributed-vertical', mediaFit: 'contain' },
    },
    {
      family: 'text-led-illustration', silhouette: 'illustration-left-third-packed-text-right',
      semanticRoles: ['statement'], density: 'medium', variantGroup: 'text-led-illustration',
      scoreAffinity: { contentWithVisual: 75 },
    },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_TOP_LAYOUT_ID,
    '横排短文字与顶部辅助插图',
    accepts({
      slideTypes: ['content'],
      textBlocks: [2, 3],
      visuals: [1, 1],
      charts: [0, 0],
      textUnits: 220,
      titleUnits: 38,
      blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0],
      tableCount: [0, 0],
      supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration',
      composition: 'media-full',
      titleLines: 1,
      listStyle: 'bullet',
      decorationRole: 'list',
      titleAccent: 'rule-only',
      supportingIllustration: {
        variant: 'top-band',
        textPacking: 'horizontal-row',
        mediaFit: 'contain',
      },
    },
    {
      family: 'text-row-illustration',
      silhouette: 'illustration-top-band-text-row',
      semanticRoles: ['statement', 'list'],
      density: 'low',
      variantGroup: 'text-row-illustration',
      scoreAffinity: { contentWithVisual: 74 },
    },
    { ...contentQa, minMediaHeight: 220 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_BOTTOM_LAYOUT_ID,
    '横排短文字与底部辅助插图',
    accepts({
      slideTypes: ['content'],
      textBlocks: [2, 3],
      visuals: [1, 1],
      charts: [0, 0],
      textUnits: 220,
      titleUnits: 38,
      blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0],
      tableCount: [0, 0],
      supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration',
      composition: 'media-full',
      titleLines: 1,
      listStyle: 'bullet',
      decorationRole: 'list',
      titleAccent: 'rule-only',
      supportingIllustration: {
        variant: 'bottom-band',
        textPacking: 'horizontal-row',
        mediaFit: 'contain',
      },
    },
    {
      family: 'text-row-illustration',
      silhouette: 'text-row-illustration-bottom-band',
      semanticRoles: ['statement', 'list'],
      density: 'low',
      variantGroup: 'text-row-illustration',
      scoreAffinity: { contentWithVisual: 73 },
    },
    { ...contentQa, minMediaHeight: 220 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_TOP_LONG_TITLE_LAYOUT_ID,
    '横排短文字与顶部辅助插图长标题',
    accepts({
      slideTypes: ['content'], textBlocks: [2, 3], visuals: [1, 1], charts: [0, 0],
      textUnits: 220, titleUnits: 76, blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0], tableCount: [0, 0], supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration', composition: 'media-full', titleLines: 2,
      listStyle: 'bullet', decorationRole: 'list', titleAccent: 'rule-only',
      supportingIllustration: { variant: 'top-band', textPacking: 'horizontal-row', mediaFit: 'contain' },
    },
    {
      family: 'text-row-illustration', silhouette: 'illustration-top-band-text-row',
      semanticRoles: ['statement', 'list'], density: 'low', variantGroup: 'text-row-illustration',
      scoreAffinity: { contentWithVisual: 74 },
    },
    { ...contentQa, minMediaHeight: 220 },
  ),
  definition(
    SUPPORTING_ILLUSTRATION_BOTTOM_LONG_TITLE_LAYOUT_ID,
    '横排短文字与底部辅助插图长标题',
    accepts({
      slideTypes: ['content'], textBlocks: [2, 3], visuals: [1, 1], charts: [0, 0],
      textUnits: 220, titleUnits: 76, blockKinds: ['text', 'image'],
      requiredBlockKinds: { text: { min: 2, max: 3 }, image: { min: 1, max: 1 } },
      metricCount: [0, 0], tableCount: [0, 0], supportingIllustrationCount: [1, 1],
    }),
    {
      kind: 'supporting-illustration', composition: 'media-full', titleLines: 2,
      listStyle: 'bullet', decorationRole: 'list', titleAccent: 'rule-only',
      supportingIllustration: { variant: 'bottom-band', textPacking: 'horizontal-row', mediaFit: 'contain' },
    },
    {
      family: 'text-row-illustration', silhouette: 'text-row-illustration-bottom-band',
      semanticRoles: ['statement', 'list'], density: 'low', variantGroup: 'text-row-illustration',
      scoreAffinity: { contentWithVisual: 73 },
    },
    { ...contentQa, minMediaHeight: 220 },
  ),
]

const exactlyOne = { min: 1, max: 1 }

/**
 * P0 academic catalog. These definitions intentionally stay separate from the
 * 30-layout compatibility export above; LAYOUT_CATALOG is the selector source
 * of truth while callers that audit the legacy pack keep a stable surface.
 */
export const ACADEMIC_LAYOUTS: LayoutDefinition[] = [
  definition(
    'statement-focus',
    '核心论断聚焦',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 1], visuals: [0, 0], charts: [0, 0],
      textUnits: 220, titleUnits: 38, blockKinds: ['text'], presentationRoles: ['statement'],
      requiredPresentationRoles: { statement: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'statement-focus', variant: 'asymmetric' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-focus', silhouette: 'claim-offset', semanticRoles: ['statement'], density: 'low', scoreAffinity: { contentSingleText: 52 } },
    contentQa,
  ),
  definition(
    'metric-focus',
    '核心指标聚焦',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 160, titleUnits: 38, blockKinds: ['metric'], presentationRoles: ['metric'],
      requiredPresentationRoles: { metric: exactlyOne }, requiredBlockKinds: { metric: exactlyOne }, metricCount: [1, 1],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'metric-focus', variant: 'balanced' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-metric', silhouette: 'metric-centered', semanticRoles: ['metric'], density: 'low', scoreAffinity: { contentSingleText: 58 } },
    contentQa,
  ),
  definition(
    'metric-delta',
    '指标变化对照',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 180, titleUnits: 38, blockKinds: ['metric'], presentationRoles: ['delta'],
      requiredPresentationRoles: { delta: exactlyOne }, requiredBlockKinds: { metric: exactlyOne }, metricCount: [1, 1],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'metric-delta', variant: 'asymmetric' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-metric', silhouette: 'metric-split-delta', semanticRoles: ['metric', 'comparison'], density: 'low', scoreAffinity: { contentSingleText: 60 } },
    contentQa,
  ),
  definition(
    'quote-callout',
    '引文重点页',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 1], visuals: [0, 0], charts: [0, 0],
      textUnits: 260, titleUnits: 38, blockKinds: ['text'], presentationRoles: ['quote'],
      requiredPresentationRoles: { quote: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'quote-callout', variant: 'asymmetric' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-focus', silhouette: 'quote-indented', semanticRoles: ['quote'], density: 'low', scoreAffinity: { contentSingleText: 54 } },
    contentQa,
  ),
  definition(
    'assertion-evidence',
    '论断与证据',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 1], visuals: [1, 1], charts: [0, 1],
      textUnits: 280, titleUnits: 38, blockKinds: ['text', 'image', 'chart'], presentationRoles: ['statement'],
      requiredPresentationRoles: { statement: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'assertion-evidence', variant: 'asymmetric' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-evidence', silhouette: 'claim-left-evidence-right', semanticRoles: ['statement', 'evidence'], density: 'medium', scoreAffinity: { contentWithVisual: 54 } },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    'claim-evidence-implication',
    '论断证据启示',
    accepts({
      slideTypes: ['content'], textBlocks: [2, 2], visuals: [1, 1], charts: [0, 1],
      textUnits: 340, titleUnits: 38, blockKinds: ['text', 'image', 'chart'], presentationRoles: ['statement', 'body', 'callout'],
      requiredPresentationRoles: { statement: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'claim-evidence-implication', variant: 'asymmetric' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-evidence', silhouette: 'claim-band-evidence-implication', semanticRoles: ['statement', 'evidence', 'discussion'], density: 'medium', scoreAffinity: { contentWithVisual: 55 } },
    { ...contentQa, minMediaHeight: 150 },
  ),
  definition(
    'result-limitation-asymmetric',
    '结果与局限',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 1], visuals: [0, 0], charts: [0, 0],
      textUnits: 300, titleUnits: 38, blockKinds: ['metric', 'text'], presentationRoles: ['metric', 'delta', 'limitation'],
      requiredPresentationRoles: { limitation: exactlyOne }, requiredBlockKinds: { metric: exactlyOne, text: exactlyOne }, metricCount: [1, 1],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'result-limitation-asymmetric', variant: 'asymmetric' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-result', silhouette: 'result-wide-limitation-rail', semanticRoles: ['metric', 'limitation'], density: 'medium', scoreAffinity: { contentSingleText: 58 } },
    contentQa,
  ),
  definition(
    'definition-example',
    '定义与示例',
    accepts({
      slideTypes: ['content'], textBlocks: [2, 2], visuals: [0, 0], charts: [0, 0],
      textUnits: 320, titleUnits: 38, blockKinds: ['text'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'definition-example', variant: 'asymmetric' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-explain', silhouette: 'definition-upper-example-lower', semanticRoles: ['definition'], density: 'medium', scoreAffinity: { contentMultiText: 12 } },
    contentQa,
  ),
  definition(
    'chart-hero-annotated',
    '主图与注释',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 1], visuals: [1, 1], charts: [1, 1],
      textUnits: 300, titleUnits: 38, blockKinds: ['chart', 'text'], presentationRoles: ['callout'],
      requiredPresentationRoles: { callout: exactlyOne }, requiredBlockKinds: { chart: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'chart-hero-annotated', variant: 'asymmetric' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-chart', silhouette: 'chart-hero-annotation-rail', semanticRoles: ['evidence', 'interpretation'], density: 'medium', scoreAffinity: { contentWithVisual: 56 } },
    { ...contentQa, minMediaHeight: 220 },
  ),
  definition(
    'chart-with-interpretation',
    '图表与解释',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 2], visuals: [1, 1], charts: [1, 1],
      textUnits: 360, titleUnits: 38, blockKinds: ['chart', 'text'], requiredBlockKinds: { chart: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'chart-with-interpretation', variant: 'vertical' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-chart', silhouette: 'chart-top-interpretation-bottom', semanticRoles: ['evidence', 'interpretation'], density: 'medium', scoreAffinity: { contentWithVisual: 26 } },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    'chart-comparison-with-verdict',
    '双图比较与结论',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 1], visuals: [2, 2], charts: [2, 2],
      textUnits: 340, titleUnits: 38, blockKinds: ['chart', 'text'], presentationRoles: ['statement'],
      requiredBlockKinds: { chart: { min: 2, max: 2 } },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'chart-comparison-with-verdict', variant: 'vertical' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-chart', silhouette: 'charts-paired-verdict-band', semanticRoles: ['comparison', 'verdict'], density: 'medium', variantGroup: 'chart-comparison-with-verdict', scoreAffinity: { contentWithVisual: 58 } },
    { ...contentQa, minMediaHeight: 140 },
  ),
  definition(
    'two-visuals-with-verdict',
    '双视觉与结论',
    accepts({
      slideTypes: ['content'], textBlocks: [1, 1], visuals: [2, 2], charts: [0, 1],
      textUnits: 320, titleUnits: 38, blockKinds: ['image', 'chart', 'text'], presentationRoles: ['statement'],
      requiredPresentationRoles: { statement: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'two-visuals-with-verdict', variant: 'asymmetric' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-evidence', silhouette: 'visuals-stacked-verdict-band', semanticRoles: ['comparison', 'verdict'], density: 'medium', scoreAffinity: { contentWithVisual: 57 } },
    { ...contentQa, minMediaHeight: 110 },
  ),
  definition(
    'process-four-to-six',
    '四至六步过程',
    accepts({
      slideTypes: ['content'], textBlocks: [4, 6], visuals: [0, 0], charts: [0, 0],
      textUnits: 420, titleUnits: 38, blockKinds: ['text'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'process-four-to-six', sequenceSource: 'block-order', variant: 'horizontal' }, decorationRole: 'list', titleAccent: 'rule-only' },
    { family: 'academic-process', silhouette: 'process-ordered-band', semanticRoles: ['process'], density: 'medium', scoreAffinity: { contentMultiText: 26 } },
    { ...contentQa, expectedTextBlocks: 6 },
  ),
  definition(
    'timeline-milestones',
    '里程碑时间线',
    accepts({
      slideTypes: ['content'], textBlocks: [3, 5], visuals: [0, 0], charts: [0, 0],
      textUnits: 360, titleUnits: 38, blockKinds: ['text'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'timeline-milestones', sequenceSource: 'block-order', variant: 'vertical' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-timeline', silhouette: 'timeline-alternating', semanticRoles: ['timeline'], density: 'medium', scoreAffinity: { contentMultiText: 20 } },
    contentQa,
  ),
  definition(
    'study-design-flow',
    '研究设计流程',
    accepts({
      slideTypes: ['content'], textBlocks: [3, 5], visuals: [0, 0], charts: [0, 0],
      textUnits: 340, titleUnits: 38, blockKinds: ['text'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'study-design-flow', sequenceSource: 'block-order', variant: 'horizontal' }, decorationRole: 'list', titleAccent: 'rule-only' },
    { family: 'academic-study-design', silhouette: 'study-arrow-lanes', semanticRoles: ['study-design', 'process'], density: 'medium', scoreAffinity: { contentMultiText: 18 } },
    contentQa,
  ),
  definition(
    'conceptual-framework',
    '概念框架',
    accepts({
      slideTypes: ['content'], textBlocks: [3, 5], visuals: [0, 0], charts: [0, 0],
      textUnits: 320, titleUnits: 38, blockKinds: ['text'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'conceptual-framework', sequenceSource: 'block-order', variant: 'radial' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-framework', silhouette: 'framework-center-satellites', semanticRoles: ['framework'], density: 'medium', scoreAffinity: { contentMultiText: 16 } },
    contentQa,
  ),
]

/** H175-inspired clean-room academic structures, shared by every ThemePack. */
export const FORMAL_DEFENSE_ACADEMIC_LAYOUTS: LayoutDefinition[] = [
  definition(
    'chart-comparison-with-verdict-title-two-line',
    '双图比较长标题',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 1], visuals: [2, 2], charts: [2, 2],
      textUnits: 340, titleUnits: 76, blockKinds: ['chart', 'text'], presentationRoles: ['statement'],
      requiredBlockKinds: { chart: { min: 2, max: 2 } },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 2, academic: { pattern: 'chart-comparison-with-verdict', variant: 'vertical' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-chart', silhouette: 'charts-paired-verdict-band', semanticRoles: ['comparison', 'verdict'], density: 'medium', variantGroup: 'chart-comparison-with-verdict', scoreAffinity: { contentWithVisual: 58 } },
    { ...contentQa, minMediaHeight: 140 },
  ),
  definition(
    'paired-evidence-explained',
    '双证据与独立解释',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [2, 2], charts: [0, 2],
      textUnits: 440, titleUnits: 38, blockKinds: ['image', 'chart'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'paired-evidence-explained', variant: 'horizontal' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-evidence-pair', silhouette: 'evidence-pair-side-by-side-explained', semanticRoles: ['comparison', 'evidence', 'interpretation'], density: 'medium', variantGroup: 'paired-evidence-explained', scoreAffinity: { contentWithVisual: 29 } },
    { ...contentQa, minMediaHeight: 160 },
  ),
  definition(
    'paired-evidence-explained-stacked',
    '纵向双证据与独立解释',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [2, 2], charts: [0, 2],
      textUnits: 440, titleUnits: 38, blockKinds: ['image', 'chart'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'paired-evidence-explained', variant: 'vertical' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-evidence-pair', silhouette: 'evidence-pair-stacked-explained', semanticRoles: ['comparison', 'evidence', 'interpretation'], density: 'medium', variantGroup: 'paired-evidence-explained', scoreAffinity: { contentWithVisual: 29 } },
    { ...contentQa, minMediaHeight: 150 },
  ),
  definition(
    'chart-metrics-summary',
    '主图表与多指标总结',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 1], visuals: [1, 1], charts: [1, 1],
      textUnits: 520, titleUnits: 38, blockKinds: ['chart', 'metric', 'text'],
      requiredBlockKinds: { chart: exactlyOne, metric: { min: 2, max: 4 } }, metricCount: [2, 4],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'chart-metrics-summary', variant: 'vertical' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-chart-summary', silhouette: 'chart-hero-metric-band', semanticRoles: ['evidence', 'metric', 'interpretation'], density: 'medium', scoreAffinity: { contentWithVisual: 68 } },
    { ...contentQa, minMediaHeight: 180 },
  ),
  definition(
    'metric-small-multiples',
    '多指标小倍图',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 420, titleUnits: 38, blockKinds: ['metric'],
      requiredBlockKinds: { metric: { min: 2, max: 4 } }, metricCount: [2, 4],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'metric-small-multiples', variant: 'balanced' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-metric-multiples', silhouette: 'metric-small-multiples', semanticRoles: ['metric', 'comparison'], density: 'medium', variantGroup: 'metric-small-multiples', scoreAffinity: { contentSingleText: 70 } },
    contentQa,
  ),
  definition(
    'metric-small-multiples-title-two-line',
    '多指标小倍图（长标题）',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 420, titleUnits: 76, blockKinds: ['metric'],
      requiredBlockKinds: { metric: { min: 2, max: 4 } }, metricCount: [2, 4],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 2, academic: { pattern: 'metric-small-multiples', variant: 'balanced' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-metric-multiples', silhouette: 'metric-small-multiples', semanticRoles: ['metric', 'comparison'], density: 'medium', variantGroup: 'metric-small-multiples', scoreAffinity: { contentSingleText: 70 } },
    contentQa,
  ),
  definition(
    'findings-synthesis',
    '研究发现与综合判断',
    accepts({
      slideTypes: ['content'], textBlocks: [4, 4], visuals: [0, 0], charts: [0, 0],
      textUnits: 520, titleUnits: 38, blockKinds: ['text'], presentationRoles: ['statement', 'body'],
      requiredPresentationRoles: { statement: exactlyOne },
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'findings-synthesis', variant: 'vertical' }, decorationRole: 'content', titleAccent: 'rule-only' },
    { family: 'academic-findings', silhouette: 'findings-columns-synthesis-band', semanticRoles: ['statement', 'verdict'], density: 'medium', scoreAffinity: { contentMultiText: 64 } },
    { ...contentQa, expectedTextBlocks: 4 },
  ),
  definition(
    'visual-center-annotations',
    '中央视觉与四向注释',
    accepts({
      slideTypes: ['content'], textBlocks: [4, 4], visuals: [1, 1], charts: [0, 1],
      textUnits: 460, titleUnits: 38, blockKinds: ['text', 'image', 'chart'],
    }),
    { kind: 'academic', composition: 'academic', titleLines: 1, academic: { pattern: 'visual-center-annotations', variant: 'radial' }, decorationRole: 'figure', titleAccent: 'rule-only' },
    { family: 'academic-annotated-visual', silhouette: 'visual-center-four-annotations', semanticRoles: ['evidence', 'interpretation', 'framework'], density: 'medium', scoreAffinity: { contentWithVisual: 66 } },
    { ...contentQa, minMediaHeight: 200, expectedTextBlocks: 4 },
  ),
]

const academicTableRecipe = {
  nativeObject: true as const,
  maxColumns: 8 as const,
  maxRows: 12 as const,
}

/**
 * Native academic tables extend the catalog without changing the frozen P0
 * 16-layout audit surface above. Each layout owns a distinct semantic pattern
 * and a conservative a:tbl geometry contract.
 */
export const ACADEMIC_TABLE_LAYOUTS: LayoutDefinition[] = [
  definition(
    'table-full',
    '全宽原生学术表格',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 2400, titleUnits: 38, blockKinds: ['table'],
      requiredBlockKinds: { table: exactlyOne }, tableCount: [1, 1],
      tableColumnCount: [1, 8], tableNativeRowCount: [2, 12],
      tableTakeawayCount: [0, 0], tableHighlightCount: [0, 0],
    }),
    {
      kind: 'academic', composition: 'academic', titleLines: 1,
      academic: { pattern: 'table-full', variant: 'balanced', table: academicTableRecipe },
      decorationRole: 'figure', titleAccent: 'rule-only',
    },
    {
      family: 'academic-table', silhouette: 'table-edge-to-edge',
      semanticRoles: ['evidence', 'comparison'], density: 'high',
      scoreAffinity: { contentTable: 66 },
    },
    contentQa,
  ),
  definition(
    'table-with-takeaway',
    '原生表格与结论行',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 2400, titleUnits: 38, blockKinds: ['table'],
      requiredBlockKinds: { table: exactlyOne }, tableCount: [1, 1],
      tableColumnCount: [1, 8], tableNativeRowCount: [3, 12],
      tableTakeawayCount: [1, 1], tableHighlightCount: [0, 0],
    }),
    {
      kind: 'academic', composition: 'academic', titleLines: 1,
      academic: {
        pattern: 'table-with-takeaway', variant: 'balanced',
        table: { ...academicTableRecipe, takeawayPlacement: 'native-bottom-row' },
      },
      decorationRole: 'figure', titleAccent: 'rule-only',
    },
    {
      family: 'academic-table', silhouette: 'table-native-takeaway',
      semanticRoles: ['evidence', 'interpretation'], density: 'high',
      variantGroup: 'table-with-takeaway',
      scoreAffinity: { contentTableWithTakeaway: 72 },
    },
    contentQa,
  ),
  definition(
    'table-with-takeaway-title-two-line',
    '长标题原生表格与结论行',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 2400, titleUnits: 76, blockKinds: ['table'],
      requiredBlockKinds: { table: exactlyOne }, tableCount: [1, 1],
      tableColumnCount: [1, 8], tableNativeRowCount: [3, 12],
      tableTakeawayCount: [1, 1], tableHighlightCount: [0, 0],
    }),
    {
      kind: 'academic', composition: 'academic', titleLines: 2,
      academic: {
        pattern: 'table-with-takeaway', variant: 'balanced',
        table: { ...academicTableRecipe, takeawayPlacement: 'native-bottom-row' },
      },
      decorationRole: 'figure', titleAccent: 'rule-only',
    },
    {
      family: 'academic-table', silhouette: 'table-native-takeaway-long-title',
      semanticRoles: ['evidence', 'interpretation'], density: 'high',
      variantGroup: 'table-with-takeaway',
      scoreAffinity: { contentTableWithTakeaway: 70 },
    },
    contentQa,
  ),
  definition(
    'ablation-table-delta',
    '消融表格差异强调',
    accepts({
      slideTypes: ['content'], textBlocks: [0, 0], visuals: [0, 0], charts: [0, 0],
      textUnits: 2400, titleUnits: 38, blockKinds: ['table'],
      requiredBlockKinds: { table: exactlyOne }, tableCount: [1, 1],
      tableColumnCount: [1, 8], tableNativeRowCount: [2, 12],
      tableTakeawayCount: [0, 1], tableHighlightCount: [1, 1],
    }),
    {
      kind: 'academic', composition: 'academic', titleLines: 1,
      academic: {
        pattern: 'ablation-table-delta', variant: 'asymmetric',
        table: { ...academicTableRecipe, highlightEncoding: 'fill-and-bold' },
      },
      decorationRole: 'figure', titleAccent: 'rule-only',
    },
    {
      family: 'academic-table', silhouette: 'table-highlight-rail',
      semanticRoles: ['comparison', 'verdict'], density: 'high',
      scoreAffinity: { contentHighlightedTable: 78 },
    },
    contentQa,
  ),
]

export const LAYOUT_CATALOG: LayoutDefinition[] = [
  ...BUILTIN_LAYOUTS,
  ...FORMAL_DEFENSE_SPECIAL_LAYOUTS,
  ...INSTITUTIONAL_REPORT_SPECIAL_LAYOUTS,
  ...SUPPORTING_ILLUSTRATION_LAYOUTS,
  ...ACADEMIC_LAYOUTS,
  ...FORMAL_DEFENSE_ACADEMIC_LAYOUTS,
  ...ACADEMIC_TABLE_LAYOUTS,
]

export function getBuiltinLayout(layoutId: string): LayoutDefinition | undefined {
  return LAYOUT_CATALOG.find((layout) => layout.id === layoutId)
}
