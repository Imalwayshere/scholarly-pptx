import { readdir, readFile, stat } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import type { DeckStyle, NormalizedDeckPlan } from '../contracts.ts'
import {
  type ThemeColor,
  type ThemeLocalObjectTemplateManifest,
  type ThemeManifest,
  type ThemePack,
  type ThemeSnapshot,
} from './contracts.ts'
import { parseThemeManifest, parseThemeTokens } from './validate.ts'

const builtinThemeRoot = resolve(import.meta.dirname, '../../themes')
const builtinThemeIds = ['formal-defense-blue', 'funding-academic-red', 'forum-academic-red']
export const starterThemePath = join(builtinThemeRoot, 'academic-neutral')

export function themePackDirectory(selection: string): string {
  if (selection === 'starter') return starterThemePath
  return builtinThemeIds.includes(selection) ? join(builtinThemeRoot, selection) : resolve(selection)
}

async function isFile(path: string): Promise<boolean> {
  try {
    return (await stat(path)).isFile()
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return false
    throw error
  }
}

function styleFrom(manifest: ThemeManifest, tokens: ThemePack['tokens']): DeckStyle {
  const bodyFont = tokens.typography.body?.fontFamily || tokens.typography.slideTitle?.fontFamily || 'Microsoft YaHei'
  return {
    name: manifest.id,
    background: tokens.colors.background,
    surface: tokens.colors.surface,
    primary: tokens.colors.primary,
    secondary: tokens.colors.secondary,
    text: tokens.colors.text,
    mutedText: tokens.colors.mutedText,
    fontFamily: bodyFont,
    typography: tokens.typography,
  }
}

function resolveColor(
  manifest: ThemeManifest,
  requestedColor?: ThemeColor,
): ThemeColor | undefined {
  if (!manifest.colorVariants) {
    if (requestedColor) throw new Error(`theme ${manifest.id} does not support themeColor`)
    return undefined
  }
  const color = requestedColor ?? manifest.defaultColor
  if (!color || !manifest.colorVariants[color]) {
    throw new Error(`theme ${manifest.id} does not support themeColor ${String(color)}`)
  }
  return color
}

function mergeLocalObjectTemplate(
  manifest: ThemeManifest,
  color: ThemeColor | undefined,
): ThemeLocalObjectTemplateManifest | undefined {
  const override = color ? manifest.colorVariants?.[color]?.localObjectTemplate : undefined
  if (!override) return manifest.localObjectTemplate
  const templates = override.templates ?? manifest.localObjectTemplate?.templates
  if (!templates) {
    throw new Error(`theme ${manifest.id} color ${color} has no native object template map to inherit`)
  }
  return { file: override.file, sha256: override.sha256, templates }
}

export async function loadThemePack(
  directory: string,
  options: { color?: ThemeColor; version?: string; assetDir?: string } = {},
): Promise<ThemePack> {
  const rootDir = resolve(directory)
  const manifestPath = join(rootDir, 'manifest.json')
  const rawManifest = JSON.parse((await readFile(manifestPath, 'utf8')).replace(/^\uFEFF/, ''))
  const declaredManifest = parseThemeManifest(rawManifest, rawManifest?.source === 'builtin' ? 'builtin' : 'user-json')
  const themeId = declaredManifest.id
  if (options.version && declaredManifest.version !== options.version) {
    throw new Error(`theme ${themeId} version mismatch: requested ${options.version}, available ${declaredManifest.version}`)
  }
  const color = resolveColor(declaredManifest, options.color)
  const variant = color ? declaredManifest.colorVariants?.[color] : undefined
  const manifest: ThemeManifest = {
    ...declaredManifest,
    name: variant?.name ?? declaredManifest.name,
    description: variant?.description ?? declaredManifest.description,
    tokens: variant?.tokens ?? declaredManifest.tokens,
    preview: variant?.preview ?? declaredManifest.preview,
    localAssets: variant?.localAssets ?? declaredManifest.localAssets,
    localObjectTemplate: mergeLocalObjectTemplate(declaredManifest, color),
  }
  const tokensPath = join(rootDir, manifest.tokens)
  const tokens = parseThemeTokens(JSON.parse(await readFile(tokensPath, 'utf8')) as unknown)
  const previewPath = manifest.preview ? join(rootDir, manifest.preview) : undefined
  const templatePath = manifest.templatePptx ? join(rootDir, manifest.templatePptx) : undefined
  if (previewPath && !(await stat(previewPath)).isFile()) throw new Error(`theme ${themeId} preview is missing`)
  if (templatePath && !(await stat(templatePath)).isFile()) throw new Error(`theme ${themeId} templatePptx is missing`)
  const localAssetRoot = options.assetDir ? resolve(options.assetDir) : join(rootDir, 'assets')
  const localAssets: ThemePack['localAssets'] = {}
  for (const [key, asset] of Object.entries(manifest.localAssets ?? {})) {
    const assetPath = join(localAssetRoot, asset.file)
    if (!(await isFile(assetPath))) continue
    localAssets[key] = {
      id: `theme-${manifest.id}-${key}`,
      src: assetPath,
      width: asset.width,
      height: asset.height,
      mime: asset.mime,
      sha256: asset.sha256,
      origin: 'brand',
      alt: asset.alt,
      sourceSlideId: `theme:${manifest.id}`,
    }
  }
  const localObjectTemplatePath = manifest.localObjectTemplate
    ? join(localAssetRoot, manifest.localObjectTemplate.file)
    : undefined
  const localObjectTemplate = manifest.localObjectTemplate && localObjectTemplatePath && await isFile(localObjectTemplatePath)
    ? { ...manifest.localObjectTemplate, path: localObjectTemplatePath }
    : undefined
  return {
    manifest,
    color,
    tokens,
    style: styleFrom(manifest, tokens),
    rootDir,
    previewPath,
    templatePath,
    localAssetRoot,
    localAssets,
    ...(localObjectTemplate ? { localObjectTemplate } : {}),
  }
}

export async function listThemePacks(directory: string, assetRoot?: string) {
  const paths: { path: string; assetDir?: string }[] = builtinThemeIds.map((id) => ({
    path: join(builtinThemeRoot, id),
  }))
  const library = resolve(directory)
  try {
    for (const entry of await readdir(library, { withFileTypes: true })) {
      const path = join(library, entry.name)
      if (entry.isDirectory() && await isFile(join(path, 'manifest.json'))) {
        paths.push({ path, assetDir: assetRoot ? join(assetRoot, entry.name) : undefined })
      }
    }
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
  }
  return Promise.all(paths.map(async ({ path, assetDir }) => {
    const theme = await loadThemePack(path, { assetDir })
    return {
      id: theme.manifest.id, name: theme.manifest.name, version: theme.manifest.version, path,
      available: !theme.manifest.localObjectTemplate || Boolean(theme.localObjectTemplate),
      colors: Object.keys(theme.manifest.colorVariants ?? {}),
      ...(theme.localAssetRoot ? { assetDir: theme.localAssetRoot } : {}),
    }
  }))
}

export function themeSnapshot(theme: ThemePack): ThemeSnapshot {
  return {
    id: theme.manifest.id,
    name: theme.manifest.name,
    version: theme.manifest.version,
    source: theme.manifest.source,
    color: theme.color,
    layoutFamily: theme.manifest.layoutFamily,
    capabilities: [...(theme.manifest.capabilities ?? [])],
    deckStructure: theme.manifest.deckStructure ?? { standaloneContents: 'keep' },
    style: theme.style,
    tokens: theme.tokens,
    localAssets: { ...(theme.manifest.localAssets ?? {}) },
    ...(theme.localObjectTemplate
      ? { localObjectTemplate: { ...theme.manifest.localObjectTemplate!, templates: { ...theme.manifest.localObjectTemplate!.templates } } }
      : {}),
  }
}

/** Attach present local theme assets to the normalized deck without replacing user assets. */
export function attachThemeAssets(deck: NormalizedDeckPlan, theme: ThemePack): void {
  for (const asset of Object.values(theme.localAssets)) {
    const existing = deck.assets[asset.id]
    if (existing && existing.sha256 !== asset.sha256) {
      throw new Error(`theme asset id collision for ${asset.id}`)
    }
    if (!existing) deck.assets[asset.id] = { ...asset }
  }
}

export function themeAssetId(theme: ThemePack, key: string): string | undefined {
  return theme.localAssets[key]?.id
}
