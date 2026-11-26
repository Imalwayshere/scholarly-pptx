import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { basename, dirname, extname, resolve } from 'node:path'
import { parseArgs } from 'node:util'
import { loadAsset } from './assets.ts'
import type { BrandLogoSelection } from './branding.ts'
import { renderSlidePlanToPptx } from './pipeline.ts'
import { authorTemplate } from './template/author.ts'
import { inspectTemplatePptx } from './template/inspect.ts'
import { THEME_COLORS, type ThemeColor } from './theme/contracts.ts'
import { listThemePacks, loadThemePack, themePackDirectory, themeSnapshot } from './theme/registry.ts'

const usage = `scholarly-pptx local CLI
  template list [--library templates] [--asset-root <private-assets>]
  template inspect --input <reference.pptx>
  template build --input <reference.pptx> --mapping <mapping.json> --out-dir <ThemePack>
  template info --theme-pack <template-id|directory> [--asset-dir <folder>] [--theme-color <color>]
  render --input <reviewed.slide-plan.json> --theme-pack <template-id|directory> --output <deck.pptx>
    [--language chinese|english] [--theme-color red|blue|green|purple] [--theme-version <version>]
    [--asset-dir <private-template-assets>] [--logo-mode template|upload|none] [--logo <image>]`

const stringOption = { type: 'string' } as const
const options = {
  input: stringOption, output: stringOption, mapping: stringOption, 'out-dir': stringOption,
  'theme-pack': stringOption, 'theme-color': stringOption, 'theme-version': stringOption,
  language: stringOption, library: stringOption, 'asset-root': stringOption, 'asset-dir': stringOption,
  'logo-mode': stringOption, logo: stringOption,
}
type Values = Partial<Record<keyof typeof options, string>>
const print = (value: unknown) => process.stdout.write(`${JSON.stringify(value, null, 2)}\n`)
const readJson = async (path: string) => JSON.parse((await readFile(path, 'utf8')).replace(/^\uFEFF/, ''))

function required(values: Values, option: keyof typeof options): string {
  const value = values[option]
  if (!value) throw new Error(`--${option} is required\n${usage}`)
  return value
}

async function logoSelection(values: Values): Promise<BrandLogoSelection> {
  const mode = values['logo-mode'] ?? 'template'
  if (mode === 'template' || mode === 'none') {
    if (values.logo) throw new Error('--logo requires --logo-mode upload')
    return { mode }
  }
  if (mode !== 'upload') throw new Error('--logo-mode must be template, upload, or none')
  const path = resolve(required(values, 'logo'))
  if (!/\.(png|jpe?g|webp|svg)$/i.test(extname(path))) throw new Error('LOGO must be PNG, JPEG, WebP, or SVG')
  const bytes = await readFile(path)
  if (!bytes.length || bytes.length > 5 * 1024 * 1024) throw new Error('LOGO must be 1 byte to 5 MiB')
  const image = await loadAsset({ id: 'uploaded-logo', src: path, sourceSlideId: 'slide-01' },
    { allowedLocalRoots: [dirname(path)] })
  const { width, height } = image
  if (!width || !height || width > 10000 || height > 10000 || width * height > 25_000_000) {
    throw new Error('LOGO dimensions are invalid or too large')
  }
  if (!['png', 'jpg', 'webp'].includes(image.ext)) throw new Error('LOGO image format is unsupported')
  const sha256 = createHash('sha256').update(image.bytes).digest('hex')
  return { mode, src: `data:${image.mime};base64,${Buffer.from(image.bytes).toString('base64')}`,
    width, height, mime: image.mime, sha256 }
}

async function chosenTheme(values: Values) {
  const path = required(values, 'theme-pack')
  const color = values['theme-color'] as ThemeColor | undefined
  if (color && !THEME_COLORS.includes(color)) throw new Error('--theme-color must be red, blue, green, or purple')
  return loadThemePack(themePackDirectory(path), {
    color, version: values['theme-version'], assetDir: values['asset-dir'],
  })
}

async function main(): Promise<void> {
  const args = process.argv.slice(2)
  if (!args.length || args.includes('--help') || args.includes('-h')) {
    process.stdout.write(`${usage}\n`)
    return
  }
  const { positionals, values } = parseArgs({ args, options, allowPositionals: true })
  switch (positionals.join(' ')) {
    case 'template list':
      print(await listThemePacks(values.library ?? 'templates', values['asset-root']))
      return
    case 'template inspect': {
      const input = resolve(required(values, 'input'))
      const inspection = await inspectTemplatePptx(await readFile(input), { fileName: basename(input) })
      print({ ...inspection, sampleSlides: inspection.sampleSlides.map((slide) => ({ ...slide, page: slide.sourceIndex + 1 })) })
      return
    }
    case 'template build':
      print(await authorTemplate(resolve(required(values, 'input')), resolve(required(values, 'mapping')),
        resolve(required(values, 'out-dir'))))
      return
    case 'template info':
      print(themeSnapshot(await chosenTheme(values)))
      return
    case 'render': {
      const input = resolve(required(values, 'input'))
      const outputPath = resolve(required(values, 'output'))
      const theme = await chosenTheme(values)
      if (theme.manifest.localObjectTemplate && !theme.localObjectTemplate) {
        throw new Error(`template assets missing for ${theme.manifest.id}: expected ${theme.manifest.localObjectTemplate.file} in ${theme.localAssetRoot}`)
      }
      const language = values.language
      if (language !== undefined && language !== 'chinese' && language !== 'english') {
        throw new Error('--language must be chinese or english')
      }
      const brand = await logoSelection(values)
      const roots = [dirname(input), ...(theme.localAssetRoot ? [theme.localAssetRoot] : [])]
      const result = await renderSlidePlanToPptx(await readJson(input), {
        outputPath, theme, language, branding: brand,
        assetOptions: { allowedLocalRoots: roots },
      })
      print({
        output: result.outputPath, report: result.qaReportPath, verification: result.verificationPath,
        slides: result.verification.slideCount,
        theme: { id: result.theme.id, version: result.theme.version, color: result.theme.color },
        visualReviewSlides: result.visualReviewSlides, warnings: result.warnings,
      })
      return
    }
    default:
      throw new Error(usage)
  }
}

main().catch((error: unknown) => {
  process.stderr.write(`${error instanceof Error ? error.message : String(error)}\n`)
  process.exitCode = 1
})
