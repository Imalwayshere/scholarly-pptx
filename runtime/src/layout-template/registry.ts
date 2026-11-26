import type { NormalizedDeckPlan, NormalizedSlide, PageElement } from '../contracts.ts'
import type { ThemePack } from '../theme/contracts.ts'
import type { LayoutDefinition, LayoutRecipeKind } from './contracts.ts'
import type { LayoutMeasurement } from './measurement.ts'
import type { ThreePointOrnamentId } from './signature-ornaments.ts'

export interface LayoutCompilerContext {
  elements: PageElement[]
  deck: NormalizedDeckPlan
  slide: NormalizedSlide
  theme: ThemePack
  layout: LayoutDefinition
  measurement: LayoutMeasurement
  trioOrnamentId?: ThreePointOrnamentId
}

export type LayoutRecipeCompiler = (context: LayoutCompilerContext) => void
export type LayoutCompilerMap = Record<LayoutRecipeKind, LayoutRecipeCompiler>

export interface LayoutCompilerRegistry {
  kinds(): LayoutRecipeKind[]
  has(kind: LayoutRecipeKind): boolean
  compile(kind: LayoutRecipeKind, context: LayoutCompilerContext): void
}

/**
 * Build an exhaustive, immutable recipe registry. Adding a recipe kind now
 * creates a TypeScript error until a compiler is registered for it.
 */
export function defineLayoutCompilerRegistry(compilers: LayoutCompilerMap): LayoutCompilerRegistry {
  const map = Object.freeze({ ...compilers })
  return Object.freeze({
    kinds: () => Object.keys(map) as LayoutRecipeKind[],
    has: (kind: LayoutRecipeKind) => typeof map[kind] === 'function',
    compile: (kind: LayoutRecipeKind, context: LayoutCompilerContext) => {
      const compiler = map[kind]
      if (!compiler) throw new Error(`${context.slide.id}: no compiler registered for layout recipe ${kind}`)
      compiler(context)
    },
  })
}
