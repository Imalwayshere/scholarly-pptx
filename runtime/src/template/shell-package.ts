import JSZip from 'jszip'
import { groupChildSlices, type OpenedPptx } from '../../third_party/genoffice/pptx-engine/src/index.ts'
import { scanSlide } from '../../third_party/genoffice/pptx-engine/src/scan.ts'
import { relsPathFor, resolveTarget, type Relationship } from '../../third_party/genoffice/pptx-engine/src/zip.ts'
import type { ThemeNativeTextBindingManifest } from '../theme/contracts.ts'

const presentationPart = 'ppt/presentation.xml'
const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const relationshipsNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'
const officeDocument = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'

export interface ShellPage {
  path: string
  kept: number[]
  bindings: Record<string, ThemeNativeTextBindingManifest>
  layoutKept?: number[]
  masterKept?: number[]
}

function tag(xml: string, name: string): string {
  return new RegExp(`<${name}(?=[\\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*?(?:/>|>[\\s\\S]*?</${name}>)`).exec(xml)?.[0] ?? ''
}

function opening(xml: string, name: string): string {
  const start = new RegExp(`<${name}(?=[\\s>])(?:[^<>"']|"[^"]*"|'[^']*')*>`).exec(xml)?.[0]
  if (!start) throw new Error(`source XML is missing <${name}>`)
  return start
}

function shapeNumber(xml: string): number {
  return Number(/<p:cNvPr\b[^>]*\bid=["'](\d+)["']/.exec(xml)?.[1])
}

function clearText(xml: string, binding?: ThemeNativeTextBindingManifest): string {
  let index = 0
  return xml.replace(/<a:t\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:t>)/g, (full, attrs: string, text: string | undefined) => {
    const current = index++
    if (binding?.mode === 'replace-run' && current !== binding.runIndex) return full
    if (binding?.mode === 'replace-run-tail' && current < binding.runIndex!) return full
    const leadingWhitespace = binding?.preserveLeadingWhitespace ? /^\s*/.exec(text ?? '')?.[0] ?? '' : ''
    return `<a:t${attrs}>${leadingWhitespace}</a:t>`
  })
}

function clearBinding(xml: string, binding: ThemeNativeTextBindingManifest): string {
  if (binding.descendantShapeId === undefined || shapeNumber(xml) === binding.descendantShapeId) {
    return clearText(xml, binding)
  }
  return [...groupChildSlices(xml)].reverse().reduce((group, child) => {
    if (Number(child.nvId) !== binding.descendantShapeId && !child.xml.startsWith('<p:grpSp')) return group
    return group.slice(0, child.start) + clearBinding(child.xml, binding) + group.slice(child.end)
  }, xml)
}

function projectedDrawing(
  xml: string,
  root: 'p:sld' | 'p:sldLayout' | 'p:sldMaster',
  kept: readonly number[],
  bindings: ShellPage['bindings'] = {},
): string {
  const source = tag(xml, 'p:cSld')
  const scan = scanSlide(source)
  const shapes: string[] = []
  for (const slice of scan.elements) {
    let shape = source.slice(slice.start, slice.end)
    const id = shapeNumber(shape)
    if (!kept.includes(id)) {
      // Preserve inherited placeholder formatting without sample text or images.
      if (root !== 'p:sld' && slice.name === 'p:sp' && /<p:ph[\s/>]/.test(shape)
        && !/\br:(?:embed|link|id)\s*=/.test(shape)) shapes.push(clearText(shape))
      continue
    }
    for (const binding of Object.values(bindings).filter((item) => item.shapeId === id)) {
      shape = clearBinding(shape, binding)
    }
    // Links and actions from example slides do not follow copied decoration.
    shapes.push(shape.replace(/<a:hlink(?:Click|MouseOver)\b[^>]*(?:\/>|>[\s\S]*?<\/a:hlink(?:Click|MouseOver)>)/g, ''))
  }
  const drawing = `<p:cSld>${tag(source, 'p:bg')}<p:spTree>${tag(scan.bodyPrefix, 'p:nvGrpSpPr')}`
    + `${tag(scan.bodyPrefix, 'p:grpSpPr')}${shapes.join('')}</p:spTree></p:cSld>`
  const style = root === 'p:sldMaster'
    ? tag(xml, 'p:clrMap') + tag(xml, 'p:sldLayoutIdLst') + tag(xml, 'p:txStyles')
    : tag(xml, 'p:clrMapOvr')
  return declaration + opening(xml, root) + drawing + style + `</${root}>`
}

function xmlAttribute(value: string): string {
  return value.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;')
}

function relationshipXml(relationships: Iterable<Relationship>): string {
  const items = [...relationships].map(({ id, type, target }) =>
    `<Relationship Id="${xmlAttribute(id)}" Type="${xmlAttribute(type)}" Target="${xmlAttribute(target)}"/>`).join('')
  return `${declaration}<Relationships xmlns="${relationshipsNamespace}">${items}</Relationships>`
}

function referencedIds(xml: string): Set<string> {
  return new Set([...xml.matchAll(/\br:(?:embed|link|id)\s*=\s*["']([^"']+)["']/g)].map((match) => match[1]!))
}

function filterList(xml: string, name: string, ids: Set<string>): string {
  const list = tag(xml, name)
  return list.replace(/<p:(?:sldId|sldMasterId|sldLayoutId)\b[^>]*\/>/g, (item) =>
    [...referencedIds(item)].every((id) => ids.has(id)) ? item : '')
}

export async function buildShellPackage(opened: OpenedPptx, pages: ShellPage[]): Promise<Uint8Array> {
  const { archive } = opened
  const read = (path: string): string => {
    const value = archive.readText(path)
    if (!value) throw new Error(`reference PPTX is missing ${path}`)
    return value
  }
  const layouts = new Map<string, Set<number>>()
  const masters = new Map<string, Set<number>>()
  const parts = new Map<string, string>()
  const relationships = new Map<string, Relationship[]>()
  const media = new Set<string>()
  const themes = new Set<string>()
  const remember = (map: Map<string, Set<number>>, path: string | undefined, kept: readonly number[] = []) => {
    if (!path) return
    map.set(path, new Set([...(map.get(path) ?? []), ...kept]))
  }
  const setPart = (path: string, xml: string, keepStructural: (rel: Relationship) => boolean) => {
    const ids = referencedIds(xml)
    const rels = [...archive.readRels(path).values()].filter((rel) => {
      if (keepStructural(rel)) return true
      if (rel.type.endsWith('/image') && ids.has(rel.id)) {
        media.add(resolveTarget(path, rel.target))
        return true
      }
      return false
    })
    parts.set(path, xml)
    relationships.set(path, rels)
  }

  for (const page of pages) {
    const chain = archive.resolveSlideChain(page.path)
    remember(layouts, chain.layoutPath, page.layoutKept)
    remember(masters, chain.masterPath, page.masterKept)
    if (chain.themePath) themes.add(chain.themePath)
    setPart(page.path, projectedDrawing(read(page.path), 'p:sld', page.kept, page.bindings),
      (rel) => rel.type.endsWith('/slideLayout'))
  }
  for (const [path, ids] of layouts) {
    setPart(path, projectedDrawing(read(path), 'p:sldLayout', [...ids]), (rel) => rel.type.endsWith('/slideMaster'))
  }
  for (const [path, ids] of masters) {
    const allowed = new Set([...archive.readRels(path).values()].filter((rel) => rel.type.endsWith('/slideLayout')
      && layouts.has(resolveTarget(path, rel.target))).map((rel) => rel.id))
    const projection = projectedDrawing(read(path), 'p:sldMaster', [...ids])
    const xml = projection.replace(tag(projection, 'p:sldLayoutIdLst'), filterList(projection, 'p:sldLayoutIdLst', allowed))
    setPart(path, xml, (rel) => allowed.has(rel.id) || rel.type.endsWith('/theme'))
  }
  for (const path of themes) setPart(path, read(path), () => false)

  const presRels = [...archive.readRels(presentationPart).values()].filter((rel) =>
    (rel.type.endsWith('/slide') || rel.type.endsWith('/slideMaster')) && parts.has(resolveTarget(presentationPart, rel.target)))
  const presIds = new Set(presRels.map((rel) => rel.id))
  const pres = read(presentationPart)
  parts.set(presentationPart, declaration + opening(pres, 'p:presentation')
    + filterList(pres, 'p:sldMasterIdLst', presIds) + filterList(pres, 'p:sldIdLst', presIds)
    + tag(pres, 'p:sldSz') + tag(pres, 'p:notesSz') + tag(pres, 'p:defaultTextStyle') + '</p:presentation>')
  relationships.set(presentationPart, presRels)

  const zip = new JSZip()
  for (const [path, xml] of parts) zip.file(path, xml)
  for (const [path, rels] of relationships) {
    if (rels.length) zip.file(relsPathFor(path), relationshipXml(rels))
  }
  for (const path of media) zip.file(path, archive.readBytes(path)!)
  zip.file('_rels/.rels', relationshipXml([{ id: 'rId1', type: officeDocument, target: presentationPart }]))
  zip.file('[Content_Types].xml', read('[Content_Types].xml').replace(/<Override\b[^>]*\/>/g, (item) => {
    const path = /\bPartName=["']\/([^"']+)["']/.exec(item)?.[1]
    return path && (parts.has(path) || media.has(path)) ? item : ''
  }))
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
