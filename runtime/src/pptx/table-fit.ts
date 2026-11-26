import type { NewTableCellSpec, Paragraph } from '../../third_party/genoffice/pptx-engine/src/index.ts'
import { weightedTextUnits } from '../layout-template/features.ts'

const EMU_PER_PT = 12_700
const MIN_CELL_FONT_PT = 12
const WIDTH_SAFETY = 1.06
const MIN_LINE_FACTOR = 1.28

function sizes(total: number, weights: number[]): number[] {
  const sum = weights.reduce((value, weight) => value + weight, 0)
  let assigned = 0
  return weights.map((weight, index) => {
    const size = index === weights.length - 1 ? total - assigned : Math.floor(total * weight / sum)
    assigned += size
    return size
  })
}

function tokens(value: string): string[] {
  // Respect native Latin word boundaries rather than treating an English
  // sentence like freely breakable Chinese characters.
  return value.match(/\s+|[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]|[^\s\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]+/gu) ?? []
}

function fontPt(paragraph: Paragraph): number {
  return Math.max(12, ...paragraph.runs.map((run) => run.fontSize ?? 15))
}

function widthPt(value: string, font: number): number {
  return weightedTextUnits(value) * font * WIDTH_SAFETY
}

function paragraphHeightPt(paragraph: Paragraph, width: number, scale: number): number {
  const font = fontPt(paragraph) * scale
  const value = paragraph.runs.map((run) => run.text).join('')
  let lines = 0
  for (const explicitLine of value.split(/\r?\n/)) {
    let used = 0
    let count = 1
    for (const token of tokens(explicitLine)) {
      const space = /^\s+$/.test(token)
      if (space && used === 0) continue
      const tokenWidth = widthPt(token, font)
      if (used > 0 && used + tokenWidth > width) {
        count++
        used = space ? 0 : tokenWidth
      } else used += tokenWidth
      if (used > width) {
        const extra = Math.ceil(used / width) - 1
        count += extra
        used -= extra * width
      }
    }
    lines += count
  }
  return lines * font * Math.max(MIN_LINE_FACTOR, (paragraph.lineHeight ?? 100) / 100 * 1.2)
    + (paragraph.spaceBefore ?? 0) + (paragraph.spaceAfter ?? 0)
}

function columnsPt(cells: NewTableCellSpec[][], total: number, scale: number): number[] | undefined {
  const count = cells[0]!.length
  const minimum = Array.from({ length: count }, () => 54)
  const desired = [...minimum]
  for (const row of cells) row.forEach((cell, column) => {
    if (cell.hMerge || (cell.gridSpan ?? 1) > 1) return
    const padding = ((cell.marginsEmu?.l ?? 0) + (cell.marginsEmu?.r ?? 0)) / EMU_PER_PT + 2
    for (const paragraph of cell.paragraphs ?? []) {
      const font = fontPt(paragraph) * scale
      const value = paragraph.runs.map((run) => run.text).join('')
      const longest = Math.max(0, ...tokens(value).filter((token) => !/^\s+$/.test(token)).map((token) => widthPt(token, font)))
      minimum[column] = Math.max(minimum[column]!, longest + padding)
      desired[column] = Math.max(desired[column]!, Math.min(total / count * 2.7, widthPt(value, font) + padding))
    }
  })
  const minimumTotal = minimum.reduce((sum, value) => sum + value, 0)
  if (minimumTotal > total) return undefined
  const extra = Math.max(0, total - minimumTotal)
  const benefits = desired.map((value, index) => Math.max(1, value - minimum[index]!))
  const sum = benefits.reduce((value, weight) => value + weight, 0)
  return minimum.map((value, index) => value + extra * benefits[index]! / sum)
}

export interface FittedNativeTableGrid {
  cells: NewTableCellSpec[][]
  colWidthsEmu: number[]
  rowHeightsEmu: number[]
  fontScale: number
  minimumRowHeightsEmu: number[]
  overflow?: true
}

/**
 * PowerPoint treats a:tr heights as minima and expands undersized rows on open.
 * Measure every real cell, including caption/takeaway spans, before allocating
 * the bounded frame. A uniform table-wide scale preserves peer font equality.
 */
export function fitNativeTableGrid(cells: NewTableCellSpec[][], widthEmu: number, heightEmu: number, allowDraftOverflow = false): FittedNativeTableGrid {
  const smallestFont = Math.min(...cells.flatMap((row) => row.flatMap((cell) =>
    (cell.paragraphs ?? []).flatMap((paragraph) => paragraph.runs.map((run) => run.fontSize ?? 15)))))
  const floor = Math.min(1, MIN_CELL_FONT_PT / smallestFont)
  const scales = [1, ...Array.from({ length: 8 }, (_, index) => 1 - (index + 1) * 0.025)
    .filter((scale) => scale > floor), floor]
  for (const scale of [...new Set(scales)]) {
    const columns = columnsPt(cells, widthEmu / EMU_PER_PT, scale)
    if (!columns) continue
    const minimaPt = cells.map((row) => Math.max(24, ...row.map((cell, column) => {
      if (cell.hMerge || cell.vMerge) return 0
      const span = cell.gridSpan ?? 1
      const cellWidth = columns.slice(column, column + span).reduce((sum, value) => sum + value, 0)
      const horizontal = ((cell.marginsEmu?.l ?? 0) + (cell.marginsEmu?.r ?? 0)) / EMU_PER_PT + 2
      const vertical = ((cell.marginsEmu?.t ?? 0) + (cell.marginsEmu?.b ?? 0)) / EMU_PER_PT + 2
      return vertical + (cell.paragraphs ?? []).reduce((sum, paragraph) =>
        sum + paragraphHeightPt(paragraph, Math.max(1, cellWidth - horizontal), scale), 0)
    })))
    const minimumRowHeightsEmu = minimaPt.map((value) => Math.ceil(value * EMU_PER_PT))
    const minimumHeight = minimumRowHeightsEmu.reduce((sum, value) => sum + value, 0)
    if (minimumHeight > heightEmu) continue
    const spare = sizes(heightEmu - minimumHeight, minimaPt)
    return {
      cells: cells.map((row) => row.map((cell) => ({
        ...cell,
        paragraphs: cell.paragraphs?.map((paragraph) => ({
          ...paragraph,
          runs: paragraph.runs.map((run) => ({ ...run, fontSize: Math.round((run.fontSize ?? 15) * scale * 100) / 100 })),
        })),
      }))),
      colWidthsEmu: sizes(widthEmu, columns),
      rowHeightsEmu: minimumRowHeightsEmu.map((value, index) => value + spare[index]!),
      fontScale: scale,
      minimumRowHeightsEmu,
    }
  }
  if (allowDraftOverflow) {
    // Preserve every cell and a uniform readable font. Native rows may expand
    // on open: the user can adjust the editable draft rather than lose data.
    const columns = columnsPt(cells, widthEmu / EMU_PER_PT, floor)
      ?? cells[0]!.map(() => widthEmu / EMU_PER_PT / cells[0]!.length)
    const minimaPt = cells.map((row) => Math.max(24, ...row.map((item, column) => {
      if (item.hMerge || item.vMerge) return 0
      const width = columns.slice(column, column + (item.gridSpan ?? 1)).reduce((sum, value) => sum + value, 0)
      const horizontal = ((item.marginsEmu?.l ?? 0) + (item.marginsEmu?.r ?? 0)) / EMU_PER_PT + 2
      const vertical = ((item.marginsEmu?.t ?? 0) + (item.marginsEmu?.b ?? 0)) / EMU_PER_PT + 2
      return vertical + (item.paragraphs ?? []).reduce((sum, paragraph) =>
        sum + paragraphHeightPt(paragraph, Math.max(1, width - horizontal), floor), 0)
    })))
    const minimumRowHeightsEmu = minimaPt.map((value) => Math.ceil(value * EMU_PER_PT))
    const baseHeight = Math.min(Math.floor(heightEmu / cells.length), Math.ceil(24 * EMU_PER_PT))
    const extra = sizes(heightEmu - baseHeight * cells.length, minimaPt.map((value) => Math.max(1, value - 24)))
    return { cells: cells.map((row) => row.map((item) => ({ ...item,
      paragraphs: item.paragraphs?.map((paragraph) => ({ ...paragraph,
        runs: paragraph.runs.map((run) => ({ ...run, fontSize: Math.round((run.fontSize ?? 15) * floor * 100) / 100 })),
      })),
    }))), colWidthsEmu: sizes(widthEmu, columns),
      rowHeightsEmu: extra.map((value) => value + baseHeight), fontScale: floor, minimumRowHeightsEmu, overflow: true }
  }
  throw new Error('native table cannot fit its measured cell content at the 12pt readability floor')
}
