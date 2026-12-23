import type { Box } from '../model/address.ts'
import { boxIn, contains, crosses } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Here } from './edit-parts.ts'
import type { Pasted } from './paste.ts'
import { whyGuarded, whyProtected, type WhyNot } from './writing.ts'

interface CopiedParts {
  readonly rules: boolean
  readonly notes: boolean
  readonly blocks: readonly Area[]
}
function protectedParts(
  target: SheetReader,
  source: SheetReader,
  boxes: readonly Box[],
  bring: CopiedParts,
): WhyNot<'not_allowed'> | undefined {
  const reaches = (area: Area, match: (a: Box, b: Box) => boolean): boolean => {
    const box = boxIn(source, area)
    return box !== undefined && boxes.some((b) => match(b, box))
  }
  const includes = (area: Area) => reaches(area, contains)
  const intersects = (area: Area) => reaches(area, crosses)
  const { merges, formatRules, inputRules, links, notes } = source.parts
  if (merges.some(includes)) return whyGuarded(target, 'changing merged cells')
  if (bring.rules && formatRules.some((rule) => rule.areas.some(intersects))) {
    const blocked = whyProtected(target, 'formatCells', 'copying formatting rules')
    if (blocked !== undefined) return blocked
  }
  if (!bring.notes) return undefined
  if (inputRules.some((rule) => rule.areas.some(intersects))) return whyGuarded(target, 'changing input rules')
  if (links.some((link) => includes(link.area))) {
    const blocked = whyProtected(target, 'insertHyperlinks', 'changing links')
    if (blocked !== undefined) return blocked
  }
  if (notes.some(({ row, column }) => includes({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })))
    return whyProtected(target, 'objects', 'changing notes')
  return undefined
}
export function whyNotCopyParts(
  book: WorkbookReader,
  { sheet, box }: Here,
  pasted: Pasted,
  bring: CopiedParts | undefined,
): WhyNot<'not_allowed'> | undefined {
  const target = book.sheet(pasted.sheet)
  if (target === undefined || target.parts.protection === null) return undefined
  if (pasted.looks !== undefined) {
    for (const { row, column, style } of pasted.looks.cells) {
      const current = book.style(target.cell(row, column)?.style ?? inheritedStyle(target, row, column))
      const next = pasted.looks.styles[style]
      if (current.locked !== next?.locked || current.hidden !== next.hidden)
        return whyGuarded(target, 'changing protection flags')
    }
  }
  if (bring === undefined) return undefined
  const targets = bring.blocks.flatMap((area) => boxIn(target, area) ?? [])
  return protectedParts(target, sheet, [box], bring) ?? protectedParts(target, target, targets, bring)
}
