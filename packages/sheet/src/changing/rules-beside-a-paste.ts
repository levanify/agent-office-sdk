import type { Area } from '../model/cell.ts'
import { boxIn, contains } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { Recording } from './recording.ts'

const endedThere = (sheet: SheetReader, before: readonly Area[], piece: Area): boolean => {
  const box = boxIn(sheet, piece)
  return before.some((area) => {
    const was = boxIn(sheet, area)
    return was !== undefined && box !== undefined && was.toRow === box.toRow && contains(was, box)
  })
}
export function growOnlyWholeRules(to: Recording, id: SheetId, before: readonly FormatRule[], grow: () => void): void {
  const sheet = to.sheet(id),
    cut = sheet.parts.formatRules
  grow()
  const grown = sheet.parts.formatRules
  if (grown === cut) return
  const areasBefore = new Map(before.map((rule) => [rule.id, rule.areas]))
  to.part(
    id,
    'formatRules',
    grown.map((rule, i) => {
      const pieces = cut[i]?.areas ?? [],
        was = areasBefore.get(rule.id) ?? []
      return {
        ...rule,
        areas: rule.areas.map((area, n) => {
          const piece = pieces[n]
          return piece === undefined || piece === area || endedThere(sheet, was, piece) ? area : piece
        }),
      }
    }),
  )
}
