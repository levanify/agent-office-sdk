import { namesInShort } from '@office/core'
import type { SheetId } from '../model/ids.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export function pivotsOutOfDate(book: WorkbookReader, changed: ReadonlySet<SheetId>): readonly string[] {
  const old = book.sheets.flatMap((sheet) => {
    const pivots = sheet.parts.pivots ?? []
    return pivots.some((pivot) => changed.has(pivot.source))
      ? pivotsOn(book, sheet).flatMap(({ state, at }, i) => {
          const source = pivots[i]?.source
          return state === 'stale' && source !== undefined && changed.has(source) ? [at] : []
        })
      : []
  })
  const [first] = old
  return first === undefined
    ? []
    : [
        `The pivot at ${namesInShort(old)} still shows the numbers from before this change. Refresh ${old.length === 1 ? 'it' : 'each'} with {"edit":"setPivot","at":"${first}"}`,
      ]
}
