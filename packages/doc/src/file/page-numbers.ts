import { indexForWord, indexToFill } from '../model/index-marks.ts'
import { canonicalXml, readXml, textOfBytes, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { fieldSeats, saidBy, withResults } from '../model/field-results.ts'
import { fieldName } from '../model/inline.ts'
import { plainPage } from '../model/word-expressions.ts'
import { fieldLocked, livePages, type PageOf, type CountersAt } from '../model/page-fields.ts'
import { idOf, isOn, sameTree, withoutIds } from '../model/tree.ts'

export type { PageOf }
export interface Counted {
  readonly pageOf?: PageOf
  readonly countersAt?: CountersAt
  readonly pageCount?: () => number
}
const pagesToFill =
  (doc: DocReader) =>
  (p: Element): Element =>
    doc.holds(p).fields ? indexToFill(p) : p
export const numbersIn = (doc: DocReader, { pageOf, countersAt, pageCount }: Counted): ((p: Element) => Element) =>
  pageOf === undefined ? pagesToFill(doc) : pageNumbers(doc, pageOf, countersAt, pageCount)
function pageNumbers(
  doc: DocReader,
  pageOf: PageOf,
  countersAt?: CountersAt,
  pageCount?: () => number,
): (p: Element) => Element {
  const live = livePages(doc, pageOf, undefined, countersAt)
  let known: boolean | undefined
  const isEdited = (): boolean => {
    const before = known === undefined ? doc.original(doc.main) : undefined,
      now = before === undefined ? undefined : doc.tree(doc.main)
    return (known ??=
      before === undefined ||
      now === undefined ||
      !sameTree(withoutIds(now), readXml(canonicalXml(textOfBytes(before)))))
  }
  return (p) => {
    if (!doc.holds(p).fields) return p
    const index = indexForWord(p, (seat) => live(seat, '?'))
    if (index !== undefined) return index
    const shown = new Map(
      fieldSeats(p).flatMap((f) => {
        const said = saidBy(f).trim()
        if (plainPage(f.code)) {
          if (fieldLocked(f) || !isOn(f.start.attributes['w:dirty'] ?? '0') || !isEdited()) return []
          const block = idOf(p)
          if (block === undefined || doc.storyOf(block)?.path !== doc.main) return []
          const name = fieldName(f.code)
          const value =
            name === 'NUMPAGES'
              ? pageCount?.()
              : (live(f, said, block) ?? (name === 'PAGE' ? pageOf(block) : undefined))
          return value === undefined || String(value) === said ? [] : [[f.start, String(value)] as const]
        }
        const page = live(f, said)
        return page !== undefined && page !== said && (said === '?' || said === '' || isEdited())
          ? [[f.start, page] as const]
          : []
      }),
    )
    return shown.size === 0 ? p : withResults(p, shown, true)
  }
}
