import { indexLabels } from '../model/index-marks.ts'
import { canonicalXml, readXml, textOfBytes, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { fieldSeats, saidBy, withResults } from '../model/field-results.ts'
import { livePages, type PageOf } from '../model/page-fields.ts'
import { sameTree, withoutIds } from '../model/tree.ts'

export type { PageOf }
export function pageNumbers(doc: DocReader, pageOf: PageOf): (p: Element) => Element {
  const live = livePages(doc, pageOf)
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
    const labels = indexLabels(p, (seat) => live(seat, '?'))
    if (labels !== undefined) return withResults(p, labels)
    const shown = new Map(
      fieldSeats(p).flatMap((f) => {
        const said = saidBy(f).trim(),
          page = live(f, said)
        return page !== undefined && page !== said && (said === '?' || said === '' || isEdited())
          ? [[f.start, page] as const]
          : []
      }),
    )
    return shown.size === 0 ? p : withResults(p, shown, true)
  }
}
