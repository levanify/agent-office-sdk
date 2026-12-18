import { canonicalXml, child, everyElement, readXml, textOf, textOfBytes, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { fieldSeats, withResults } from '../model/field-results.ts'
import { paragraphsIn } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { fieldName, fieldWords, pageAskedFor } from '../model/inline.ts'
import { idOf, sameTree, withoutIds } from '../model/tree.ts'

export type PageOf = (block: BlockId) => string | undefined
export function pageNumbers(doc: DocReader, pageOf: PageOf): (p: Element) => Element {
  const homes = new Map<string, BlockId>(), chapters = doc.sections.some((s) => child(s.properties, 'w:pgNumType')?.attributes['w:chapStyle'] !== undefined)
  for (const p of paragraphsIn(doc.body.blocks)) { const id = idOf(p); if (id !== undefined && doc.holds(p).bookmarks) for (const e of everyElement(p)) if (e.name === 'w:bookmarkStart') homes.set(e.attributes['w:name'] ?? '', id) }
  let known: boolean | undefined
  const isEdited = (): boolean => {
    const before = known === undefined ? doc.original(doc.main) : undefined, now = before === undefined ? undefined : doc.tree(doc.main)
    return known ??= before === undefined || now === undefined || !sameTree(withoutIds(now), readXml(canonicalXml(textOfBytes(before))))
  }
  return (p) => {
    if (!doc.holds(p).fields || chapters) return p
    const shown = new Map(fieldSeats(p).flatMap((f) => {
      const said = f.results.flatMap((e) => [...everyElement(e)]).map((e) => (e.name === 'w:t' ? textOf(e) : '')).join('').trim(), to = pageAskedFor(f) ?? (fieldName(f.code) === 'PAGEREF' && (said === '?' || said === '') ? fieldWords(f.code)[1] : undefined), home = to === undefined ? undefined : homes.get(to), page = home === undefined ? undefined : pageOf(home)
      return page !== undefined && page !== said && (said === '?' || said === '' || isEdited()) ? [[f.start, page] as const] : []
    }))
    return shown.size === 0 ? p : withResults(p, shown, true)
  }
}
