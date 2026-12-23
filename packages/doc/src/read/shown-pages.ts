import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Pages } from '@office/draw'
import { elementsOf } from '@office/ooxml'
import type { DocumentPages } from '../layout/document-pages.ts'
import { describe } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { found } from '../model/targets.ts'
import { paragraphsIn } from '../model/flow.ts'
import { readBlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'
import { chosenPages } from './chosen-pages.ts'
import { pagePlaces } from './page-places.ts'
import { partOf } from './reach.ts'

export function pages(doc: DocReader, asked: string | undefined, all: DocumentPages): Pages | Refusal {
  const place = partOf(doc, asked),
    counted = /^page\s+(\d+)$/i.exec(place?.trim() ?? '')
  const some = (chosen: readonly number[]): Pages => ({
      count: chosen.length,
      page: (i) => {
        const index = chosen[i]
        return index === undefined ? undefined : all.page(index)
      },
      media: all.media,
      places: pagePlaces(doc, all, chosen),
    }),
    one = (index: number): Pages => some([index])
  if (place === undefined) return some(Array.from({ length: all.count }, (_, i) => i))
  const chosen = chosenPages(place, all.count)
  if (chosen !== undefined) return isRefusal(chosen) ? chosen : some(chosen)
  if (counted !== null) {
    const n = Number(counted[1])
    return n >= 1 && n <= all.count ? one(n - 1) : refuse('invalid', `This document has ${all.count} pages`)
  }
  const at = found(doc, place)
  if (isRefusal(at)) return at
  const section = /^section\s/i.test(place.trim()) ? doc.sections.find((s) => s.id === at.id) : undefined,
    first = section === undefined ? undefined : doc.blocks[section.from]?.element,
    inside = [
      ...paragraphsIn(
        at.element.name === 'w:p' || at.element.name === 'w:tbl'
          ? [first ?? at.element]
          : first === undefined
            ? elementsOf(at.element)
            : [first],
      ),
    ].map(idOf)
  for (const id of [at.id, ...inside]) {
    const block = readBlockId(id),
      index = block === undefined ? undefined : all.pageOf(block)
    if (index !== undefined) return one(index)
  }
  return refuse(
    'invalid',
    `${describe(doc, at.id, at.element)} is not drawn on any page. Name a paragraph, a table or pages such as "page 2" or "pages 2-4, 6"`,
  )
}
