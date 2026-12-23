import type { PageHeading, PagePlaces, PagePoint } from '@office/draw'
import type { DocumentPages } from '../layout/document-pages.ts'
import type { BlockPlace } from '../layout/text-places.ts'
import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import { bookmarksOf } from '../model/reference-numbers.ts'
import { idOf } from '../model/tree.ts'

function bookmarkPlaces(doc: DocReader): ReadonlyMap<string, BlockPlace> {
  const places = new Map<string, BlockPlace>()
  for (const p of doc.paragraphs) {
    const block = doc.holds(p).bookmarks ? idOf(p) : undefined
    if (block === undefined) continue
    for (const [kind, , name, offset] of bookmarksOf(p)) {
      const key = name.toLowerCase()
      if (kind === 'start' && !places.has(key)) places.set(key, { block, offset })
    }
  }
  return places
}
export function pagePlaces(doc: DocReader, all: DocumentPages, chosen: readonly number[]): PagePlaces {
  const order = new Map(chosen.map((page, i) => [page, i]))
  let bookmarks: ReadonlyMap<string, BlockPlace> | undefined
  const pointOf = (place: BlockPlace): PagePoint | undefined => {
    const caret = all.caretAt(place),
      page = caret === undefined ? undefined : order.get(caret.page)
    return caret === undefined || page === undefined ? undefined : { page, x: caret.x, y: caret.top }
  }
  return {
    headings: () =>
      headingsOf(doc)
        .flatMap(({ block, text, level, label }): readonly PageHeading[] => {
          const point = pointOf({ block, offset: 0 })
          return point === undefined ? [] : [{ ...point, level, title: label === '' ? text : `${label} ${text}` }]
        })
        .toSorted((a, b) => a.page - b.page),
    named: (name) => {
      const place = (bookmarks ??= bookmarkPlaces(doc)).get(name.toLowerCase())
      return place === undefined ? undefined : pointOf(place)
    },
  }
}
