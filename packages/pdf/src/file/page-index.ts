import { coordinates } from '../model/box-geometry.ts'
import { isRefusal, type Refusal } from '@office/core'
import type { PdfLink } from '../model/link-regions.ts'
import type { Bookmark } from '../model/outline.ts'
import type { PageEntry } from '../model/page-arrangement.ts'
import type { ObjectFile } from './objects.ts'
import type { Sheet } from './page-tree.ts'

export function pageIndex(
  file: ObjectFile,
  pages: readonly Sheet[],
  marks: readonly Bookmark[] | Refusal,
  links: readonly PdfLink[],
  names: readonly { readonly name: string; readonly page: number }[],
  include?: { readonly media: boolean },
): readonly PageEntry[] | Refusal {
  if (isRefusal(marks)) return marks
  const root = file.resolve(file.root)
  if (isRefusal(root)) return root
  const fields = root.fields.has('/AcroForm') ? ('unsupported' as const) : ('none' as const)
  const indexed = pages.map(({ id, angle, unit, bates, watermarks, running, media, left, bottom, right, top }, i) => {
    const bookmarks: number[] = [],
      links: string[] = [],
      destinations: string[] = []
    return {
      id,
      page: i + 1,
      angle,
      ...(include?.media === true ? { media: coordinates(media) } : {}),
      ...(bates === undefined ? {} : { bates }),
      ...(watermarks === undefined ? {} : { watermarks }),
      ...(running === undefined ? {} : { running }),
      crop: [left, bottom, right, top],
      unit,
      bookmarks,
      links,
      destinations,
      fields,
    }
  })
  for (const [i, entry] of marks.entries()) indexed[entry.page - 1]?.bookmarks.push(i + 1)
  for (const { id, destination } of links) if (destination.kind !== 'web') indexed[destination.page - 1]?.links.push(id)
  for (const { name, page } of names) indexed[page - 1]?.destinations.push(name)
  return indexed
}
