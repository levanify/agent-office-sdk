import { Effect } from 'effect'
import { isRefusal, refuse, type Place, type Refusal, type Role } from '@office/core'
import type { GridCell, SeenPart } from '@office/draw'
import type { Painter, Tasks } from './file-tasks.ts'
import type { OpenFile } from './open-file.ts'
import { marksIn } from './placed-marks.ts'
import { slideImages } from './slide-images.ts'

type Drawing<K extends 'picture' | 'view'> = Effect.fn.Return<Tasks[K]['gives'] | Refusal>
const shownAtMost = 500
export const mayChange = (role: Role): boolean => role === 'editor' || role === 'owner'
const onlyShown = ({ at, shown, across, down }: GridCell): GridCell => ({
  at,
  shown,
  ...(across === undefined ? {} : { across }),
  ...(down === undefined ? {} : { down }),
})
function placesSeen(file: OpenFile, seen: SeenPart): readonly Place[] {
  const names =
    seen.kind === 'page'
      ? [seen.place, ...seen.spots.map((s) => s.id)]
      : [
          seen.place,
          ...seen.grid.cells
            .filter((c) => c.shown !== '' || c.value !== undefined)
            .map((c) => `${seen.grid.sheet}!${c.at}`),
        ]
  return names.flatMap((name) => file.placeOf(name) ?? [])
}
export const noPictures = (): Refusal =>
  refuse('unsupported', 'This server cannot make pictures or PDFs. Read the content instead')

export const pictureOf = Effect.fn('pictureOf')(function* (
  painter: Painter | undefined,
  file: OpenFile,
  shown: OpenFile,
  { of, place, index, role, image, slides, now }: Tasks['picture']['takes'],
): Drawing<'picture'> {
  const pages = shown.pages(place, of.title, slides, now)
  if (isRefusal(pages)) return pages
  if (slides !== undefined && image !== undefined) {
    const render = painter?.still
    if (render === undefined) return noPictures()
    const packed = yield* slideImages(pages, image.format, (i) => render(pages, i, image))
    return isRefusal(packed)
      ? packed
      : { ...packed, pages: pages.count, marks: {}, links: file.linksShown(role, place) }
  }
  const made =
    image === undefined
      ? painter === undefined
        ? noPictures()
        : yield* painter.picture(pages, index)
      : painter?.still === undefined
        ? refuse('unsupported', 'This renderer does not offer custom image exports')
        : yield* painter.still(pages, index, image)
  if (isRefusal(made)) return made
  const read = shown.read({ what: 'content', place, after: undefined, limit: shownAtMost, role })
  return {
    bytes: made.bytes,
    notExact: made.notExact,
    pages: pages.count,
    marks: isRefusal(read) ? {} : marksIn(file, read.marks.keys()),
    links: file.linksShown(role, place),
  }
})
export const viewOf = Effect.fn('viewOf')(function* (
  painter: Painter | undefined,
  file: OpenFile,
  shown: OpenFile,
  { place, role }: Tasks['view']['takes'],
): Drawing<'view'> {
  const seen = shown.seen(place)
  if (isRefusal(seen)) return seen
  const { page, media, ...part } = seen,
    made =
      painter === undefined
        ? noPictures()
        : yield* painter.forChat({ count: 1, page: (i) => (i === 0 ? page : undefined), media })
  if (isRefusal(made)) return made
  const told =
    part.kind === 'grid' && !mayChange(role)
      ? { ...part, grid: { ...part.grid, cells: part.grid.cells.map(onlyShown) } }
      : part
  return {
    view: {
      ...told,
      drawing: made.drawing,
      width: page.width,
      height: page.height,
      ...(made.notExact.length === 0 ? {} : { notExact: made.notExact }),
    },
    marks: marksIn(file, placesSeen(file, seen)),
    links: file.linksShown(role, seen.place),
  }
})
