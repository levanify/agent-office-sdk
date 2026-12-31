import { Schema } from 'effect'
import { threads, reviewed } from '../model/annotation-review.ts'
import { readAnnotations, writeReviews } from '../file/review-objects.ts'
import { accessDraft } from '../file/review-draft.ts'
import type { Rewrite } from '../model/pdf-writer.ts'
import type { IndexedPdfReader } from './pdf-reader.ts'
import { arrange } from '../file/page-changes.ts'
import { pageIndex } from '../file/page-index.ts'
import { arrangementDraft } from '../file/arrangement-draft.ts'
import type { Transition } from '../model/page-arrangement.ts'
import { importedReading } from '../file/imported-reading.ts'
import { changedRegions, visibleRegions } from '../model/link-regions.ts'
import { LinkId } from '../model/links.ts'
import { writeRegions } from '../file/region-objects.ts'
import type { PageUpdate } from '../model/page-insertion.ts'
import { insertedPages } from '../file/inserted-pages.ts'
import { isRefusal, type Context } from '@office/core'
import type { FontFace } from '@office/draw'
import { pictureEdits, visibleImages } from '../model/placed-image.ts'
import { readPictures } from '../file/placed-images.ts'
import { textBoxes } from '../model/text-box.ts'
import { readTextPages } from '../file/text-boxes.ts'
import { updated, type Layer } from '../model/layers.ts'
import { readGroups } from '../file/optional-content.ts'
import { directLinks, pageLinks, visibleLinks } from '../file/page-links.ts'
import { baseObjects, savePdf, writeObjects } from '../file/save-pdf.ts'
import { checkLayerContent } from '../file/content.ts'
import { rotations } from '../model/image-turn.ts'
import { draft } from '../file/draft.ts'
import { readOutline } from '../file/outlines.ts'
import { pageId, destinations } from '../model/outline.ts'
import { openRunning, runningPages } from '../file/running-content.ts'
import { runningOrder, runningDraft } from '../file/running-draft.ts'
import { pageTree } from '../file/page-tree.ts'
import { navigate } from '../layout/navigation.ts'
import { renderPage } from '../layout/render-page.ts'
import { previews } from '../layout/thumbnails.ts'
import { search } from './search.ts'
import { lettersOn } from './letters-on.ts'
import { visibleMarks, markedPage } from '../model/markup.ts'
import { changedMarks, writeMarkup, glyphReader } from '../file/markup-objects.ts'
import { writeDrawings } from '../file/drawing-objects.ts'
import { updatedFigures } from '../model/page-drawing.ts'
import { annotations as drawingsOn } from '../model/drawing-geometry.ts'

const writtenApart: readonly Rewrite['kind'][] = Object.freeze(['review', 'drawing', 'markup', 'region'])
type Opening = Parameters<typeof arrangementDraft>[2]
export function parsePdf(bytes: Uint8Array, opening: Opening, face?: FontFace, bold?: FontFace) {
  const opened = openRunning(bytes)
  if (isRefusal(opened)) return opened
  const { file, markings } = opened
  const groups = readGroups(file)
  if (isRefusal(groups)) return groups
  const tree = pageTree(file.root, file.resolve, groups)
  if (isRefusal(tree)) return tree
  const { available } = tree
  const pages = runningPages(tree.pages, markings)
  if (isRefusal(pages)) return pages
  const text = readTextPages(file, pages)
  if (isRefusal(text)) return text
  const pictures = readPictures(file, pages, text)
  if (isRefusal(pictures)) return pictures
  const boxes = new Map(pages.map((p) => [pageId(p.id), p]))
  const annotations = readAnnotations(pages, file)
  if (isRefusal(annotations)) return annotations
  const regions = pageLinks(annotations.links, file)
  if (isRefusal(regions)) return regions
  const source = {
    ...pictures,
    fields: regions.fields,
    figures: annotations.figures,
    reviews: annotations.reviews,
    marks: annotations.marks,
    glyphs: glyphReader(pages, file),
  }
  const areas = visibleRegions(regions, source.targets)
  const links = directLinks(areas)
  const data = readOutline(file, pages)
  const { imported, inspect, rewriteRuns } = importedReading(
    file,
    pages,
    source,
    groups.size > 0,
    isRefusal(data) ? data : undefined,
  )
  const raw = (context: Context) =>
    runningDraft(draft(file, pages, regions, groups, source, context, available), markings)
  const reader: IndexedPdfReader = {
    pageIndex: (include) =>
      isRefusal(data) ? data : pageIndex(file, pages, data.entries, areas, reader.namedDestinations(), include),
    ...inspect,
    fields: () => regions.fields,
    annotations: () => drawingsOn(source.figures, source.targets, boxes),
    markup: () => visibleMarks(source.marks, source.targets),
    images: () => visibleImages(source),
    textBoxes: () => textBoxes(text),
    layers: () => Array.from(groups.values(), (layer) => ({ ...layer })),
    links: () => visibleLinks(links),
    pdfLinks: () =>
      areas.map((item) => ({ ...item, region: { ...item.region }, destination: { ...item.destination } })),
    namedDestinations: () =>
      Array.from(regions.names, ([name, target]) => ({ name, page: source.targets.indexOf(target) + 1 })),
    count: pages.length,
    bookmarks: () => (isRefusal(data) ? data : data.entries),
    reviews: () => threads(source.marks, source.figures, source.reviews, source.targets),
    ...accessDraft((context) =>
      arrangementDraft(raw(context), context, opening, (bytes) => {
        const parsed = parsePdf(bytes, opening, face, bold)
        return isRefusal(parsed) ? parsed : parsed.raw(context)
      }),
    ),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve, source, face, bold),
    render: (request) => renderPage(pages, file.resolve, request, source, face, bold),
    countsSpaces: true,
    letters: lettersOn(pages, file),
    search: (request) => search(pages, file.resolve, request, text.stories),
  }
  const outline = isRefusal(data) ? undefined : destinations(source.targets, data.entries)
  const targetIds = new Map(links.map(({ id, target }) => [id, pageId(pages[target - 1]?.id ?? '')]))
  const rewritten = (change: Rewrite) => {
    if (isRefusal(data) || (groups.size > 0 && checkLayerContent(pages, file.resolve) !== undefined)) return undefined
    if (writtenApart.includes(change.kind) && isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
    if (change.kind === 'review') {
      const saved = writeReviews(file.bytes, pages, source.reviews, reviewed(source.reviews, change.value))
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'drawing') {
      const saved = writeDrawings(file.bytes, pages, source.figures, updatedFigures(source.figures, change.value))
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'markup') {
      const next = changedMarks(source.marks, change.value, source.glyphs)
      if (next === undefined) return undefined
      const saved = writeMarkup(file.bytes, pages, source.marks, next)
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'story' && markedPage(source.marks, change.value.id)) return undefined
    if (change.kind === 'runs') return rewriteRuns(change.value)
    if (change.kind === 'region') {
      const output = writeRegions(file.bytes, regions, changedRegions(regions, change.value))
      return isRefusal(output) ? undefined : output
    }
    const base = baseObjects(file, data.objects, pages, source)
    if (isRefusal(base)) return undefined
    let entries = data.entries
    let layers: readonly Layer[] = [...groups.values()]
    const { images, apply } = pictureEdits(source.images),
      stories = new Map(source.stories)
    const changed = []
    if (change.kind === 'story') {
      const { id, after } = change.value
      if (after === null) stories.delete(id)
      else stories.set(id, after)
    } else if (change.kind === 'placement') apply(change.value)
    else if (change.kind === 'layer') layers = updated(layers, change.value)
    else if (change.kind === 'outline') {
      const lookup = new Map(source.targets.map((id, i) => [id, i + 1]))
      entries = change.value.after.map(({ title, depth, target }) => ({ title, depth, page: lookup.get(target) ?? 0 }))
    } else if (change.kind === 'link') {
      const original = links.find((item) => item.id === change.value.id)
      const target = source.targets.indexOf(change.value.after) + 1
      if (original === undefined || target === 0) return undefined
      changed.push({ ...original, target })
    } else {
      const access = rotations(images, source, (item) => images.set(item.id, item))
      if (!access.fits(change.value)) return undefined
      access.turn(change.value)
    }
    const saved = savePdf(file, pages, base.bodies, entries, changed, groups, layers, source, {
      ...source,
      images,
      stories,
    })
    return isRefusal(saved) ? undefined : saved
  }
  const inserted = (change: PageUpdate) => {
    if (isRefusal(data)) return undefined
    const current = baseObjects(file, new Set(), pages, source)
    if (isRefusal(current)) return undefined
    const update = insertedPages(file, pages, current.bodies, [change])
    if (isRefusal(update)) return undefined
    const saved = writeObjects(file, update.bodies)
    return isRefusal(saved) ? undefined : saved
  }
  return {
    reader,
    editable: () => !isRefusal(baseObjects(file, new Set(), pages, source)),
    bare: file.bytes,
    markings,
    raw,
    rearrange: (change: Transition) => {
      if (isRefusal(data)) return data
      const current = baseObjects(file, new Set(), pages, source)
      if (isRefusal(current)) return current
      return runningOrder(arrange(file, pages, current.bodies, change), markings)
    },
    source,
    rewritten,
    imported,
    bytes,
    inserted,
    outline,
    targetIds,
    regions,
    boxes,
    nextLink: Schema.decodeUnknownSync(LinkId)('l_' + (file.count + 1) + 'g0R'),
    next: pageId(String(file.count + 1) + ' 0 R'),
  }
}
