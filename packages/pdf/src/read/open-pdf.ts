import { threads, reviewed, type ReviewChange } from '../model/annotation-review.ts'
import { readAnnotations, writeReviews } from '../file/review-objects.ts'
import { accessDraft } from '../file/review-draft.ts'
import type { PdfWriter, Rewrite, Update } from '../model/pdf-writer.ts'
import type { ContentState } from '../model/content-commands.ts'
import type { IndexedPdfReader } from './pdf-reader.ts'
import { arrange, arrangementOf } from '../file/page-changes.ts'
import { pageIndex } from '../file/page-index.ts'
import { arrangementDraft } from '../file/arrangement-draft.ts'
import type { Transition } from '../model/page-arrangement.ts'
import type { RunUpdate } from '../model/imported-run.ts'
import { importedReading } from '../file/imported-reading.ts'
import { changedRegions, visibleRegions, type RegionEdit } from '../model/link-regions.ts'
import { LinkId } from '../model/links.ts'
import { writeRegions } from '../file/region-objects.ts'
import type { PageUpdate } from '../model/page-insertion.ts'
import { insertedPages } from '../file/inserted-pages.ts'
import { isRefusal, refuse, type Context, type Refusal } from '@office/core'
import type { FontFace } from '@office/draw'
import { pictureEdits, type PlacementUpdate, visibleImages } from '../model/placed-image.ts'
import { readPictures } from '../file/placed-images.ts'
import { textBoxes, type BoxUpdate } from '../model/text-box.ts'
import { readTextPages } from '../file/text-boxes.ts'
import { type Retarget } from '../model/links.ts'
import { updated, type Layer, type LayerUpdate } from '../model/layers.ts'
import { readGroups } from '../file/optional-content.ts'
import { directLinks, pageLinks, visibleLinks } from '../file/page-links.ts'
import { baseObjects, savePdf, writeObjects } from '../file/save-pdf.ts'
import { checkLayerContent } from '../file/content.ts'
import { rotations } from '../model/image-turn.ts'
import { draft } from '../file/draft.ts'
import { readOutline } from '../file/outlines.ts'
import { pageId, destinations, type Replacement } from '../model/outline.ts'
import { openRunning, runningPages, withRunning } from '../file/running-content.ts'
import { runningOrder, runningDraft, furnitureOf } from '../file/running-draft.ts'
import { pageTree } from '../file/page-tree.ts'
import { navigate } from '../layout/navigation.ts'
import { renderPage } from '../layout/render-page.ts'
import { previews } from '../layout/thumbnails.ts'
import { search } from './search.ts'
import { letterRows } from '../model/letter-rows.ts'
import { lettersOf } from '../file/markup-objects.ts'
import type { Pdfium } from '../pdfium/engine.ts'
import { readWithPdfium } from '../pdfium/open.ts'
import { editWithPdfium } from '../pdfium/session.ts'
import { visibleMarks, markedPage, type MarkUpdate } from '../model/markup.ts'
import { changedMarks, writeMarkup, glyphReader } from '../file/markup-objects.ts'
import { writeDrawings } from '../file/drawing-objects.ts'
import { updatedFigures, type FigureEdit } from '../model/page-drawing.ts'
import { annotations as drawingsOn } from '../model/drawing-geometry.ts'
function parsePdf(bytes: Uint8Array, face?: FontFace, bold?: FontFace) {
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
      arrangementDraft(
        raw(context),
        context,
        (bytes) => openPdfSource(bytes, face, bold),
        (bytes) => {
          const parsed = parsePdf(bytes, face, bold)
          return isRefusal(parsed) ? parsed : parsed.raw(context)
        },
      ),
    ),
    navigate: (request) => navigate(pages, request),
    thumbnail: previews(pages, file.resolve, source, face, bold),
    render: (request) => renderPage(pages, file.resolve, request, source, face, bold),
    countsSpaces: true,
    letters: (page) => {
      const sheet = pages[page - 1]
      if (sheet === undefined) return refuse('invalid', 'Choose a page in this PDF')
      const lines = lettersOf(sheet, file)
      if (isRefusal(lines)) return lines
      let before = 0
      return lines.flatMap(({ text, glyphs }) => {
        const start = before
        before += glyphs.length
        return glyphs.includes(undefined)
          ? []
          : letterRows(
              text,
              glyphs.map((glyph) => glyph?.quad),
            ).map((row) => ({ ...row, start: start + row.start }))
      })
    },
    search: (request) => search(pages, file.resolve, request, text.stories),
  }
  const outline = isRefusal(data) ? undefined : destinations(source.targets, data.entries)
  const targetIds = new Map(links.map(({ id, target }) => [id, pageId(pages[target - 1]?.id ?? '')]))
  const rewritten = (change: Rewrite) => {
    if (isRefusal(data) || (groups.size > 0 && checkLayerContent(pages, file.resolve) !== undefined)) return undefined
    if (change.kind === 'review') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const saved = writeReviews(file.bytes, pages, source.reviews, reviewed(source.reviews, change.value))
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'drawing') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const saved = writeDrawings(file.bytes, pages, source.figures, updatedFigures(source.figures, change.value))
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'markup') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
      const next = changedMarks(source.marks, change.value, source.glyphs)
      if (next === undefined) return undefined
      const saved = writeMarkup(file.bytes, pages, source.marks, next)
      return isRefusal(saved) ? undefined : saved
    }
    if (change.kind === 'story' && markedPage(source.marks, change.value.id)) return undefined
    if (change.kind === 'runs') return rewriteRuns(change.value)
    if (change.kind === 'region') {
      if (isRefusal(baseObjects(file, new Set(), pages, source))) return undefined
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
    nextLink: LinkId.parse('l_' + (file.count + 1) + 'g0R'),
    next: pageId(String(file.count + 1) + ' 0 R'),
  }
}

export function openPdf(
  bytes: Uint8Array,
  face?: FontFace,
  bold?: FontFace,
  pdfium?: Pdfium,
): IndexedPdfReader | Refusal {
  const result = parsePdf(bytes, face, bold)
  if (pdfium !== undefined && (isRefusal(result) || !result.editable())) {
    const file = readWithPdfium(pdfium, bytes)
    return isRefusal(file) ? file : file.reader
  }
  return isRefusal(result) ? result : result.reader
}

export interface PdfSource extends PdfWriter, ContentState {
  readonly reader: IndexedPdfReader
  readonly checkpoint: () => () => void
  readonly copy: () => Uint8Array
}
export function openPdfSource(
  bytes: Uint8Array,
  face?: FontFace,
  bold?: FontFace,
  pdfium?: Pdfium,
): PdfSource | Refusal {
  const open = (raw: Uint8Array) => parsePdf(raw, face, bold)
  const own = bytes.slice()
  const first = open(own)
  if (pdfium !== undefined && (isRefusal(first) || !first.editable())) {
    return editWithPdfium(pdfium, own)
  }
  if (isRefusal(first)) return first
  let current = first
  let cached: { readonly turn: Update; readonly next: typeof current } | undefined
  const stage = (turn: Update) => {
    if (cached?.turn.value === turn.value) return cached.next
    const saved = turn.kind === 'insertion' ? current.inserted(turn.value) : current.rewritten(turn)
    if (saved === undefined) return undefined
    const decorated = withRunning(saved, current.markings)
    if (isRefusal(decorated)) return undefined
    const next = open(decorated)
    if (isRefusal(next) || next.outline === undefined) return undefined
    cached = { turn, next }
    return next
  }
  const apply = (update: Update) => {
    const next = stage(update)
    if (next === undefined) throw Error('Cannot replay a checked PDF update')
    current = next
    cached = undefined
  }
  const source = () => current
  const replace = (next: typeof current) => {
    current = next
    cached = undefined
  }
  return {
    get review() {
      return {
        entries: current.source.reviews,
        marks: current.source.marks,
        figures: current.source.figures,
        supports: (value: ReviewChange) => stage({ kind: 'review', value }) !== undefined,
        apply: (value: ReviewChange) => apply({ kind: 'review', value }),
      }
    },
    get drawings() {
      return {
        entries: current.source.figures,
        pages: current.boxes,
        targets: current.source.targets,
        supports: (value: FigureEdit) => stage({ kind: 'drawing', value }) !== undefined,
        apply: (value: FigureEdit) => apply({ kind: 'drawing', value }),
      }
    },
    get marking() {
      return {
        entries: current.source.marks,
        targets: current.source.targets,
        glyphs: current.source.glyphs,
        supports: (value: MarkUpdate) => stage({ kind: 'markup', value }) !== undefined,
        apply: (value: MarkUpdate) => apply({ kind: 'markup', value }),
      }
    },
    get imported() {
      const state = current.imported()
      if (isRefusal(state) || state.limited) return undefined
      return {
        runs: state.runs,
        changes: state.changes,
        limited: state.limited,
        supportsRuns: (value: readonly RunUpdate[]) => stage({ kind: 'runs', value }) !== undefined,
        rewrite: (value: readonly RunUpdate[]) => apply({ kind: 'runs', value }),
      }
    },
    get placements() {
      return {
        ...current.source,
        supports: (value: PlacementUpdate) => stage({ kind: 'placement', value }) !== undefined,
        apply: (value: PlacementUpdate) => apply({ kind: 'placement', value }),
      }
    },
    get managed() {
      const { targets, slots, stories, images } = current.source
      return {
        targets,
        slots,
        stories,
        hasImages: (id: BoxUpdate['id']) => Array.from(images.values()).some((item) => item.target === id),
        supports: (value: BoxUpdate) => stage({ kind: 'story', value }) !== undefined,
        changeBox: (value: BoxUpdate) => apply({ kind: 'story', value }),
      }
    },
    arrangement: arrangementOf(source, open, replace),
    furniture: furnitureOf(source, open, replace),
    get layerSettings() {
      return {
        layers: current.reader.layers(),
        supports: (value: LayerUpdate) => stage({ kind: 'layer', value }) !== undefined,
        apply: (value: LayerUpdate) => apply({ kind: 'layer', value }),
      }
    },
    get regions() {
      return {
        ...current.regions,
        targets: current.source.targets,
        bounds: (id: NonNullable<RegionEdit['after']>['page']) => current.boxes.get(id),
        next: current.nextLink,
        supports: (value: RegionEdit) => stage({ kind: 'region', value }) !== undefined,
        apply: (value: RegionEdit) => apply({ kind: 'region', value }),
      }
    },
    get destinations() {
      return {
        targets: current.source.targets,
        links: current.targetIds,
        supports: (value: Retarget) => stage({ kind: 'link', value }) !== undefined,
        apply: (value: Retarget) => apply({ kind: 'link', value }),
      }
    },
    get bookmarks() {
      return current.outline === undefined
        ? undefined
        : {
            targets: current.source.targets,
            outline: current.outline,
            supports: (value: Replacement) => stage({ kind: 'outline', value }) !== undefined,
            apply: (value: Replacement) => apply({ kind: 'outline', value }),
          }
    },
    pageOrder: {
      get next() {
        return current.next
      },
      get targets() {
        return current.source.targets
      },
      supports: (value: PageUpdate) => stage({ kind: 'insertion', value }) !== undefined,
      apply: (value: PageUpdate) => apply({ kind: 'insertion', value }),
    },
    get reader() {
      return current.reader
    },
    checkpoint: () => {
      const before = current
      return () => {
        current = before
        cached = undefined
      }
    },
    copy: () => current.bytes.slice(),
    rotations: {
      current: (id) => {
        const image = current.source.images.get(id)
        return image === undefined ? undefined : (image.angle ?? 0)
      },
      fits: (value) => stage({ kind: 'rotation', value }) !== undefined,
      turn: (value) => apply({ kind: 'rotation', value }),
    },
  }
}
