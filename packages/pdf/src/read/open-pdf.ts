import type { ReviewChange } from '../model/annotation-review.ts'
import type { PdfWriter, Update } from '../model/pdf-writer.ts'
import type { ContentState } from '../model/content-commands.ts'
import type { IndexedPdfReader } from './pdf-reader.ts'
import { arrangementOf } from '../file/page-changes.ts'
import type { RunUpdate } from '../model/imported-run.ts'
import type { RegionEdit } from '../model/link-regions.ts'
import type { Retarget } from '../model/links.ts'
import type { PageUpdate } from '../model/page-insertion.ts'
import { isRefusal, type Refusal } from '@office/core'
import type { FontFace } from '@office/draw'
import type { PlacementUpdate } from '../model/placed-image.ts'
import type { BoxUpdate } from '../model/text-box.ts'
import type { LayerUpdate } from '../model/layers.ts'
import type { Replacement } from '../model/outline.ts'
import { withRunning } from '../file/running-content.ts'
import { furnitureOf } from '../file/running-draft.ts'
import type { Pdfium } from '../pdfium/engine.ts'
import { readWithPdfium } from '../pdfium/open.ts'
import { editWithPdfium } from '../pdfium/session.ts'
import type { MarkUpdate } from '../model/markup.ts'
import type { FigureEdit } from '../model/page-drawing.ts'
import { parsePdf } from './parse-pdf.ts'

export function openPdf(
  bytes: Uint8Array,
  face?: FontFace,
  bold?: FontFace,
  pdfium?: Pdfium,
): IndexedPdfReader | Refusal {
  const result = parsePdf(bytes, (raw) => openPdfSource(raw, face, bold), face, bold)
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
  const open = (raw: Uint8Array) => parsePdf(raw, (made) => openPdfSource(made, face, bold), face, bold)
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
