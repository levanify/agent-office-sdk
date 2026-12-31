import { Result, Schema } from 'effect'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import type { ReviewChange } from '../model/annotation-review.ts'
import {
  RegionEdit,
  SavedRegion,
  type Anchor,
  type PdfLink,
  type RegionData,
  Anchor as AnchorName,
} from '../model/link-regions.ts'
import { LinkId, type Retarget } from '../model/links.ts'
import type { MarkUpdate } from '../model/markup.ts'
import { destinations, pageId, type Replacement } from '../model/outline.ts'
import type { PagePatch, Transition } from '../model/page-arrangement.ts'
import type { ContentState } from '../model/content-commands.ts'
import type { FigureEdit } from '../model/page-drawing.ts'
import type { PageUpdate } from '../model/page-insertion.ts'
import type { PdfWriter } from '../model/pdf-writer.ts'
import { validateDesign } from '../model/widget-design.ts'
import type { IndexedPdfReader } from '../read/pdf-reader.ts'
import type { Pdfium } from './engine.ts'
import { designed, filled } from './forms.ts'
import { outlined, regionChange, retargeted } from './link-edits.ts'
import { figureChange, markChange, markedGlyphs, reviewChange } from './mark-edits.ts'
import { changeContent } from './content-edits.ts'
import { shown } from './matrices.ts'
import { readWithPdfium, type PdfiumFile } from './open.ts'
import { insertion, pageChange, type Change } from './page-edits.ts'
import { allows, permissionFor, type Permission } from './permissions.ts'
import { steadySave } from './steady-save.ts'
import { difference, inverseOf, patched, storedObjects, withOneTarget } from './stored-objects.ts'

export interface PdfiumSource extends PdfWriter, ContentState {
  readonly reader: IndexedPdfReader
  readonly checkpoint: () => () => void
  readonly copy: () => Uint8Array
}
type Step = Transition | PageUpdate | MarkUpdate | FigureEdit | ReviewChange | RegionEdit | Retarget | Replacement

const cannot = () => refuse('unsupported', 'This change cannot be made to this PDF')

function savedRegion(targets: PdfiumFile['targets'], { page, region, destination }: PdfLink): SavedRegion | undefined {
  return Result.getOrUndefined(
    readAs(SavedRegion, {
      page: targets[page - 1],
      region: {
        left: Math.floor(region.left),
        bottom: Math.floor(region.bottom),
        right: Math.ceil(region.right),
        top: Math.ceil(region.top),
      },
      destination:
        destination.kind === 'page'
          ? { kind: 'page', target: targets[destination.page - 1] }
          : destination.kind === 'named'
            ? { kind: 'named', name: destination.name }
            : destination,
    }),
  )
}

function regionsOf({ reader, targets, names }: PdfiumFile): RegionData {
  const known = new Map<Anchor, SavedRegion['page']>()
  for (const [name, page] of names()) {
    const anchor = readAs(AnchorName, name)
    const target = targets[page - 1]
    if (Result.isSuccess(anchor) && target !== undefined) known.set(anchor.success, target)
  }
  return {
    names: known,
    entries: new Map(
      reader.pdfLinks().flatMap((link) => {
        const saved = savedRegion(targets, link)
        return saved === undefined ? [] : [[link.id, saved] as const]
      }),
    ),
  }
}

export function editWithPdfium(pdfium: Pdfium, original: Uint8Array): PdfiumSource | Refusal {
  const opened = readWithPdfium(pdfium, original)
  if (isRefusal(opened)) return opened
  const granted = pdfium.calls.FPDF_GetDocPermissions(opened.document())
  const save = steadySave(pdfium, opened.document())
  let current = opened
  let isPlain = false
  let staged: { readonly step: Step; readonly next: PdfiumFile } | undefined
  const file = (): PdfiumFile => {
    if (isPlain) return current
    const bytes = pdfium.changed(current.bytes, () => true)
    const next = bytes === undefined ? undefined : readWithPdfium(pdfium, bytes)
    if (next === undefined || isRefusal(next)) return current
    isPlain = true
    current = next
    return next
  }
  const opening = (bytes: Uint8Array | Refusal | undefined): PdfiumFile | Refusal =>
    bytes === undefined ? cannot() : isRefusal(bytes) ? bytes : readWithPdfium(pdfium, bytes)
  const changed = (change: Change | Refusal | undefined): PdfiumFile | Refusal => {
    if (change === undefined) return cannot()
    return isRefusal(change) ? change : opening(save(file().bytes, change))
  }
  const relinked = (change: Change | Refusal | undefined): PdfiumFile | Refusal => {
    if (change === undefined) return cannot()
    if (isRefusal(change)) return change
    const bytes = save(file().bytes, change)
    return opening(bytes === undefined ? undefined : save(withOneTarget(bytes), () => true))
  }
  const stage = (step: Step, permission: Permission, make: () => PdfiumFile | Refusal): PdfiumFile | Refusal => {
    if (!allows(granted, permission))
      return refuse('unsupported', 'The author of this PDF protected it against this change')
    if (staged?.step === step) return staged.next
    const next = make()
    if (!isRefusal(next)) staged = { step, next }
    return next
  }
  const commit = (next: PdfiumFile | Refusal): void => {
    if (isRefusal(next)) throw Error(next.message)
    current = next
    staged = undefined
  }
  const pair = <T extends Step>(permission: Permission, change: (step: T) => Change | undefined, finish = changed) => {
    const make = (step: T) => stage(step, permission, () => finish(change(step)))
    return {
      supports: (step: T): boolean => !isRefusal(make(step)),
      apply: (step: T): void => commit(make(step)),
    }
  }
  const arranged = (step: Transition): PdfiumFile | Refusal =>
    stage(step, permissionFor(step), () => {
      const { bytes, pages, document, annotations, reader } = file()
      if ('parts' in step) return opening(patched(bytes, step))
      if ('edits' in step) {
        let problem: Refusal | undefined
        const next = changed((doc) => {
          problem = changeContent(pdfium, doc, pages, step)
          return problem === undefined
        })
        return problem ?? next
      }
      if ('fieldId' in step) return changed(filled(pdfium, annotations().widgets, step))
      if ('widgets' in step) return validateDesign(reader.fields(), step) ?? changed(designed(pdfium, pages, step))
      const make = 'redirect' in step ? relinked : changed
      return make(pageChange(pdfium, document(), pages, step))
    })
  const nextNumber = (): number => storedObjects(file().bytes).size
  const marks = pair('mark', (step: MarkUpdate) => {
    const { pages, glyphs } = file()
    return markChange(pdfium, pages, step, markedGlyphs(glyphs(step.mark.target) ?? [], step.mark))
  })
  const figures = pair('mark', (step: FigureEdit) => figureChange(pdfium, file().pages, step))
  const reviews = pair('mark', (step: ReviewChange) => reviewChange(pdfium, file().pages, step))
  const regions = pair(
    'content',
    (step: RegionEdit) => regionChange(pdfium, file().pages, regionsOf(file()).names, step),
    relinked,
  )
  const targets = pair('content', (step: Retarget) => retargeted(pdfium, file().pages, step), relinked)
  const outline = pair('arrange', (step: Replacement) => outlined(pdfium, file().pages, step.after))
  const insertions = pair('arrange', (step: PageUpdate) => insertion(pdfium, file().pages, step))
  return {
    get reader() {
      return current.reader
    },
    copy: () => current.bytes.slice(),
    checkpoint: () => {
      const before = { current, isPlain }
      return () => {
        ;({ current, isPlain } = before)
        staged = undefined
      }
    },
    arrangement: {
      fields: () => file().reader.fields(),
      pages: () => file().reader.pageIndex(),
      check: (step) => {
        const next = arranged(step)
        return isRefusal(next) ? next : undefined
      },
      apply: (step): PagePatch => {
        const before = file().bytes
        const next = arranged(step)
        commit(next)
        return 'parts' in step ? inverseOf(step) : difference(current.bytes, before)
      },
    },
    content: {
      read: (page) => file().content(page - 1),
      view: (page) => {
        const sheet = file().pages[page - 1]
        return sheet === undefined ? undefined : shown(sheet)
      },
    },
    get pageOrder() {
      return {
        ...insertions,
        targets: file().targets,
        get next() {
          return pageId(nextNumber() + ' 0 R')
        },
      }
    },
    get marking() {
      return {
        ...marks,
        targets: file().targets,
        entries: file().annotations().marks,
        glyphs: (target: MarkUpdate['mark']['target']) =>
          file().glyphs(target) ?? refuse('unsupported', 'Search the saved page before marking it'),
      }
    },
    get drawings() {
      const { targets: ids, pages, annotations } = file()
      return {
        ...figures,
        targets: ids,
        entries: annotations().figures,
        pages: new Map(ids.flatMap((id, i) => (pages[i] === undefined ? [] : [[id, pages[i]] as const]))),
      }
    },
    get review() {
      const { marks: entries, figures: drawn, reviews: said } = file().annotations()
      return { ...reviews, entries: said, marks: entries, figures: drawn }
    },
    get regions() {
      const { targets: ids, pages } = file()
      return {
        ...regions,
        ...regionsOf(file()),
        targets: ids,
        bounds: (id: SavedRegion['page']) => pages[ids.indexOf(id)],
        get next() {
          return Schema.decodeUnknownSync(LinkId)(`l_${nextNumber()}g0R`)
        },
      }
    },
    get destinations() {
      const { targets: ids, reader } = file()
      return {
        ...targets,
        targets: ids,
        links: new Map(
          reader.links().flatMap(({ id, target }) => {
            const page = ids[target - 1]
            return page === undefined ? [] : [[id, page] as const]
          }),
        ),
      }
    },
    get bookmarks() {
      const { targets: ids, outline: read } = file()
      const entries = destinations(ids, read())
      return entries === undefined ? undefined : { ...outline, targets: ids, outline: entries }
    },
  }
}
