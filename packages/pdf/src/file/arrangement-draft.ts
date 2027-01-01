import { formField } from '../edits/forms/form-field.ts'
import { DesignField } from '../model/widget-design.ts'
import { fill } from '../edits/forms/fill.ts'
import { Fill } from '../model/form-field.ts'
import { bates } from '../edits/pages/bates.ts'
import { Bates } from '../model/bates.ts'
import { watermark } from '../edits/pages/watermark.ts'
import { Watermark } from '../model/watermark.ts'
import { pageFurniture } from '../edits/pages/page-furniture.ts'
import { PageFurniture, type FurnitureState } from '../model/page-furniture.ts'
import { pageBoxes } from '../edits/pages/page-boxes.ts'
import { InsertPage, type PageState } from '../model/page-insertion.ts'
import type { RotationState } from '../model/image-turn.ts'
import type { OutlineState } from '../model/outline.ts'
import type { LinkState } from '../model/links.ts'
import { insertPage } from '../edits/pages/insert-page.ts'
import { imageRotation } from '../edits/images/image-rotation.ts'
import { setBookmarks } from '../edits/collaboration/set-bookmarks.ts'
import { setLinkTarget } from '../edits/collaboration/set-link-target.ts'
import { pdfBatch } from './navigation-batch.ts'
import { Result } from 'effect'
import { readAs, ChangeId, isRefusal, refuse, type Context, type Refusal, type Prepared } from '@office/core'
import {
  PageBoxes,
  DeletePages,
  MovePages,
  RotatePages,
  invalid,
  stale,
  type ArrangementState,
  type Arrangement,
} from '../model/page-arrangement.ts'
import { rotatePages } from '../edits/pages/rotate-pages.ts'
import { movePages } from '../edits/pages/move-pages.ts'
import { deletePages } from '../edits/pages/delete-pages.ts'
import type { Edition, PdfDraft } from './pdf-draft.ts'
import { HistoryStep, type PdfChange } from '../model/history.ts'

type Working = FurnitureState & ArrangementState & RotationState & PageState & OutlineState & LinkState
type Action = (typeof pdfBatch.Type)[number]
function prepare(
  state: Working,
  command: Action,
  context: Context & { readonly baseRevision: number },
): Prepared<Working> | Refusal {
  const revision = context.baseRevision
  switch (command.edit) {
    case 'setBookmarks':
      return setBookmarks.prepare(state, { entries: command.entries, revision }, context)
    case 'setLinkTarget':
      return setLinkTarget.prepare(state, { id: command.id, target: command.target, revision }, context)
    case 'insertPage':
      return insertPage.prepare(
        state,
        { after: command.after, size: command.size, rotation: command.rotation },
        context,
      )
    case 'imageRotation':
      return imageRotation.prepare(
        state,
        { object: command.object, angle: command.angle, origin: command.origin },
        context,
      )
    case 'formField': {
      const { edit: _edit, ...input } = command
      return formField.prepare(state, input, context)
    }
    case 'fill':
      return fill.prepare(state, { fieldId: command.fieldId, value: command.value }, context)
    case 'bates':
      return bates.prepare(
        state,
        { pages: command.pages, prefix: command.prefix, start: command.start, padding: command.padding },
        context,
      )
    case 'watermark':
      return watermark.prepare(
        state,
        { pages: command.pages, asset: command.asset, layer: command.layer, opacity: command.opacity },
        context,
      )
    case 'pageFurniture':
      return pageFurniture.prepare(
        state,
        { pages: command.pages, header: command.header, footer: command.footer, number: command.number },
        context,
      )
    case 'pageBoxes':
      return pageBoxes.prepare(
        state,
        { ids: command.ids, media: command.media, crop: command.crop, scale: command.scale },
        context,
      )
    case 'rotatePages':
      return rotatePages.prepare(state, { ids: command.ids, angle: command.angle }, context)
    case 'movePages':
      return movePages.prepare(state, { ids: command.ids, before: command.before }, context)
    case 'deletePages':
      return deletePages.prepare(state, { ids: command.ids, destinationPolicy: command.destinationPolicy }, context)
  }
}
interface Change {
  readonly summary: PdfChange
  readonly previous?: Edition
  readonly next?: Edition
}
export function arrangementDraft(
  initial: Edition | Refusal,
  context: Context,
  source: (bytes: Uint8Array) => (Working & { readonly copy: () => Uint8Array }) | Refusal,
  open: (bytes: Uint8Array) => Edition | Refusal,
): PdfDraft | Refusal {
  if (isRefusal(initial)) return initial
  let current: Edition = initial
  const past: Change[] = [],
    future: Change[] = []
  let last: string | undefined
  let lastStep: HistoryStep | undefined
  function added(change: Change) {
    past.push(change)
    future.length = 0
    last = undefined
    lastStep = undefined
  }
  function ordinary(apply: () => number | Refusal) {
    const before = current.history().revision
    const result = apply()
    if (!isRefusal(result) && result > before) {
      const summary = current.history().undo
      if (summary === null) throw Error('Missing PDF draft history')
      added({ summary })
    }
    return result
  }
  function change(
    op:
      | 'formField'
      | 'fill'
      | 'bates'
      | 'watermark'
      | 'insertPage'
      | 'pageFurniture'
      | 'pageBoxes'
      | 'rotatePages'
      | 'movePages'
      | 'deletePages',
    request: DesignField | Fill | Bates | Watermark | Arrangement | PageFurniture | InsertPage,
  ) {
    const schema = {
      insertPage: InsertPage,
      formField: DesignField,
      fill: Fill,
      bates: Bates,
      watermark: Watermark,
      pageFurniture: PageFurniture,
      pageBoxes: PageBoxes,
      rotatePages: RotatePages,
      movePages: MovePages,
      deletePages: DeletePages,
    }[op]
    const input = readAs(schema, request)
    if (Result.isFailure(input)) return invalid()
    const { revision: base, ...command } = input.success
    const parsed = readAs(pdfBatch, [{ edit: op, ...command }])
    return Result.isSuccess(parsed) ? stage(base, op, parsed.success) : invalid()
  }
  function stage(base: number, op: string, edits: readonly Action[]) {
    const key = JSON.stringify([op, base, edits])
    const revision = current.history().revision
    if (base + 1 === revision && key === last) return revision
    if (base !== revision) return stale()
    const prior = current.save()
    if (isRefusal(prior)) return prior
    const state = source(prior)
    if (isRefusal(state)) return state
    const scoped = { ...context, baseRevision: base }
    for (const edit of edits) {
      const ready = prepare(state, edit, scoped)
      if (isRefusal(ready)) return ready
      const done = ready.run(state)
      if (isRefusal(done)) return done
    }
    const bytes = state.copy()
    if (bytes.length === prior.length && bytes.every((n, i) => prior[i] === n)) return revision
    const next = open(bytes)
    if (isRefusal(next)) return next
    const id = readAs(ChangeId, 'h_' + context.ids.next())
    if (Result.isFailure(id)) return invalid()
    next.advance(revision + 1)
    added({ summary: Object.freeze({ change: id.success, edit: op }), previous: current, next })
    current = next
    last = key
    return revision + 1
  }
  function travel(direction: HistoryStep['direction'], step?: HistoryStep) {
    const revision = current.history().revision
    if (step !== undefined && step.revision !== revision)
      return lastStep?.revision === step.revision && lastStep.change === step.change && lastStep.direction === direction
        ? revision
        : stale()
    const undo = direction === 'undo',
      from = undo ? past : future,
      to = undo ? future : past
    const entry = from.at(-1)
    if (entry === undefined) return refuse('invalid', 'There is no such change')
    if (step !== undefined && step.change !== entry.summary.change) return stale()
    const edition = undo ? entry.previous : entry.next
    if (edition === undefined) {
      const result = undo ? current.undo() : current.redo()
      if (isRefusal(result)) return result
    } else {
      current = edition
      current.advance(revision + 1)
    }
    from.pop()
    to.push(entry)
    last = undefined
    lastStep = { direction, revision, change: entry.summary.change }
    return revision + 1
  }
  return {
    formField: (req) => change('formField', req),
    fill: (req) => change('fill', req),
    bates: (req) => change('bates', req),
    watermark: (req) => change('watermark', req),
    pageFurniture: (req) => change('pageFurniture', req),
    pageBoxes: (req) => change('pageBoxes', req),
    rotatePages: (req) => change('rotatePages', req),
    movePages: (req) => change('movePages', req),
    deletePages: (req) => change('deletePages', req),
    history: () => ({
      revision: current.history().revision,
      undo: past.at(-1)?.summary ?? null,
      redo: future.at(-1)?.summary ?? null,
    }),
    historyStep: (request) => {
      const parsed = readAs(HistoryStep, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose undo or redo with a change identity and revision')
      return travel(parsed.success.direction, parsed.success)
    },
    undo: () => travel('undo'),
    redo: () => travel('redo'),
    save: () => current.save(),
    editAt: (base, edits) => {
      const result = readAs(pdfBatch, edits)
      if (Result.isFailure(result) || !Number.isSafeInteger(base) || base < 0)
        return refuse('invalid', 'Supply one through 1,000 valid PDF edits and a nonnegative revision')
      if (
        !result.success.some(
          (item) =>
            'ids' in item ||
            item.edit === 'formField' ||
            item.edit === 'fill' ||
            item.edit === 'bates' ||
            item.edit === 'watermark' ||
            item.edit === 'pageFurniture' ||
            (current.running === true && item.edit === 'insertPage'),
        )
      )
        return ordinary(() => current.editAt(base, edits))
      return stage(base, 'batch', result.success)
    },
    get editableTextLimited() {
      return current.editableTextLimited
    },
    editableText: () => current.editableText(),
    textBoxes: () => current.textBoxes(),
    images: () => current.images(),
    pdfLinks: () => current.pdfLinks(),
    links: () => current.links(),
    bookmarks: () => current.bookmarks(),
    layers: () => current.layers(),
    previewReplace: (req) => current.previewReplace(req),
    setPdfLink: (req) => ordinary(() => current.setPdfLink(req)),
    insertPage: (req) =>
      current.running === true ? change('insertPage', req) : ordinary(() => current.insertPage(req)),
    replyAnnotation: (req) => ordinary(() => current.replyAnnotation(req)),
    reviewAnnotation: (req) => ordinary(() => current.reviewAnnotation(req)),
    ink: (req) => ordinary(() => current.ink(req)),
    stamp: (req) => ordinary(() => current.stamp(req)),
    highlight: (req) => ordinary(() => current.highlight(req)),
    underline: (req) => ordinary(() => current.underline(req)),
    strike: (req) => ordinary(() => current.strike(req)),
    imageCrop: (req) => ordinary(() => current.imageCrop(req)),
    imageOrder: (req) => ordinary(() => current.imageOrder(req)),
    imageRotation: (req) => ordinary(() => current.imageRotation(req)),
    insertImage: (req) => ordinary(() => current.insertImage(req)),
    setImageBounds: (req) => ordinary(() => current.setImageBounds(req)),
    replaceText: (req) => ordinary(() => current.replaceText(req)),
    editText: (req) => ordinary(() => current.editText(req)),
    setTextBounds: (req) => ordinary(() => current.setTextBounds(req)),
    setTextStyle: (req) => ordinary(() => current.setTextStyle(req)),
    setTextBox: (req) => ordinary(() => current.setTextBox(req)),
    setLayer: (req) => ordinary(() => current.setLayer(req)),
    setLinkTarget: (req) => ordinary(() => current.setLinkTarget(req)),
    setBookmarks: (req) => ordinary(() => current.setBookmarks(req)),
  }
}
