import { WidgetCommand } from '../model/widget-design.ts'
import { FillCommand } from '../model/form-field.ts'
import { BatesCommand } from '../model/bates.ts'
import { WatermarkCommand } from '../model/watermark.ts'
import { FurnitureCommand } from '../model/page-furniture.ts'
import { ArrangementCommand } from '../model/page-arrangement.ts'
import type { PlannedPages } from './inserted-pages.ts'
import { insertPage } from '../edits/pages/insert-page.ts'
import { PageCommand, type PageUpdate } from '../model/page-insertion.ts'
import { imageRotation } from '../edits/images/image-rotation.ts'
import { RotationCommand, type ImageTurn, type RotationState } from '../model/image-turn.ts'
import type { ImageId } from '../model/placed-image.ts'
import { oneBy, taking, readAs, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { setLinkTarget } from '../edits/links/set-link-target.ts'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { LinkCommand, type LinkId, type LinkWriter, type Retarget } from '../model/links.ts'
import { Bookmarks, same, type OutlineWriter, type Replacement } from '../model/outline.ts'

const command = oneBy('edit', [
  taking({ edit: Schema.Literal('setBookmarks'), entries: Bookmarks }),
  LinkCommand,
  PageCommand,
  RotationCommand,
])
const mixed = Schema.Union([
  command,
  ArrangementCommand,
  FurnitureCommand,
  WatermarkCommand,
  BatesCommand,
  FillCommand,
  WidgetCommand,
])
export type PdfEdit = Readonly<typeof mixed.Encoded>
export const pdfBatch = Schema.Array(mixed).check(Schema.isMinLength(1), Schema.isMaxLength(1000))
const commands = Schema.Array(command).check(Schema.isMinLength(1), Schema.isMaxLength(1000))
type Navigation = { readonly pageOrder: PlannedPages } & LinkWriter & OutlineWriter & RotationState

export interface NavigationBatch {
  readonly edit: 'batch'
  readonly insertion?: string
  readonly unchanged: boolean
  readonly run: (state: Navigation) => NavigationBatch
}

function exchange(
  outline: Replacement | undefined,
  links: readonly Retarget[],
  turns: readonly ImageTurn[],
  pages: readonly PageUpdate[],
): NavigationBatch {
  return {
    edit: 'batch',
    unchanged: pages.length === 0 && outline === undefined && links.length === 0 && turns.length === 0,
    run(state) {
      for (const page of pages) state.pageOrder.apply(page)
      if (outline !== undefined) state.replace(outline.after)
      for (const { id, after } of links) state.repoint(id, after)
      for (const turn of turns) state.rotations?.turn(turn)
      return exchange(
        outline === undefined ? undefined : { before: outline.after, after: outline.before },
        links.map(({ id, before, after }) => ({ id, before: after, after: before })),
        turns.map(({ id, before, after }) => ({ id, before: after, after: before })),
        pages.map((page) => ({ ...page, append: !page.append })).reverse(),
      )
    },
  }
}

export function navigationBatch(
  state: Navigation,
  base: number,
  edits: readonly PdfEdit[],
  context: Context,
  previous: string | undefined,
): NavigationBatch | Refusal {
  if (!Number.isSafeInteger(base) || base < 0) return refuse('invalid', 'Supply a nonnegative revision number')
  const parsed = readAs(commands, edits)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Supply one through 1,000 valid PDF edits')
  const insertion = parsed.success.some((item) => item.edit === 'insertPage')
    ? JSON.stringify(parsed.success)
    : undefined
  if (insertion !== undefined && previous === insertion) return exchange(undefined, [], [], [])
  const links = new Map(state.links),
    touched = new Set<LinkId>()
  let outline = state.outline
  const turns = new Map<ImageId, ImageTurn>()
  const { rotations } = state
  const pageOrder = state.pageOrder.fork()
  const staged: Navigation = {
    ...(rotations === undefined
      ? {}
      : {
          rotations: {
            current: (id: ImageId) => turns.get(id)?.after ?? rotations.current(id),
            fits: rotations.fits,
            turn: (change: ImageTurn) =>
              turns.set(change.id, { ...change, before: turns.get(change.id)?.before ?? change.before }),
          },
        }),
    pageOrder,
    get targets() {
      return pageOrder.targets
    },
    links,
    get outline() {
      return outline
    },
    replace(value) {
      outline = value
    },
    repoint(id, target) {
      touched.add(id)
      links.set(id, target)
    },
  }
  for (const change of parsed.success) {
    const ready =
      change.edit === 'setBookmarks'
        ? setBookmarks.prepare(staged, change.entries, context)
        : change.edit === 'insertPage'
          ? insertPage.prepare(staged, { after: change.after, size: change.size, rotation: change.rotation }, context)
          : change.edit === 'imageRotation'
            ? imageRotation.prepare(
                staged,
                { object: change.object, angle: change.angle, origin: change.origin },
                context,
              )
            : setLinkTarget.prepare(staged, { id: change.id, target: change.target }, context)
    if (isRefusal(ready)) return ready
    const applied = ready.run(staged)
    if (isRefusal(applied)) return applied
  }
  const changed: Retarget[] = []
  for (const id of touched) {
    const before = state.links.get(id),
      after = links.get(id)
    if (before === undefined || after === undefined) throw new Error('Missing resolved PDF link')
    if (before !== after) changed.push({ id, before, after })
  }
  const replacement = same(state.outline, outline) ? undefined : { before: state.outline, after: outline }
  const batch = exchange(
    replacement,
    changed,
    [...turns.values()].filter((t) => t.before !== t.after),
    pageOrder.changes.slice(state.pageOrder.changes.length),
  )
  return insertion === undefined ? batch : { ...batch, insertion }
}
