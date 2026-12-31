import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Refusal, type Prepared, type Context } from '@office/core'
import { ink } from '../edits/markup/ink.ts'
import { stamp } from '../edits/markup/stamp.ts'
import { pageId } from '../model/outline.ts'
import { FigureEdit, updatedFigures, type DrawingState, type Figures } from '../model/page-drawing.ts'
import type { PdfDraft } from './pdf-draft.ts'
import type { Sheet } from './page-tree.ts'
import { writeDrawings } from './drawing-objects.ts'

export const drawingEdits = Object.freeze([ink, stamp])
export function drawingDraft(
  initial: Figures,
  pages: readonly Sheet[],
  targets: () => NonNullable<DrawingState['drawings']>['targets'],
) {
  let entries = initial
  const drawings: NonNullable<DrawingState['drawings']> = {
    get entries() {
      return entries
    },
    get targets() {
      return targets()
    },
    pages: new Map(pages.map((p) => [pageId(p.id), p])),
    supports: (change) => drawings.pages.has(change.target),
    apply: (change) => {
      entries = updatedFigures(entries, change)
    },
  }
  return {
    drawings,
    unchanged: () =>
      entries.size === initial.size &&
      [...entries.values()].every(
        ({ figure }) => JSON.stringify(initial.get(figure.id)?.figure) === JSON.stringify(figure),
      ),
    save: (bytes: Uint8Array | Refusal) => writeDrawings(bytes, pages, initial, entries),
  }
}
export function drawingCommands(
  state: DrawingState,
  context: Context,
  current: () => number,
  apply: (ready: Prepared<DrawingState>, revision: number, unchanged: boolean) => number | Refusal,
): Pick<PdfDraft, 'ink' | 'stamp'> {
  let latest: string | undefined
  const send = (command: typeof ink | typeof stamp, input: { readonly revision: number }) => {
    const key = JSON.stringify([command.name, input]),
      baseRevision = current()
    if (input.revision + 1 === baseRevision && latest === key) return baseRevision
    const ready = command.prepare(state, input, { ...context, baseRevision })
    if (isRefusal(ready)) return ready
    const parsed = readAs(FigureEdit, ready.recorded)
    if (Result.isFailure(parsed)) return refuse('invalid', 'Cannot read the prepared PDF drawing')
    const result = apply(
      ready,
      baseRevision,
      JSON.stringify(parsed.success.before) === JSON.stringify(parsed.success.after),
    )
    if (result === baseRevision + 1) latest = key
    return result
  }
  return { ink: (request) => send(ink, request), stamp: (request) => send(stamp, request) }
}
