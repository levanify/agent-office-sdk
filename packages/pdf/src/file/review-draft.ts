import { atLeast, isRefusal, refuse, type Context, type Refusal, type Role, type Prepared } from '@office/core'
import { replyAnnotation } from '../edits/markup/reply-annotation.ts'
import { reviewAnnotation } from '../edits/markup/review-annotation.ts'
import { reviewed, type ReviewState, type Reviews } from '../model/annotation-review.ts'
import type { DrawingState } from '../model/page-drawing.ts'
import type { MarkupState } from '../model/markup.ts'
import type { Sheet } from './page-tree.ts'
import type { PdfDraft, PdfCommentDraft } from './pdf-draft.ts'
import { writeReviews } from './review-objects.ts'

export const reviewEdits = Object.freeze([replyAnnotation, reviewAnnotation])
export function reviewDraft(
  initial: Reviews,
  pages: readonly Sheet[],
  marking: NonNullable<MarkupState['marking']>,
  drawings: NonNullable<DrawingState['drawings']>,
) {
  let entries = initial
  const review: NonNullable<ReviewState['review']> = {
    get entries() {
      return entries
    },
    get marks() {
      return marking.entries
    },
    get figures() {
      return drawings.entries
    },
    supports: ({ entry }) => marking.targets.includes(entry.target),
    apply: (change) => {
      entries = reviewed(entries, change)
    },
  }
  return {
    review,
    unchanged: () =>
      entries.size === initial.size &&
      [...entries.values()].every(
        ({ entry }) => JSON.stringify(entry) === JSON.stringify(initial.get(entry.id)?.entry),
      ),
    save: (bytes: Uint8Array | Refusal) => writeReviews(bytes, pages, initial, entries),
  }
}
export function reviewCommands(
  state: ReviewState,
  context: Context,
  current: () => number,
  apply: (ready: Prepared<ReviewState>, base: number, unchanged: boolean) => number | Refusal,
): Pick<PdfDraft, 'replyAnnotation' | 'reviewAnnotation'> {
  let last: string | undefined
  function send(command: typeof replyAnnotation | typeof reviewAnnotation, request: { readonly revision: number }) {
    const baseRevision = current(),
      key = JSON.stringify([command.name, request])
    if (request.revision + 1 === baseRevision && last === key) return baseRevision
    const ready = command.prepare(state, request, { ...context, baseRevision })
    if (isRefusal(ready)) return ready
    const result = apply(ready, baseRevision, false)
    if (result === baseRevision + 1) last = key
    return result
  }
  return {
    replyAnnotation: (input) => send(replyAnnotation, input),
    reviewAnnotation: (input) => send(reviewAnnotation, input),
  }
}
export function accessDraft(start: (context: Context) => PdfDraft | Refusal) {
  return {
    edit: (role: Role, context: Context) =>
      atLeast(role, reviewAnnotation.role)
        ? start(context)
        : refuse('not_allowed', 'Editing this PDF requires editor access'),
    comment: (role: Role, context: Context): PdfCommentDraft | Refusal => {
      if (!atLeast(role, replyAnnotation.role))
        return refuse('not_allowed', 'Replying to an annotation requires commenter access')
      const result = start(context)
      if (isRefusal(result)) return result
      const { replyAnnotation: reply, save, undo, redo, history, historyStep } = result
      return { replyAnnotation: reply, save, undo, redo, history, historyStep }
    },
  }
}
