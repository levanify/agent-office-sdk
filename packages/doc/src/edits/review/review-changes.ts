import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { changeSaid, trackedChanges, type ChangeThere } from '../../model/change-list.ts'
import { Making } from '../../model/making.ts'
import { At } from '../../model/targets.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { withoutMoves } from '../../model/tracked-moves.ts'
import { settledBlocks, type Judge } from '../../model/tracked.ts'
import { asSteps } from '../undo/put-back.ts'

const moveOf = ({ kind, move, by, when }: ChangeThere): string | undefined =>
  kind !== 'move-from' && kind !== 'move-to' ? undefined : move === undefined ? `by ${by} ${when}` : `named ${move}`
export const reviewChanges = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'reviewChanges',
  says: 'Accepts or rejects tracked changes: all of them, those of one author, or some',
  input: taking({
    changes: Schema.Union([
      Schema.Literal('all'),
      Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(5_000)),
    ]).annotate({
      description:
        '"all", or "change 3" as a reading counts them, or places such as "paragraph 4", which means every change in them',
    }),
    by: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
        description: 'Only those of this author',
      }),
    ),
    accept: Schema.Boolean.annotate({ description: 'false rejects them' }),
  }),
  resolve: (doc, input, context) => {
    const all = trackedChanges(doc),
      picked = new Set<Element>(),
      making = new Making(doc, context)
    if (all.length === 0) return refuse('invalid', 'There are no tracked changes in this document')
    for (const said of input.changes === 'all' ? [] : input.changes) {
      const some = changeSaid(doc, all, said)
      if (isRefusal(some)) return some
      for (const c of some) {
        if (picked.has(c.element)) return refuse('invalid', `Change ${c.number} is named twice`)
        picked.add(c.element)
      }
    }
    const wanted = (input.changes === 'all' ? all : all.filter((c) => picked.has(c.element))).filter(
        (c) => input.by === undefined || c.by === input.by,
      ),
      moves = new Set(wanted.flatMap((c) => moveOf(c) ?? []))
    const chosen = new Set([...wanted, ...all.filter((c) => moves.has(moveOf(c) ?? ''))].map((c) => c.element)),
      judge: Judge = (e) => (chosen.has(e) ? (input.accept ? 'accept' : 'reject') : undefined)
    if (chosen.size === 0)
      return refuse(
        'invalid',
        input.by === undefined ? 'There are no tracked changes there' : `There are no changes by ${input.by} there`,
      )
    const ended = new Set(all.flatMap((c) => (c.move !== undefined && moves.has(moveOf(c) ?? '') ? [c.move] : [])))
    return making.alsoInContents(
      doc.stories.flatMap((story) => {
        const before = story.blocks,
          after = elementsOf({ name: 'x', attributes: {}, children: withoutMoves(settledBlocks(before, judge), ended) })
        return stepsBetween(doc, before, after)
      }),
      chosen.size,
    )
  },
  example: { changes: 'all', accept: true },
})
