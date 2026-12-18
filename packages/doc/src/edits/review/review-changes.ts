import { defineEdit, isRefusal, refuse } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { changeSaid, trackedChanges } from '../../model/change-list.ts'
import { Making } from '../../model/making.ts'
import { At } from '../../model/targets.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { settledBlocks, type Judge } from '../../model/tracked.ts'
import { asSteps } from '../undo/put-back.ts'

export const reviewChanges = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'reviewChanges',
  says: 'Accepts or rejects tracked changes: all of them, those of one author, or some',
  input: z.strictObject({ changes: z.union([z.literal('all'), z.array(At).min(1).max(5_000)]).describe('"all", or "change 3" as a reading counts them, or places such as "paragraph 4", which means every change in them'), by: z.string().min(1).max(200).optional().describe('Only those of this author'), accept: z.boolean().describe('false rejects them') }),
  resolve: (doc, input, context) => {
    const all = trackedChanges(doc), picked = new Set<Element>(), making = new Making(doc, context)
    if (all.length === 0) return refuse('invalid', 'There are no tracked changes in this document')
    for (const said of input.changes === 'all' ? [] : input.changes) {
      const some = changeSaid(doc, all, said)
      if (isRefusal(some)) return some
      for (const c of some) picked.add(c.element)
    }
    const wanted = (input.changes === 'all' ? all : all.filter((c) => picked.has(c.element))).filter((c) => input.by === undefined || c.by === input.by), moves = new Set(wanted.filter((c) => c.kind === 'move-from' || c.kind === 'move-to').map((c) => `${c.by} ${c.when}`))
    const chosen = new Set([...wanted, ...all.filter((c) => (c.kind === 'move-from' || c.kind === 'move-to') && moves.has(`${c.by} ${c.when}`))].map((c) => c.element)), judge: Judge = (e) => (chosen.has(e) ? (input.accept ? 'accept' : 'reject') : undefined)
    if (chosen.size === 0) return refuse('invalid', input.by === undefined ? 'There are no tracked changes there' : `There are no changes by ${input.by} there`)
    return making.steps(doc.stories.flatMap((story) => {
      const before = story.blocks, after = elementsOf({ name: 'x', attributes: {}, children: settledBlocks(before, judge) })
      return stepsBetween(doc, before, after)
    }), chosen.size)
  },
  example: { changes: 'all', accept: true },
})
