import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { linksReplaced } from '../../model/cited-again.ts'
import { runsFor } from '../../model/content-blocks.ts'
import { RunInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { joinedRuns } from '../../model/inline-tree.ts'
import { Making } from '../../model/making.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { At, stretchAt, textAt, TextPart } from '../../model/targets.ts'
import { cleanText, lookAt } from '../../model/text-changes.ts'
import { rewritten, spreadOver, stepsBetween } from '../../model/text-steps.ts'
import { idOf } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const setText = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'setText',
  says: 'Replaces the text of a paragraph, a table cell or a footnote, or a part of it. The new text looks like what it replaces. A new line begins a paragraph. Runs can carry their own look, or a linked number',
  input: z.strictObject({ at: At, text: z.union([z.string().max(1_000_000), z.array(RunInput).min(1).max(2_000)]), part: TextPart.optional(), linksMayGo: z.boolean().optional() }),
  resolve: (doc, input, context) => {
    const place = textAt(doc, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchAt(place, input.part), making = new Making(doc, context, doc.storyOf(place.id)?.path)
    if (isRefusal(stretch)) return stretch
    const plain = typeof input.text === 'string' ? cleanText(input.text) : ''
    let after = rewritten(doc, place.paragraphs, stretch, plain, making.block)
    if (typeof input.text !== 'string') {
      const [start] = spreadOver(doc, place.paragraphs, stretch), old = place.paragraphs[start?.index ?? 0] ?? place.paragraphs[0], id = idOf(old)
      if (start === undefined || id === undefined) return refuse('invalid', 'There is no place for that text')
      if (input.text.some((r) => 'text' in r && r.text.includes('\n'))) return refuse('invalid', 'Runs stay in one paragraph. Use insertBlocks for more paragraphs')
      const runs = runsFor(making, input.text, lookAt(old, start.from, stretch.to > stretch.from), id)
      if (isRefusal(runs)) return runs
      after = after.map((p) => (idOf(p) === id ? joinedRuns(putAt(p, start.from, runs)) : p))
    }
    const lost = linksReplaced(doc, { before: place.paragraphs, after, linksMayGo: input.linksMayGo, later: context.later })
    return isRefusal(lost) ? lost : making.steps([...stepsBetween(doc, place.paragraphs, after), ...lost])
  },
  example: { at: 'paragraph 1', text: 'Revenue grew 12% in the third quarter' },
})
