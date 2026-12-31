import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { linksReplaced } from '../../model/cited-again.ts'
import { CodeSample, codeParagraph } from '../../model/code-sample.ts'
import { runsFor } from '../../model/content-blocks.ts'
import { RunInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { joinedRuns } from '../../model/inline-tree.ts'
import { Making } from '../../model/making.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { At, stretchAt, textAt, TextPart } from '../../model/targets.ts'
import { cleanText, lookAt } from '../../model/text-changes.ts'
import { rewritten, spreadOver, stepsBetween } from '../../model/text-steps.ts'
import { trackedText } from '../../model/tracked-text.ts'
import { idOf } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const setText = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setText',
  says: 'Replaces the text of a paragraph, a table cell or a footnote, or a part of it, and keeps the look. A new line begins a paragraph. tracked suggests a plain text change for review. Runs can carry their own look, or a linked number',
  input: taking({
    at: At,
    text: Schema.Union([
      Schema.String.check(Schema.isMaxLength(1_000_000)),
      Schema.Array(RunInput).check(Schema.isMinLength(1), Schema.isMaxLength(2_000)),
      CodeSample,
    ]),
    part: Schema.optional(TextPart),
    tracked: Schema.optional(
      Schema.Boolean.annotate({
        description:
          'Record an insertion, deletion or replacement in one paragraph with the current author. Use reviewChanges to accept or reject it',
      }),
    ),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (doc, input, context) => {
    const place = textAt(doc, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchAt(place, input.part),
      making = new Making(doc, context, doc.storyOf(place.id)?.path)
    if (isRefusal(stretch)) return stretch
    if (typeof input.text !== 'string' && 'source' in input.text) {
      if (input.part !== undefined || input.tracked === true)
        return refuse('invalid', 'Format a whole source sample outside tracked edits')
      const changed = codeParagraph(doc, place, input.text, making.theme)
      return isRefusal(changed) ? changed : making.steps(stepsBetween(doc, place.paragraphs, [changed]))
    }
    const plain = typeof input.text === 'string' ? cleanText(input.text) : ''
    if (input.tracked === true) {
      const [part, more] = spreadOver(doc, place.paragraphs, stretch),
        p = place.paragraphs[part?.index ?? 0]
      if (typeof input.text !== 'string' || part === undefined || more !== undefined || p === undefined)
        return refuse('invalid', 'Track plain text in one paragraph at a time')
      const changed = trackedText(p, part, plain, context)
      if (isRefusal(changed)) return changed
      const lost = linksReplaced(doc, { before: [p], after: [changed], linksMayGo: false, later: context.later })
      return isRefusal(lost) ? lost : making.steps([...stepsBetween(doc, [p], [changed]), ...lost])
    }
    let after = rewritten(doc, place.paragraphs, stretch, plain, making.block)
    if (typeof input.text !== 'string') {
      const [start] = spreadOver(doc, place.paragraphs, stretch),
        old = place.paragraphs[start?.index ?? 0] ?? place.paragraphs[0],
        id = idOf(old)
      if (start === undefined || id === undefined) return refuse('invalid', 'There is no place for that text')
      if (input.text.some((r) => 'text' in r && r.text.includes('\n')))
        return refuse('invalid', 'Runs stay in one paragraph. Use insertBlocks for more paragraphs')
      const runs = runsFor(making, input.text, lookAt(old, start.from, stretch.to > stretch.from), id)
      if (isRefusal(runs)) return runs
      after = after.map((p) => (idOf(p) === id ? joinedRuns(putAt(p, start.from, runs)) : p))
    }
    const lost = linksReplaced(doc, {
      before: place.paragraphs,
      after,
      linksMayGo: input.linksMayGo,
      later: context.later,
    })
    return isRefusal(lost) ? lost : making.steps([...stepsBetween(doc, place.paragraphs, after), ...lost])
  },
  example: { at: 'paragraph 1', text: 'Revenue grew 12% in the third quarter' },
})
