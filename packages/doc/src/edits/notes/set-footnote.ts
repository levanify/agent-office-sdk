import { defineEdit, isRefusal, refuse, some } from '@office/core'
import { elementsOf } from '@office/ooxml'
import { z } from 'zod'
import { linksReplaced } from '../../model/cited-again.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { paragraphsIn } from '../../model/flow.ts'
import { Making } from '../../model/making.ts'
import { noteSeat, withoutNote } from '../../model/notes.ts'
import { At, found, insteadOf, keepsLinks, lostLinks } from '../../model/targets.ts'
import { cleanText } from '../../model/text-changes.ts'
import { rewritten, stepsBetween } from '../../model/text-steps.ts'
import { asSteps } from '../undo/put-back.ts'

export const setFootnote = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'setFootnote',
  says: 'Changes the text of a footnote, or removes it with its mark in the text',
  input: z.strictObject({ footnote: At, text: z.string().min(1).max(100_000).nullable().describe('null removes it'), linksMayGo: z.boolean().optional() }),
  resolve: (doc, input, context) => {
    const at = found(doc, input.footnote), making = new Making(doc, context)
    if (isRefusal(at)) return at
    const inside = at.element.name === 'w:footnote' ? some([...paragraphsIn(elementsOf(at.element))]) : undefined
    if (inside === undefined) return refuse('invalid', `${input.footnote} is not a footnote`)
    if (input.text === null) {
      const seat = noteSeat(doc, at.element), lost = lostLinks(doc, [at.element], [])
      return keepsLinks(lost, input.linksMayGo) ?? making.steps([...(seat === undefined ? [] : insteadOf(doc, [withoutNote(seat.paragraph, at.element.attributes['w:id'] ?? '')])), { kind: 'take', ids: [at.id] }, ...lost])
    }
    const whole = inside.map((p) => doc.inline(p).text).join('\n'), from = /^[ \t]*/.exec(whole)?.[0].length ?? 0, after = rewritten(doc, inside, { from, to: whole.length }, cleanText(input.text), making.block), lost = linksReplaced(doc, { before: inside, after, linksMayGo: input.linksMayGo, later: context.later })
    return isRefusal(lost) ? lost : making.steps([...stepsBetween(doc, inside, after), ...lost])
  },
  example: { footnote: 'footnote 1', text: 'Audited' },
})
