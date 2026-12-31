import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { paragraphsIn } from '../../model/flow.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { TextStyleInput, withTextStyle } from '../../model/style-input.ts'
import { At, found, insteadOf, stretchAt, textAt, TextPart } from '../../model/targets.ts'
import { restyled, restyledMark } from '../../model/text-changes.ts'
import { spreadOver } from '../../model/text-steps.ts'
import { trackedText } from '../../model/tracked-text.ts'
import { put, setting } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'
import type { Element } from '@office/ooxml'

export const setTextStyle = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setTextStyle',
  says: 'Changes the font, size, colour and so on of the text in a paragraph, a cell, a whole table or a footnote, or of a part of it',
  input: taking({
    at: At,
    part: Schema.optional(TextPart),
    style: TextStyleInput,
    tracked: Schema.optional(
      Schema.Boolean.annotate({
        description: 'Suggest a formatting change on text in one paragraph for reviewChanges',
      }),
    ),
    named: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
        description: 'A character style, such as "Strong"',
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    const at = found(doc, input.at)
    if (isRefusal(at)) return at
    const making = new Making(doc, context),
      name = input.named === undefined ? undefined : making.named(input.named, 'character')
    if (isRefusal(name)) return name
    const change = (look: Element): Element =>
      withTextStyle(name === undefined ? look : put(look, setting('w:rStyle', name)), input.style, making.theme)
    if (input.tracked !== true && at.element.name === 'w:tbl' && input.part === undefined)
      return making.steps(
        insteadOf(
          doc,
          [...paragraphsIn([at.element])].map((p) =>
            restyledMark(restyled(p, 0, doc.inline(p).text.length, change), change),
          ),
        ),
      )
    const place = textAt(doc, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchAt(place, input.part)
    if (isRefusal(stretch)) return stretch
    if (input.tracked === true) {
      const [part, more] = spreadOver(doc, place.paragraphs, stretch),
        p = place.paragraphs[part?.index ?? 0]
      if (part === undefined || more !== undefined || p === undefined)
        return refuse('invalid', 'Suggest formatting within one paragraph')
      const changed = trackedText(p, part, change, context)
      return isRefusal(changed) ? changed : making.steps(insteadOf(doc, [changed]))
    }
    return making.steps(
      insteadOf(
        doc,
        spreadOver(doc, place.paragraphs, stretch).flatMap(({ index, from, to }) => {
          const p = place.paragraphs[index]
          if (p === undefined) return []
          const next = restyled(p, from, to, change)
          return [from === 0 && to === doc.inline(p).text.length ? restyledMark(next, change) : next]
        }),
      ),
    )
  },
  example: { at: 'paragraph 1', style: { bold: true, colour: { theme: 'accent1' } } },
})
