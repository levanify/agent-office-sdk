import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { At, Before, lostLinks, offsetAt, paragraphAt, styleNameOf } from '../../model/targets.ts'
import { splitParagraphAt } from '../../model/text-changes.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { asSteps } from '../undo/put-back.ts'

export const splitParagraph = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'splitParagraph',
  says: 'Makes two paragraphs out of one. After a heading, the second one gets the style that follows a heading',
  input: taking({
    at: At,
    offset: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)).annotate({ description: 'Letters counted from 0' }),
    ),
    before: Schema.optional(Before),
  }),
  resolve: (doc, input, context) => {
    const place = paragraphAt(doc, input.at)
    if (isRefusal(place)) return place
    const offset = offsetAt(doc, place, input, 'from'),
      { sheet } = doc.formatting,
      style = sheet.style(styleNameOf(place.element))
    if (isRefusal(offset)) return offset
    const making = new Making(doc, context),
      next =
        style?.next !== undefined && style.next !== style.id && sheet.style(style.next) !== undefined
          ? style.next
          : undefined
    const halves = splitParagraphAt(place.element, offset, making.block(), next)
    return lostLinks(doc, [place.element], halves).length > 0
      ? refuse('invalid', 'That is inside a linked number. Split before it or behind it')
      : making.steps(stepsBetween(doc, [place.element], halves))
  },
  example: { at: 'paragraph 1', offset: 0 },
})
