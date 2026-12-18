import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { At, paragraphAt, stretchOf, styleNameOf } from '../../model/targets.ts'
import { splitParagraphAt } from '../../model/text-changes.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { asSteps } from '../undo/put-back.ts'

export const splitParagraph = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'splitParagraph',
  says: 'Makes two paragraphs out of one. After a heading, the second one gets the style that follows a heading',
  input: z.strictObject({ at: At, offset: z.int().min(0).optional().describe('Letters counted from 0'), before: z.string().min(1).max(10_000).optional().describe('Or the words that the second paragraph begins with') }),
  resolve: (doc, input, context) => {
    const place = paragraphAt(doc, input.at)
    if (isRefusal(place)) return place
    const { text } = doc.inline(place.element), words = input.before === undefined ? undefined : stretchOf(text, { find: input.before })
    if (isRefusal(words)) return words
    const offset = words?.from ?? input.offset ?? text.length, { sheet } = doc.formatting, style = sheet.style(styleNameOf(place.element))
    if (offset > text.length) return refuse('invalid', `That paragraph has ${text.length} letters`)
    const making = new Making(doc, context), next = style?.next !== undefined && style.next !== style.id && sheet.style(style.next) !== undefined ? style.next : undefined
    return making.steps(stepsBetween(doc, [place.element], splitParagraphAt(place.element, offset, making.block(), next)))
  },
  example: { at: 'paragraph 1', offset: 0 },
})
