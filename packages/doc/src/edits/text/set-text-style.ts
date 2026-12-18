import { defineEdit, isRefusal } from '@office/core'
import { z } from 'zod'
import { paragraphsIn } from '../../model/flow.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { TextStyleInput, withTextStyle } from '../../model/style-input.ts'
import { At, found, insteadOf, stretchOf, textAt, TextPart } from '../../model/targets.ts'
import { restyled, restyledMark } from '../../model/text-changes.ts'
import { spreadOver } from '../../model/text-steps.ts'
import { put, setting } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'
import type { Element } from '@office/ooxml'

export const setTextStyle = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'setTextStyle',
  says: 'Changes the font, size, colour and so on of the text in a paragraph, a cell, a whole table or a footnote, or of a part of it',
  input: z.strictObject({ at: At, part: TextPart.optional(), style: TextStyleInput, named: z.string().min(1).max(200).optional().describe('A character style, such as "Strong"') }),
  resolve: (doc, input, context) => {
    const at = found(doc, input.at)
    if (isRefusal(at)) return at
    const making = new Making(doc, context), name = input.named === undefined ? undefined : making.named(input.named, 'character')
    if (isRefusal(name)) return name
    const change = (look: Element): Element => withTextStyle(name === undefined ? look : put(look, setting('w:rStyle', name)), input.style, making.theme)
    if (at.element.name === 'w:tbl' && input.part === undefined) return making.steps(insteadOf(doc, [...paragraphsIn([at.element])].map((p) => restyledMark(restyled(p, 0, doc.inline(p).text.length, change), change))))
    const place = textAt(doc, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchOf(place.text, input.part, at.spot.words)
    if (isRefusal(stretch)) return stretch
    return making.steps(insteadOf(doc, spreadOver(doc, place.paragraphs, stretch).flatMap(({ index, from, to }) => {
      const p = place.paragraphs[index]
      if (p === undefined) return []
      const next = restyled(p, from, to, change)
      return [from === 0 && to === doc.inline(p).text.length ? restyledMark(next, change) : next]
    })))
  },
  example: { at: 'paragraph 1', style: { bold: true, colour: { theme: 'accent1' } } },
})
