import { defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import { z } from 'zod'
import { paragraphsFor } from '../../model/content-blocks.ts'
import { Words } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { insertAt } from '../../model/inline-tree.ts'
import { Making } from '../../model/making.ts'
import { noteMark, notesSeat } from '../../model/notes.ts'
import { At, insteadOf, paragraphAt, putting, stretchOf } from '../../model/targets.ts'
import { runOf } from '../../model/text-changes.ts'
import { withId } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const addFootnote = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'addFootnote',
  says: 'Puts a footnote behind words of a paragraph. The footnotes number themselves',
  input: z.strictObject({ at: At, behind: z.string().min(1).max(10_000).optional().describe('The words that it stands behind. Left out means the end'), offset: z.int().min(0).optional().describe('Or letters counted from 0'), text: Words }),
  resolve: (doc, input, context) => {
    const at = paragraphAt(doc, input.at)
    if (isRefusal(at)) return at
    if (doc.storyOf(at.id)?.path !== doc.main) return refuse('invalid', 'A footnote cannot stand in another footnote, a header or a footer')
    const { text } = doc.inline(at.element), words = input.behind === undefined ? undefined : stretchOf(text, { find: input.behind })
    if (isRefusal(words)) return words
    const offset = words?.to ?? input.offset ?? text.length, making = new Making(doc, context), number = making.number()
    if (offset > text.length) return refuse('invalid', `That paragraph has ${text.length} letters`)
    const seat = notesSeat(making)
    making.enter(seat.path)
    const inside = paragraphsFor(making, { paragraph: input.text }, element('w:pPr', {}, [element('w:pStyle', { 'w:val': making.standard('FootnoteText') })]))
    if (isRefusal(inside)) return inside
    const [first, ...rest] = inside, mark = [noteMark(making, element('w:footnoteRef')), runOf(' ', undefined)]
    if (first === undefined) return refuse('invalid', 'A footnote needs text')
    const note = withId(element('w:footnote', { 'w:id': number }, [insertAt(first, 0, mark), ...rest]), making.block())
    return making.steps([putting(seat, [note]), ...insteadOf(doc, [insertAt(at.element, offset, [noteMark(making, element('w:footnoteReference', { 'w:id': number }))])])])
  },
  example: { at: 'paragraph 1', text: 'Unaudited, at constant exchange rates' },
})
