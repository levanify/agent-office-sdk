import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, elementsOf } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { At, paragraphAt } from '../../model/targets.ts'
import { joinedParagraphs } from '../../model/text-changes.ts'
import { stepsBetween } from '../../model/text-steps.ts'
import { idOf } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

export const joinParagraphs = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'joinParagraphs',
  says: 'Makes one paragraph out of two that stand next to each other. It looks like the first one',
  input: taking({ first: At, second: Schema.optional(At).annotate({ description: 'Left out means the next one' }) }),
  resolve: (doc, input, context) => {
    const first = paragraphAt(doc, input.first)
    if (isRefusal(first)) return first
    const story = doc.storyOf(first.id),
      parent = story?.pathTo(first.id).at(-2) ?? story?.container,
      beside =
        parent === undefined
          ? []
          : elementsOf(parent).filter((e) => e.name === 'w:p' || e.name === 'w:tbl' || e.name === 'w:sdt'),
      next = beside[beside.findIndex((e) => idOf(e) === first.id) + 1]
    const id = next === undefined ? undefined : idOf(next),
      wanted = input.second === undefined ? undefined : paragraphAt(doc, input.second)
    if (isRefusal(wanted)) return wanted
    if (next === undefined || id === undefined) return refuse('invalid', 'There is no paragraph after that one')
    if (next.name !== 'w:p')
      return refuse('invalid', next.name === 'w:tbl' ? 'A table is between them' : 'A content control is between them')
    if (wanted !== undefined && wanted.id !== id)
      return refuse('invalid', 'Those two paragraphs do not stand next to each other')
    if (child(child(first.element, 'w:pPr'), 'w:sectPr') !== undefined)
      return refuse('invalid', 'A section break is between them')
    return new Making(doc, context).steps(
      stepsBetween(doc, [first.element, next], [joinedParagraphs(first.element, next)]),
    )
  },
  example: { first: 'paragraph 1' },
})
