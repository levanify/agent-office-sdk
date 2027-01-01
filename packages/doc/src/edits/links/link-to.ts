import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { LinkInput } from '@office/draw'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { joinedRuns } from '../../model/inline-tree.ts'
import { Making } from '../../model/making.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { At, insteadOf, lostLinks, stretchAt, textAt, TextPart } from '../../model/targets.ts'
import { lookAt, replacedText } from '../../model/text-changes.ts'
import { spreadOver } from '../../model/text-steps.ts'
import { idOf } from '../../model/tree.ts'
import { wholeStretch } from '../../model/whole-stretches.ts'
import { asSteps } from '../undo/put-back.ts'

export const linkTo = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'linkTo',
  says: 'Shows a number of another file in the place of words, and keeps the connection to it',
  input: taking({
    ...LinkInput.fields,
    at: At.annotate({
      description: 'The words that the number replaces, such as paragraph 3 "48.2", or an empty paragraph or cell',
    }),
    part: Schema.optional(TextPart),
  }),
  resolve: (doc, { at, part, ...asked }, context) => {
    const place = textAt(doc, at)
    if (isRefusal(place)) return place
    const stretch = stretchAt(place, part),
      making = new Making(doc, context, doc.storyOf(place.id)?.path)
    if (isRefusal(stretch)) return stretch
    if (part === undefined && place.words === undefined && place.holder.name === 'w:p' && place.text.trim() !== '')
      return refuse('invalid', `Say which words the number replaces, such as ${at} "48.2"`)
    const [first, ...more] = spreadOver(doc, place.paragraphs, stretch),
      p = place.paragraphs[first?.index ?? 0],
      id = p === undefined ? undefined : idOf(p)
    if (first === undefined || p === undefined || id === undefined)
      return refuse('invalid', 'There is no place for that number')
    if (more.length > 0) return refuse('invalid', 'A linked number stands in one paragraph')
    const { from, to } = wholeStretch(p, first),
      control = making.linked(asked, lookAt(p, from, to > from), id)
    if (isRefusal(control)) return control
    const next = joinedRuns(putAt(replacedText(p, from, to, ''), from, [control]))
    return making.steps([...insteadOf(doc, [next]), ...lostLinks(doc, [p], [next])])
  },
  example: { at: 'paragraph 1', part: { from: 0, to: 0 }, artifact: 'a_1', address: 'Model!C12' },
})
