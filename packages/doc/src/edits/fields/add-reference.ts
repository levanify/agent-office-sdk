import { bookmarkName, destination } from '../../model/named-bookmarks.ts'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { bookmarkOn, wholeOfParagraph } from '../../model/bookmarks.ts'
import { captionOf } from '../../model/captions.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { drawnWords } from '../../model/drawn-words.ts'
import { fieldRuns } from '../../model/field-results.ts'
import { Making } from '../../model/making.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { noteSeat } from '../../model/notes.ts'
import { At, Behind, found, offsetAt, paragraphAt, type Invalid } from '../../model/targets.ts'
import { lookAt } from '../../model/text-changes.ts'
import { asSteps } from '../undo/put-back.ts'
import type { BlockId } from '../../model/ids.ts'

const shows = Schema.Literals(['text', 'number', 'page', 'whole']).annotate({
  description:
    'For a heading: its text, its number or its page. For a caption: "number" is "Figure 3", "text" is what stands after it, "whole" is both',
})
interface Aim {
  readonly name?: string
  readonly id: BlockId
  readonly from: number
  readonly to: number
  readonly code: 'REF' | 'PAGEREF' | 'NOTEREF'
  readonly switches: string
  readonly shown: string
}
function aimAt(doc: DocReader, to: string, show: typeof shows.Type | undefined): Aim | Invalid {
  const named = bookmarkName(to)
  if (named !== undefined) {
    const mark = destination(doc, named)
    if (!mark) return refuse('invalid', 'Choose an existing bookmark')
    const p = doc.find(mark.first)
    if (!p || show === 'number' || (mark.first !== mark.last && show !== 'page'))
      return refuse('invalid', 'Choose a page or the text in one paragraph')
    return {
      id: mark.first,
      from: mark.from,
      to: mark.to,
      name: mark.name,
      code: show === 'page' ? 'PAGEREF' : 'REF',
      switches: '\\h',
      shown: show === 'page' ? '?' : drawnWords(doc, p, mark.from, mark.to),
    }
  }
  const at = found(doc, to)
  if (isRefusal(at)) return at
  if (at.element.name === 'w:footnote') {
    const seat = noteSeat(doc, at.element)
    return seat === undefined
      ? refuse('invalid', 'Nothing refers to that footnote')
      : {
          ...seat,
          code: show === 'page' ? 'PAGEREF' : 'NOTEREF',
          switches: '\\h',
          shown: show === 'page' ? '?' : String(seat.number),
        }
  }
  const caption = captionOf(doc, at),
    p = caption?.paragraph ?? at.element,
    id = caption?.id ?? at.id
  if (p.name !== 'w:p' || doc.storyOf(id) !== doc.storyOf(doc.body.id))
    return refuse(
      'invalid',
      caption === undefined && at.element.name === 'w:tbl'
        ? `${to} has no caption. Add one first`
        : `A reference leads to a heading, a caption, a paragraph or a footnote in the text, and ${to} is none of them`,
    )
  const { text } = doc.inline(p),
    reach = wholeOfParagraph(p),
    label = doc.label(id)?.text ?? ''
  if (text.trim() === '') return refuse('invalid', `${to} has no text to refer to`)
  if (show === 'page') return { id, ...reach, code: 'PAGEREF', switches: '\\h', shown: '?' }
  if (caption !== undefined) {
    const after = /^[\s:.–-]*/.exec(text.slice(caption.label.to))?.[0].length ?? 0,
      part =
        show === 'whole' ? reach : show === 'text' ? { from: caption.label.to + after, to: reach.to } : caption.label
    return part.to <= part.from
      ? refuse('invalid', 'That caption has no text. Show its number')
      : { id, ...part, code: 'REF', switches: '\\h', shown: drawnWords(doc, p, part.from, part.to) }
  }
  if (show === 'number')
    return label === ''
      ? refuse('invalid', `${to} has no number. Show its text or its page`)
      : { id, ...reach, code: 'REF', switches: '\\n \\h', shown: label.replace(/\.$/, '') }
  return { id, ...reach, code: 'REF', switches: '\\h', shown: drawnWords(doc, p) }
}
export const addReference = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'addReference',
  says: 'Writes a reference into the text, such as "Figure 3", or the number of a section or page. It follows its target',
  input: taking({
    at: At,
    behind: Schema.optional(Behind),
    offset: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)).annotate({ description: 'Or letters counted from 0' }),
    ),
    to: At.annotate({ description: 'A heading, a caption or what it belongs to, a paragraph or a footnote' }),
    show: Schema.optional(shows),
  }),
  resolve: (doc, input, context) => {
    const at = paragraphAt(doc, input.at),
      aim = aimAt(doc, input.to, input.show)
    if (isRefusal(at)) return at
    if (isRefusal(aim)) return aim
    const making = new Making(doc, context, doc.storyOf(at.id)?.path)
    const offset = offsetAt(doc, at, input)
    if (isRefusal(offset)) return offset
    if (aim.id === at.id && aim.code === 'REF' && offset >= aim.from && offset <= aim.to)
      return refuse('invalid', 'A reference cannot be a part of what it refers to')
    const name = aim.name ?? bookmarkOn(making, aim.id, aim, '_Ref'),
      runs = fieldRuns(
        `${aim.code} ${name} ${aim.switches}`,
        aim.shown,
        lookAt(at.element, offset, false),
        aim.code === 'PAGEREF',
      )
    making.change(at.id, (p) => putAt(p, offset, runs))
    return making.steps([])
  },
  example: { at: 'paragraph 1', to: 'Results', show: 'text' },
})
