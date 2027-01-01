import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { bookmark as marks, withMarks } from '../../model/marks.ts'
import { changeTarget, targetsIn } from '../../model/named-bookmarks.ts'
import { At, TextPart, paragraphAt, stretchOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const name = Schema.String.check(Schema.isPattern(/^[A-Za-z][A-Za-z0-9_]{0,39}$/))
const input = Schema.Union([
  taking({ name, at: At, part: Schema.optional(TextPart) }),
  taking({ name, rename: Schema.NullOr(name) }),
])
export const bookmark = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'bookmark',
  input,
  says: 'Name a paragraph or range. Rename it, or null to remove. Link to "bookmark Name".',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  resolve: (doc, args, context) => {
    const { occupied, starts, targets } = targetsIn(doc)
    const making = new Making(doc, context)
    const sought = args.name.toLowerCase()
    const match = starts.filter((t) => t.name.toLowerCase() === sought)
    if ('rename' in args) {
      const next = args.rename
      const target = targets.find((t) => t.name.toLowerCase() === sought)
      if (match.length !== 1 || !target) return refuse('invalid', 'Choose an existing bookmark')
      if (next !== null && starts.some((t) => t.name.toLowerCase() === next.toLowerCase() && t.mark !== target.mark))
        return refuse('invalid', 'That bookmark name is taken')
      return changeTarget(making, target, next)
    }
    if (match.length !== 0) return refuse('invalid', 'That bookmark name is taken')
    const p = paragraphAt(doc, args.at)
    if (isRefusal(p)) return p
    if (p.spot.drawing !== undefined || doc.storyOf(p.id)?.path !== doc.main)
      return refuse('invalid', 'Choose a paragraph in the body')
    const part = stretchOf(doc.inline(p.element).text, args.part)
    if (isRefusal(part)) return part
    const seed = making.number()
    let number = seed
    for (let i = 1; occupied.has(number); i++) number = seed + 'x' + i.toString(36)
    const { start, end } = marks(number, args.name)
    making.change(p.id, (e) =>
      withMarks(e, [{ range: { first: p.id, last: p.id, ...part }, start: [start], end: [end] }]),
    )
    return making.steps([])
  },
  example: { at: 'paragraph 1', name: 'Revenue' },
})
