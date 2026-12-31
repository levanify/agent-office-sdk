import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { grouped, ungrouped } from '../../model/grouping.ts'
import { surroundings } from '../../model/inherit.ts'
import { At, changes, shapesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const groupShapes = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'groupShapes',
  role: 'editor',
  refuses: ['deleted', 'not_allowed'],
  says: 'Group or ungroup shapes.',
  input: taking({
    shapes: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)),
    group: Schema.Boolean.annotate({ description: 'true joins them, false takes the named groups apart' }),
  }),
  resolve: (deck, input, context) => {
    const found = shapesAt(deck, input.shapes)
    if (isRefusal(found)) return found
    const { slide } = found[0],
      surround = surroundings(deck, slide.path)
    if (surround === undefined || found.some((s) => s.slide.id !== slide.id))
      return refuse('invalid', 'Those shapes are on different slides')
    const [first, ...rest] = found.map((f) => f.shape),
      list: DeckChange[] = []
    if (first === undefined) return refuse('invalid', 'Name at least one shape')
    if (input.group) {
      const made = grouped(slide.id, surround, [first, ...rest], context)
      return isRefusal(made) ? made : changes(deck, made)
    }
    if (found.some((a) => found.some((b) => a !== b && a.shape.groups.includes(b.shape.element))))
      return refuse('invalid', 'One of those groups is inside another. Take them apart one after the other')
    for (const shape of [first, ...rest]) {
      const apart = ungrouped(slide.id, surround, shape)
      if (isRefusal(apart)) return apart
      list.push(...apart)
    }
    return changes(deck, list)
  },
  example: { shapes: ['Slide 1/Group 5'], group: false },
})
