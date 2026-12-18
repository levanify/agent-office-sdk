import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { addingPart } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { layoutNamed } from '../../model/inherit.ts'
import { newNotes } from '../../model/notes.ts'
import { slideFromLayout } from '../../model/new-slide.ts'
import { treePart } from '../../model/parts.ts'
import { addingSlide, layoutRelation, pathForSlide, slideType } from '../../model/slide-copy.ts'
import { afterWhat, changes, newSlideId, Where } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const addSlide = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'addSlide', role: 'editor', refuses: ['deleted'],
  says: 'Adds a slide. The text goes into the boxes of its layout, in the order that the layout has them. A tab at the start of a line is one level deeper',
  input: z.strictObject({ layout: z.string().min(1).max(500).describe('The name of a layout of this deck, such as "Title and Content"'), position: Where.default('end'), title: z.string().max(10_000).optional(), texts: z.array(z.string().max(100_000)).max(50).optional(), notes: z.string().max(100_000).optional() }),
  resolve: (deck, input, context) => {
    const layout = layoutNamed(deck, input.layout)
    if (isRefusal(layout)) return layout
    const after = afterWhat(deck, input.position), tree = deck.tree(layout.path)
    if (isRefusal(after)) return after
    if (tree === undefined) return refuse('invalid', 'That layout is empty')
    const neighbour = after === 'start' || after === 'end' ? deck.slides.at(after === 'start' ? 0 : -1) : deck.slide(after), id = newSlideId(context), path = pathForSlide(id)
    const made = slideFromLayout(tree, input, neighbour === undefined ? undefined : deck.tree(neighbour.path), context)
    if ((input.texts?.length ?? 0) > made.boxes) return refuse('invalid', `"${layout.name}" has ${made.boxes} boxes for text, and there are ${input.texts?.length ?? 0} texts`)
    if (input.title !== undefined && !made.title) return refuse('invalid', `"${layout.name}" has no title`)
    return changes([addingPart(path, treePart(slideType, made.tree, [layoutRelation(layout.path)])), addingSlide(deck, id, after), ...(input.notes === undefined || input.notes === '' ? [] : newNotes(deck, path, 'rIdNotes1', input.notes, context))])
  },
  example: { layout: 'Title and Content', position: 'end', title: 'Summary', texts: ['Revenue grew 12%\nMargins held'] },
})
