import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { Deck, type DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { carriedTableStyles } from '../../model/table-styles.ts'
import { copiedShapes } from '../../model/shape-copy.ts'
import { freeNumber, topOf } from '../../model/shape-tree.ts'
import { At, changes, shapesAt, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const step = z.number().min(-100_000).max(100_000)
export const copyShapes = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'copyShapes', role: 'editor', refuses: ['deleted', 'unsupported'], says: 'Copies shapes, pictures, tables and charts to a slide, also from another deck. A copied chart is independent of the first one',
  input: z.strictObject({ shapes: z.array(At).min(1).max(1_000), to: At.describe('A slide'), moveX: step.optional().describe('How far from the place of the first one. On the same slide 14 points unless you say otherwise'), moveY: step.optional(), from: z.strictObject({ artifact: z.string().min(1), revision: z.int().min(0) }).optional() }),
  resolve: (deck, input, context) => {
    const opened = input.from === undefined ? deck : context.source?.(input.from.artifact, input.from.revision)
    if (input.from !== undefined && !(opened instanceof Deck)) return refuse('unsupported', 'Shapes can be copied from a deck. Copy a chart with copyChart')
    const source = opened instanceof Deck ? opened : deck, shapes = shapesAt(source, input.shapes), slide = slideAt(deck, input.to)
    if (isRefusal(shapes)) return shapes
    if (isRefusal(slide)) return slide
    const from = surroundings(source, shapes[0].slide.path), surround = surroundings(deck, slide.path), first = shapes[0].slide
    if (from === undefined || surround === undefined || shapes.some((s) => s.slide.id !== first.id)) return refuse('invalid', 'Those shapes are on different slides. Copy them slide by slide')
    if (shapes.some((a) => shapes.some((b) => a.shape.groups.includes(b.shape.element)))) return refuse('invalid', 'One of those shapes is inside another one')
    const same = source === deck && slide.id === first.id, sameLayout = source === deck && from.layoutPath === surround.layoutPath, shift = same ? 14 : 0
    const place = { slide, surround, moveX: input.moveX ?? shift, moveY: input.moveY ?? shift, keepBoxes: sameLayout }
    const styles = source === deck ? [] : carriedTableStyles(deck, source, shapes.map((s) => s.shape.shown))
    return changes([...styles, ...copiedShapes(deck, source, from, first, shapes.map((s) => s.shape), place, { number: freeNumber(surround.slide), after: topOf(surround.slide) }, context)])
  },
  example: { shapes: ['Slide 1/Title 1'], to: 'Slide 1', moveX: 20, moveY: 20 },
})
