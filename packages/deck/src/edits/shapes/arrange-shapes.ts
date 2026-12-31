import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import type { ShapeId } from '../../model/ids.ts'
import { surroundings } from '../../model/inherit.ts'
import { isLocked } from '../../model/locks.ts'
import { movedShapes, ownPosition } from '../../model/moving.ts'
import { around, onSlide, outline, type ShapePosition } from '../../model/position.ts'
import { keptXml } from '../../model/parts.ts'
import { relisted } from '../../model/reading-order.ts'
import { reordered } from '../../model/stacking.ts'
import { At, changes, shapesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const arrangeShapes = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'arrangeShapes',
  role: 'editor',
  refuses: ['deleted', 'not_allowed'],
  says: 'Align to shapes or slide, distribute or reorder.',
  input: taking({
    shapes: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)),
    align: Schema.optional(Schema.Literals(['left', 'centre', 'right', 'top', 'middle', 'bottom'])),
    distribute: Schema.optional(Schema.Literals(['across', 'down'])),
    to: Schema.optional(
      Schema.Literals(['shapes', 'slide']).annotate({
        description: 'Left out means the slide for one shape, and each other for several',
      }),
    ),
    order: Schema.optional(Schema.Literals(['front', 'forward', 'backward', 'back'])),
    read: Schema.optional(
      Schema.Literals(['listed', 'painted']).annotate({ description: 'Read aloud first, as listed, or as painted' }),
    ),
  }),
  resolve: (deck, input) => {
    const shapes = shapesAt(deck, input.shapes)
    if (isRefusal(shapes)) return shapes
    const { slide } = shapes[0],
      surround = surroundings(deck, slide.path)
    if (surround === undefined || shapes.some((s) => s.slide.id !== slide.id))
      return refuse('invalid', 'Those shapes are on different slides')
    if ([input.align, input.distribute, input.order, input.read].every((asked) => asked === undefined))
      return refuse('invalid', 'Say what to do: align, distribute, order or read')
    const list: DeckChange[] = []
    if (input.align !== undefined || input.distribute !== undefined) {
      const places: { readonly id: ShapeId; readonly now: ShapePosition }[] = []
      for (const { shape } of shapes) {
        const own = ownPosition(surround, shape.element)
        if (own === undefined) return refuse('invalid', `"${shape.name}" has no position`)
        if (isLocked(shape.element, 'noMove')) return refuse('not_allowed', `"${shape.name}" is locked in this deck`)
        places.push({ id: shape.id, now: onSlide(own, shape.groups) })
      }
      const bySlide = input.to === 'slide' || (input.to === undefined && places.length === 1),
        frame = bySlide ? { x: 0, y: 0, ...deck.size } : around(places.map((p) => outline(p.now)))
      const next = new Map(places.map((p) => [p.id, p.now]))
      if (input.align !== undefined)
        for (const { id, now } of places) {
          const box = outline(now),
            { align } = input
          const dx =
            align === 'left'
              ? frame.x - box.x
              : align === 'right'
                ? frame.x + frame.width - box.x - box.width
                : align === 'centre'
                  ? frame.x + frame.width / 2 - box.x - box.width / 2
                  : 0
          const dy =
            align === 'top'
              ? frame.y - box.y
              : align === 'bottom'
                ? frame.y + frame.height - box.y - box.height
                : align === 'middle'
                  ? frame.y + frame.height / 2 - box.y - box.height / 2
                  : 0
          next.set(id, { ...now, x: now.x + dx, y: now.y + dy })
        }
      if (input.distribute !== undefined) {
        const across = input.distribute === 'across',
          start = (p: ShapePosition): number => (across ? outline(p).x : outline(p).y),
          length = (p: ShapePosition): number => (across ? outline(p).width : outline(p).height)
        if (places.length < (bySlide ? 1 : 3)) return refuse('invalid', 'Spacing needs at least three shapes')
        const sorted = [...next].sort(([, a], [, b]) => start(a) + length(a) / 2 - start(b) - length(b) / 2),
          total = sorted.reduce((sum, [, p]) => sum + length(p), 0),
          whole = across ? frame.width : frame.height
        const gap = bySlide ? (whole - total) / (sorted.length + 1) : (whole - total) / (sorted.length - 1)
        let at = (across ? frame.x : frame.y) + (bySlide ? gap : 0)
        for (const [id, p] of sorted) {
          const shift = at - start(p)
          next.set(id, across ? { ...p, x: p.x + shift } : { ...p, y: p.y + shift })
          at += length(p) + gap
        }
      }
      list.push(...movedShapes(slide.id, surround, next))
    }
    if (input.order !== undefined)
      list.push(...reordered(slide.id, surround.slide, new Set(shapes.map((s) => s.shape.id)), input.order))
    if (input.read !== undefined) {
      const next = relisted(
        surround.slide,
        shapes.map((s) => s.shape),
        input.read,
      )
      list.push({
        kind: 'slidePiece',
        slide: slide.id,
        piece: 'reading',
        xml: keptXml(element('piece', { shapes: next })),
      })
    }
    return changes(deck, list)
  },
  example: { shapes: ['Slide 1/Title 1'], align: 'centre', order: 'front' },
})
