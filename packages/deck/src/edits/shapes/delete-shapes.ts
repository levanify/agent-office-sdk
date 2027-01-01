import { removeDrawings } from '../../model/diagram-parts.ts'
import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { timingChange } from '../../model/grouping.ts'
import { untiedFrom, withFittedGroups, positionChanges } from '../../model/moving.ts'
import { surroundings } from '../../model/inherit.ts'
import { changeShape, everyShape, idOfShape, numberOfShape } from '../../model/shape-tree.ts'
import { At, changes, shapesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const deleteShapes = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'deleteShapes',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Remove shapes, pictures, tables or charts with their animations.',
  input: taking({ shapes: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)) }),
  resolve: (deck, input) => {
    const shapes = shapesAt(deck, input.shapes),
      list: DeckChange[] = []
    if (isRefusal(shapes)) return shapes
    for (const slide of new Set(shapes.map((s) => s.slide))) {
      const surround = surroundings(deck, slide.path),
        mine = new Set(shapes.filter((s) => s.slide === slide).map((s) => s.shape.id))
      if (surround === undefined) continue
      const before = everyShape(surround.slide),
        emptied = (): boolean =>
          before
            .filter((s) => s.element.name === 'p:grpSp' && !mine.has(s.id))
            .map((s) => ({ id: s.id, inside: before.filter((c) => c.seat.group === s.id) }))
            .filter((g) => g.inside.length > 0 && g.inside.every((c) => mine.has(c.id)))
            .map((g) => mine.add(g.id)).length > 0
      while (emptied()) continue
      const tops = before.filter((s) => mine.has(s.id) && !s.groups.some((g) => mine.has(idOfShape(g) ?? s.id))),
        gone = new Set(
          before
            .filter((s) => tops.some((t) => t.id === s.id || s.groups.includes(t.element)))
            .map((s) => numberOfShape(s.element)),
        )
      const left = tops.reduce((tree, s) => changeShape(tree, s.id, () => undefined), surround.slide),
        touched = new Set(
          tops.flatMap((s) =>
            s.groups.flatMap((g) => {
              const id = idOfShape(g)
              return id === undefined ? [] : [id]
            }),
          ),
        )
      const fitted = withFittedGroups(
        left,
        everyShape(left)
          .filter((s) => touched.has(s.id))
          .map((s) => s.id),
        surround,
      )
      list.push(
        ...removeDrawings(
          deck,
          slide,
          before.filter((s) => gone.has(numberOfShape(s.element))).map((s) => s.element),
          everyShape(left).map((s) => s.element),
        ),
      )
      list.push(
        ...timingChange(slide.id, surround.slide, gone),
        ...untiedFrom(slide.id, left, gone),
        ...tops.map((s) => ({ kind: 'removeShape', slide: slide.id, shape: s.id }) as const),
        ...positionChanges(slide.id, left, fitted),
      )
    }
    return changes(deck, list)
  },
  example: { shapes: ['Slide 1/Title 1'] },
})
