import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { bodyOrEmpty, describedPiece, lookPiece, LookInput, withTextFit } from '../../model/shape-look.ts'
import { At, changes, shapesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setShapeStyle = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'setShapeStyle', role: 'editor', refuses: ['deleted', 'unsupported'], says: 'Changes the fill, the line, the shadow and how text fits in shapes. A description tells people who cannot see it what it shows',
  input: z.strictObject({ shapes: z.array(At).min(1).max(1_000), look: LookInput }),
  resolve: (deck, { shapes: addresses, look }) => {
    const shapes = shapesAt(deck, addresses), list: DeckChange[] = []
    if (isRefusal(shapes)) return shapes
    const drawn = look.fill !== undefined || look.line !== undefined || look.shadow !== undefined
    if (!drawn && look.textBox === undefined && look.description === undefined) return refuse('invalid', 'Say what should change: fill, line, shadow, textBox or description')
    for (const { slide, shape } of shapes) {
      if (shape.element.name === 'mc:AlternateContent' || shape.element.name === 'p:contentPart') return refuse('unsupported', `"${shape.name}" is kept as it is and cannot be restyled`)
      if (drawn && shape.kind !== 'text' && shape.kind !== 'shape' && shape.kind !== 'picture' && shape.kind !== 'line') return refuse('invalid', `"${shape.name}" is a ${shape.kind}. ${shape.kind === 'table' ? 'Use setTableCells for its cells' : shape.kind === 'chart' ? 'Use setChartStyle' : 'Style the shapes inside it'}`)
      if (shape.kind === 'line' && look.fill !== undefined) return refuse('invalid', `"${shape.name}" is a line and has no fill. Its colour belongs to the line`)
      if (look.textBox !== undefined && shape.element.name !== 'p:sp') return refuse('invalid', `"${shape.name}" holds no text of its own`)
      if (drawn) list.push(pieceChange(slide.id, shape.id, 'look', ...lookPiece(shape.element, look)))
      if (look.textBox !== undefined) list.push(pieceChange(slide.id, shape.id, 'text', withTextFit(bodyOrEmpty(shape.element), look.textBox)))
      if (look.description !== undefined) list.push(pieceChange(slide.id, shape.id, 'about', ...describedPiece(shape.element, look.description)))
    }
    return changes(deck, list)
  },
  example: { shapes: ['Slide 1/Title 1'], look: { fill: { theme: 'accent1', lighter: 0.8 }, line: { colour: { theme: 'accent1' }, width: 1 } } },
})
