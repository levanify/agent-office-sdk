import { Schema } from 'effect'
import { child } from '@office/ooxml'
import {
  PictureEffects,
  conflictingEffect,
  withPictureEffects,
  withPictureFilter,
} from '../../model/picture-effects.ts'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { GradientEdit, changeGradient } from '../../model/shape-gradient.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { bodyOrEmpty, describedPiece, lookPiece, LookInput, withTextFit } from '../../model/shape-look.ts'
import { At, changes, shapesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setShapeStyle = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setShapeStyle',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Style fill, line, shadow, glow, reflection, image colour, text fit and alt text.',
  input: taking({
    shapes: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)),
    look: taking({ ...LookInput.fields, ...PictureEffects.fields, gradientEdit: Schema.optional(GradientEdit) }),
  }),
  resolve: (deck, { shapes: addresses, look }) => {
    const shapes = shapesAt(deck, addresses),
      list: DeckChange[] = []
    if (isRefusal(shapes)) return shapes
    if (look.gradientEdit !== undefined && look.fill !== undefined)
      return refuse('invalid', 'Choose a new fill or edit the existing gradient')
    const applied = look.glow !== undefined || look.reflection !== undefined
    const pictureOnly = applied || look.filter !== undefined
    const drawn =
      applied ||
      look.gradientEdit !== undefined ||
      look.fill !== undefined ||
      look.line !== undefined ||
      look.shadow !== undefined
    if (!drawn && !pictureOnly && look.textBox === undefined && look.description === undefined)
      return refuse('invalid', 'Say what should change: fill, line, shadow, textBox or description')
    for (const { slide, shape } of shapes) {
      if (shape.kind === 'kept' && ['mc:AlternateContent', 'p:contentPart'].includes(shape.element.name))
        return refuse('unsupported', `"${shape.name}" is kept as it is and cannot be restyled`)
      if (pictureOnly && shape.kind !== 'picture') return refuse('invalid', 'Apply picture effects only to pictures')
      if (shape.kind === 'picture' && conflictingEffect(shape.element, look, look.shadow !== undefined))
        return refuse('unsupported', 'This picture has an imported effect which cannot safely be changed')
      if (look.filter !== undefined) {
        const fill = child(shape.element, 'p:blipFill'),
          blip = child(fill, 'a:blip')
        if (fill === undefined || blip === undefined) return refuse('unsupported', 'This picture has no editable image')
        list.push(pieceChange(slide.id, shape.id, 'picture', withPictureFilter(fill, blip, look.filter)))
      }
      if (drawn && shape.kind !== 'text' && shape.kind !== 'shape' && shape.kind !== 'picture' && shape.kind !== 'line')
        return refuse(
          'invalid',
          `"${shape.name}" is a ${shape.kind}. ${shape.kind === 'table' ? 'Use setTableCells for its cells' : shape.kind === 'chart' ? 'Use setChartStyle' : 'Style the shapes inside it'}`,
        )
      if (shape.kind === 'line' && look.fill !== undefined)
        return refuse('invalid', `"${shape.name}" is a line and has no fill. Its colour belongs to the line`)
      if (look.textBox !== undefined && shape.element.name !== 'p:sp')
        return refuse('invalid', `"${shape.name}" holds no text of its own`)
      if (drawn) {
        const adjusted = shape.kind === 'picture' && look.shadow === null ? { ...look, shadow: 'none' as const } : look
        const base = lookPiece(shape.element, adjusted).map((item) => withPictureEffects(item, look))
        const pieces = look.gradientEdit === undefined ? base : changeGradient(base, look.gradientEdit)
        if (isRefusal(pieces)) return pieces
        list.push(pieceChange(slide.id, shape.id, 'look', ...pieces))
      }
      if (look.textBox !== undefined)
        list.push(pieceChange(slide.id, shape.id, 'text', withTextFit(bodyOrEmpty(shape.element), look.textBox)))
      if (look.description !== undefined)
        list.push(pieceChange(slide.id, shape.id, 'about', ...describedPiece(shape.element, look.description)))
    }
    return changes(deck, list)
  },
  example: {
    shapes: ['Slide 1/Title 1'],
    look: { fill: { theme: 'accent1', lighter: 0.8 }, line: { colour: { theme: 'accent1' }, width: 1 } },
  },
})
