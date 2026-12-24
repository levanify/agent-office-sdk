import { defineEdit, refuse, undoWith, type Edit } from '@office/core'
import { z } from 'zod'
import { MarkUpdate, checkMarkup, markupTouches, type MarkupState } from '../../model/markup.ts'
import { FigureEdit, checkFigure, drawingTouches, type DrawingState } from '../../model/page-drawing.ts'
import { highlight } from './highlight.ts'
import { ink } from './ink.ts'
import { stamp } from './stamp.ts'
import { strike } from './strike.ts'
import { underline } from './underline.ts'

const Input = z.strictObject({ revision: z.int().nonnegative(), id: z.string().min(1).max(64) }).readonly()
const Removed = z.union([MarkUpdate, FigureEdit])
type State = MarkupState & DrawingState
const marks = Object.freeze({ highlight, underline, strike })
const figures = Object.freeze({ ink, stamp })

export const removeAnnotation: Edit<
  State,
  State,
  'removeAnnotation',
  z.infer<typeof Input>,
  z.infer<typeof Removed>
> = defineEdit<State, State>()({
  name: 'removeAnnotation',
  role: 'editor',
  version: 1,
  says: 'Remove a highlight, underline, strike-through, drawing or stamp from a PDF page by its annotation ID',
  input: Input,
  stored: Removed,
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: ({ marking, drawings }, { revision, id }, context) => {
    if (marking === undefined || drawings === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Use the original PDF to remove an annotation')
    }
    if (revision !== context.baseRevision) return refuse('changed_since', 'Use the current PDF revision')
    const mark = marking.entries.get(id)?.mark
    if (mark !== undefined) return { mark, before: true, after: false }
    const figure = drawings.entries.get(id)?.figure
    return figure === undefined
      ? refuse('deleted', 'That annotation is unavailable')
      : { id: figure.id, target: figure.target, before: figure, after: null }
  },
  check: (state, change) => {
    if ('mark' in change) return checkMarkup(state, change)
    return change.before === null
      ? refuse('invalid', 'Choose a saved annotation')
      : checkFigure(state, change, change.before.kind)
  },
  touches: (state, change) => ('mark' in change ? markupTouches(state, change) : drawingTouches(state, change)),
  apply: ({ marking, drawings }, change) => {
    if ('mark' in change) {
      marking?.apply(change)
      return undoWith(marks[change.mark.kind], { mark: change.mark, before: change.after, after: change.before })
    }
    drawings?.apply(change)
    return undoWith(figures[change.before?.kind ?? 'ink'], { ...change, before: change.after, after: change.before })
  },
  example: { revision: 0, id: 'k_1' },
})
