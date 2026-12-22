import { defineEdit, undoWith, type Edit } from '@office/core'
import {
  Ink,
  FigureEdit,
  checkFigure,
  resolveFigure,
  drawingTouches,
  type DrawingState,
} from '../../model/page-drawing.ts'

export const ink: Edit<DrawingState, DrawingState, 'ink', Ink, FigureEdit> = defineEdit<DrawingState, DrawingState>()({
  name: 'ink',
  role: 'editor',
  version: 1,
  says: 'Draw or revise PDF ink using displayed page points, pen pressure and stroke style',
  input: Ink,
  stored: FigureEdit,
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: resolveFigure,
  check: (state, change) => checkFigure(state, change, 'ink'),
  touches: drawingTouches,
  apply: ({ drawings }, update) => {
    drawings?.apply(update)
    return undoWith(ink, { ...update, before: update.after, after: update.before })
  },
  example: {
    revision: 0,
    page: 1,
    paths: [
      [
        { x: 5, y: 20, pressure: 0.2 },
        { x: 14, y: 13, pressure: 0.9 },
      ],
    ],
    stroke: { color: '#1647B4', width: 2 },
  },
})
