import { defineEdit, undoWith, type Edit } from '@office/core'
import {
  Stamp,
  FigureEdit,
  checkFigure,
  resolveFigure,
  drawingTouches,
  type DrawingState,
} from '../../model/page-drawing.ts'

export const stamp: Edit<DrawingState, DrawingState, 'stamp', Stamp, FigureEdit> = defineEdit<
  DrawingState,
  DrawingState
>()({
  name: 'stamp',
  role: 'editor',
  version: 1,
  says: 'Place or revise a dated visual PDF stamp without signing the file',
  input: Stamp,
  stored: FigureEdit,
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: resolveFigure,
  check: (state, change) => checkFigure(state, change, 'stamp'),
  touches: drawingTouches,
  apply: ({ drawings }, update) => {
    drawings?.apply(update)
    return undoWith(stamp, { ...update, before: update.after, after: update.before })
  },
  example: {
    revision: 0,
    page: 1,
    template: 'RECEIVED',
    date: '2026-12-22',
    box: { x: 10, y: 12, width: 72, height: 30 },
  },
})
