import type { ChartTarget } from '@office/draw'
import { defineStates } from '@office/core'

export interface CellSpot { readonly row: string; readonly column: string }
export interface Cells { readonly from: CellSpot; readonly to: CellSpot }
export interface Choice { readonly mark?: ChartTarget | undefined; readonly slide: string; readonly slides: readonly string[]; readonly shapes: readonly string[]; readonly cells: Cells | undefined }
export type Choosing =
  | { readonly kind: 'show'; readonly slide: string }
  | { readonly kind: 'slides'; readonly slide: string; readonly slides: readonly string[] }
  | { readonly kind: 'shapes'; readonly mark?: ChartTarget | undefined; readonly shapes: readonly string[] }
  | { readonly kind: 'turn'; readonly shape: string }
  | { readonly kind: 'cells'; readonly table: string; readonly cells: Cells }

const same = (a: readonly string[], b: readonly string[]): boolean => a === b || (a.length === b.length && a.every((x, i) => x === b[i]))
const sameCells = (a: Cells | undefined, b: Cells | undefined): boolean => a === b || (a !== undefined && b !== undefined && a.from.row === b.from.row && a.from.column === b.from.column && a.to.row === b.to.row && a.to.column === b.to.column)
export const sameChoice = (a: Choice, b: Choice): boolean => a.mark === b.mark && a.slide === b.slide && same(a.slides, b.slides) && same(a.shapes, b.shapes) && sameCells(a.cells, b.cells)
const next = (before: Choice, after: Choice): Choice => (sameChoice(before, after) ? before : after)

export const choosing = defineStates({
  name: 'choosing',
  start: (slide: string): Choice => ({ slide, slides: [slide], shapes: [], cells: undefined }),
  step: (s: Choice, event: Choosing): Choice => {
    switch (event.kind) {
      case 'show': return s.slide === event.slide ? next(s, { ...s, slides: [event.slide] }) : { slide: event.slide, slides: [event.slide], shapes: [], cells: undefined }
      case 'slides': return next(s, { slide: event.slide, slides: event.slides.includes(event.slide) ? event.slides : [...event.slides, event.slide], shapes: event.slide === s.slide ? s.shapes : [], cells: event.slide === s.slide ? s.cells : undefined })
      case 'shapes': return next(s, { ...s, mark: event.mark, shapes: [...new Set(event.shapes)], cells: undefined })
      case 'turn': return { ...s, mark: undefined, shapes: s.shapes.includes(event.shape) ? s.shapes.filter((id) => id !== event.shape) : [...s.shapes, event.shape], cells: undefined }
      case 'cells': return next(s, { ...s, mark: undefined, shapes: [event.table], cells: event.cells })
    }
  },
})
