import { child } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { notesShape } from './note-paragraphs.ts'
import { shapesOn, textBodyOf } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { rowsOf, cellsOf, isCovered } from './table-cells.ts'
import { columnIds, rowIds, tableIn } from './table-ids.ts'

export function* searchBodies(deck: DeckReader, slide: SlideEntry, includeNotes: boolean) {
  for (const shape of shapesOn(deck.tree(slide.path))) {
    const table = tableIn(shape.shown)
    if (table === undefined) {
      const body = textBodyOf(shape.element)
      if (body) yield { kind: 'shape', body, found: { slide, shape } } as const
      continue
    }
    const columns = columnIds(table),
      rows = rowIds(table)
    for (const [r, line] of rowsOf(table).entries()) {
      const row = rows[r]
      if (row === undefined) continue
      for (const [c, item] of cellsOf(line).entries()) {
        const column = columns[c],
          body = child(item, 'a:txBody')
        if (column !== undefined && body && !isCovered(item))
          yield { kind: 'cell', body, found: { slide, shape, cell: { row, column } } } as const
      }
    }
  }
  if (includeNotes) {
    const path = deck.related(slide.path, 'notesSlide')
    const body = path === undefined ? undefined : child(notesShape(deck.tree(path)), 'p:txBody')
    if (body) yield { kind: 'notes', body, found: { slide, notes: true } } as const
  }
}
