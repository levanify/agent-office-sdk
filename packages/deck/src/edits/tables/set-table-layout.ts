import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, withAttributes, withChild, withChildren, type Element } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toUnits } from '../../model/ids.ts'
import { positionIn } from '../../model/position.ts'
import { order } from '../../model/order.data.ts'
import { gridOf, rowsOf, withGrid } from '../../model/table-cells.ts'
import { tableAt, tableChanges, widthOf } from '../../model/table-edit.ts'
import { styleNamed } from '../../model/table-styles.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const sizes = z.array(z.number().min(0.1).max(100_000).nullable()).min(1).max(500).optional()
const flags = [
  ['headingRow', 'firstRow'],
  ['totalRow', 'lastRow'],
  ['firstColumn', 'firstCol'],
  ['lastColumn', 'lastCol'],
  ['bandedRows', 'bandRow'],
  ['bandedColumns', 'bandCol'],
] as const
export const setTableLayout = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setTableLayout',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Set table widths, heights and style.',
  input: z.strictObject({
    table: At,
    columnWidths: sizes.describe('In points. null leaves one as it is'),
    rowHeights: sizes.describe('In points. A row still grows with its text'),
    style: z.string().min(1).max(200).optional().describe('Such as "Light Style 1 - Accent 1"'),
    repeatHeading: z.boolean().optional().describe('Only for documents'),
    headingRow: z.boolean().optional(),
    totalRow: z.boolean().optional(),
    firstColumn: z.boolean().optional(),
    lastColumn: z.boolean().optional(),
    bandedRows: z.boolean().optional(),
    bandedColumns: z.boolean().optional(),
    mayBeWider: z.boolean().optional().describe('Yes if the table may reach over the edge of the slide'),
  }),
  resolve: (deck, input) => {
    if (input.repeatHeading !== undefined)
      return refuse('unsupported', 'A table on a slide has one page, so no heading repeats')
    const place = tableAt(deck, input.table),
      list: DeckChange[] = []
    if (isRefusal(place)) return place
    const grid = gridOf(place.table),
      rows = rowsOf(place.table)
    if ((input.columnWidths?.length ?? 0) > grid.length || (input.rowHeights?.length ?? 0) > rows.length)
      return refuse('invalid', `That table has ${rows.length} rows and ${grid.length} columns`)
    const resized = (e: Element, name: string, size: number | null | undefined): Element =>
      size === undefined || size === null ? e : withAttributes(e, { [name]: toUnits(size) })
    let next = withGrid(
        place.table,
        grid.map((g, i) => resized(g, 'w', input.columnWidths?.[i])),
      ),
      row = -1
    next = withChildren(
      next,
      next.children.map((c) => {
        if (typeof c === 'string' || c.name !== 'a:tr') return c
        row++
        return resized(c, 'h', input.rowHeights?.[row])
      }),
    )
    const x = positionIn({ shapes: [place.shape.element], type: undefined })?.x ?? 0,
      width = widthOf(next)
    if (
      input.mayBeWider !== true &&
      input.columnWidths !== undefined &&
      width > widthOf(place.table) + 0.01 &&
      x + width > deck.size.width + 0.01
    )
      return refuse(
        'invalid',
        `The table would be ${Math.round(width)} points wide and reach over the edge of the slide. Send "mayBeWider": true if it may`,
      )
    let settings = child(next, 'a:tblPr') ?? element('a:tblPr')
    for (const [ours, name] of flags) {
      const on = input[ours]
      if (on !== undefined) settings = withAttributes(settings, { [name]: on ? '1' : undefined })
    }
    if (input.style !== undefined) {
      const style = styleNamed(deck, input.style)
      if (isRefusal(style)) return style
      list.push(...style.changes)
      settings = withChild(settings, element('a:tableStyleId', {}, [style.id]), order.tableSettings)
    }
    return changes(deck, [
      ...list,
      ...tableChanges(deck, place, settings === child(next, 'a:tblPr') ? next : withChild(next, settings, order.table)),
    ])
  },
  example: { table: 'Slide 1/Table 3', columnWidths: [160, 120], bandedRows: true, style: 'Light Style 1 - Accent 1' },
})
