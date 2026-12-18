import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { element } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toUnits } from '../../model/ids.ts'
import { newTableFrame } from '../../model/new-shape.ts'
import { keptXml } from '../../model/parts.ts'
import { ShapeName } from '../../model/place-input.ts'
import { plain } from '../../model/position.ts'
import { freeNumber, topOf } from '../../model/shape-tree.ts'
import { bareCell, newColumn, newRow } from '../../model/table-cells.ts'
import { Texts, withCellText } from '../../model/table-edit.ts'
import { styleNamed } from '../../model/table-styles.ts'
import { At, changes, newShapeId, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const size = z.number().min(0.1).max(100_000)
export const addTable = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'addTable', role: 'editor', refuses: ['deleted'], says: 'Adds a table to a slide. The first row is the heading',
  input: z.strictObject({
    slide: At, position: z.strictObject({ x: z.number(), y: z.number(), width: size, height: size.optional() }).describe('In points. Rows are 29 points high unless a height is given'),
    rows: z.int().min(1).max(500).optional(), columns: z.int().min(1).max(75).optional(), content: Texts.optional(), columnWidths: z.array(size).min(1).max(75).optional().describe('Shares of the width'),
    style: z.string().min(1).max(200).default('Medium Style 2 - Accent 1'), headingRow: z.boolean().default(true), bandedRows: z.boolean().default(true), totalRow: z.boolean().default(false), firstColumn: z.boolean().default(false), name: ShapeName.optional(), description: z.string().max(10_000).optional(),
  }),
  resolve: (deck, input, context) => {
    const slide = slideAt(deck, input.slide), rows = input.rows ?? input.content?.length ?? 0, columns = input.columns ?? input.columnWidths?.length ?? Math.max(0, ...(input.content ?? []).map((r) => r.length))
    if (isRefusal(slide)) return slide
    if (rows === 0 || columns === 0) return refuse('invalid', 'A table needs at least one cell. Give content, or rows and columns')
    if (columns > 75) return refuse('invalid', 'A table has at most 75 columns')
    if ((input.content?.length ?? 0) > rows || (input.content ?? []).some((r) => r.length > columns)) return refuse('invalid', `The content is larger than ${rows} rows and ${columns} columns`)
    if (input.columnWidths !== undefined && input.columnWidths.length !== columns) return refuse('invalid', `There are ${columns} columns and ${input.columnWidths.length} widths`)
    const style = styleNamed(deck, input.style)
    if (isRefusal(style)) return style
    const shares = input.columnWidths ?? Array.from({ length: columns }, () => 1), all = shares.reduce((a, b) => a + b, 0), height = input.position.height ?? rows * 29.2
    const table = element('a:tbl', {}, [
      element('a:tblPr', { firstRow: input.headingRow ? '1' : undefined, firstCol: input.firstColumn ? '1' : undefined, lastRow: input.totalRow ? '1' : undefined, bandRow: input.bandedRows ? '1' : undefined }, [element('a:tableStyleId', {}, [style.id])]),
      element('a:tblGrid', {}, shares.map((s) => newColumn(toUnits((input.position.width * s) / all), context))),
      ...Array.from({ length: rows }, (_, y) => newRow(toUnits(height / rows), Array.from({ length: columns }, (_c, x) => { const text = input.content?.[y]?.[x] ?? '', cell = bareCell(undefined); return text === '' ? cell : withCellText(cell, text) }), context)),
    ])
    const tree = deck.tree(slide.path), number = freeNumber(tree)
    const frame = newTableFrame({ id: newShapeId(context), number, name: input.name ?? `Table ${number - 1}`, description: input.description, position: plain({ ...input.position, height }) }, table)
    return changes([...style.changes, { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(frame) }])
  },
  example: { slide: 'Slide 1', position: { x: 60, y: 140, width: 600 }, content: [['Year', 'Revenue'], ['2026', '120']], style: 'Medium Style 2 - Accent 1', headingRow: true, bandedRows: true, totalRow: false, firstColumn: false },
})
