import { readFile } from 'node:fs/promises'
import { loadFonts, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { SheetMetrics } from './sheet-metrics.ts'
import { viewInstructions } from './view.ts'

const words = (instructions: readonly Instruction[]): readonly string[] =>
  instructions.flatMap((i) =>
    i.kind === 'clip' || i.kind === 'group'
      ? words(i.inside)
      : i.kind === 'glyphs' && i.of !== undefined
        ? [i.text]
        : [],
  )

it('S17 paints each formula where its result stood while the sheet shows formulas, and the result again after it [cap:CMD-SPREADSHEET-SET-SHEET-VIEW]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))),
    book = writtenWorkbook({
      sheets: { One: { A1: 5, A2: 7, A4: { formula: '=SUM(A1:A2)', saved: 12 }, C4: { formula: '=A4*2', saved: 24 } } },
    }),
    [sheet] = book.sheets
  if (sheet === undefined) throw new Error('No sheet')
  const metrics = new SheetMetrics(book, sheet, fonts)
  const painted = () => {
    metrics.changed()
    return words(viewInstructions(book, sheet, { left: 0, top: 0, width: 400, height: 200 }, metrics)).toSorted()
  }
  const show = (formulas: boolean) => {
    book.putPart(sheet.id, 'view', { ...sheet.parts.view, formulas })
  }
  expect(painted()).toEqual(['12', '24', '5', '7'])
  show(true)
  expect(painted()).toEqual(['5', '7', '=A4*2', '=SUM(A1:A2)'])
  show(false)
  expect(painted()).toEqual(['12', '24', '5', '7'])
})

it('S17 keeps a hidden formula hidden on a protected sheet that shows formulas [cap:CMD-SPREADSHEET-SET-SHEET-VIEW]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))),
    book = writtenWorkbook({
      sheets: { One: { A1: { formula: '=2*3', saved: 6 }, A2: { formula: '=2*4', saved: 8 } } },
    }),
    [sheet] = book.sheets,
    at = book.find('One!A1')?.area,
    cell = at === undefined ? undefined : sheet?.cell(at.fromRow, at.fromColumn)
  if (sheet === undefined || at === undefined || cell === undefined) throw new Error('No cell')
  book.putCell(sheet.id, at.fromRow, at.fromColumn, {
    ...cell,
    style: book.numberOfStyle({ ...book.style(cell.style), hidden: true }),
  })
  book.putPart(sheet.id, 'view', { ...sheet.parts.view, formulas: true })
  const metrics = new SheetMetrics(book, sheet, fonts)
  const painted = () => {
    metrics.changed()
    return words(viewInstructions(book, sheet, { left: 0, top: 0, width: 400, height: 200 }, metrics)).toSorted()
  }
  expect(painted()).toEqual(['=2*3', '=2*4'])
  book.putPart(sheet.id, 'protection', { allowed: [], kept: undefined })
  expect(painted()).toEqual(['6', '=2*4'])
})
