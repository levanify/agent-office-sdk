import { escapeText, escapeValue } from '@office/ooxml'
import type { Formula } from '../model/cell.ts'
import { columnLetters } from '../model/address.ts'
import { boxIn, refOf, type View } from './places.ts'
import { FileFormulas } from '../calculator/formula-text.ts'
import { formulaText, goneInput } from './read-formulas.ts'

export interface FormulaOut {
  readonly text: string
  readonly mark: number | undefined
}
const restless = /\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\(/i
const inputText = (which: 1 | 2, input: string): string =>
  input === goneInput ? ` del${which}="1"` : ` r${which}="${escapeValue(input)}"`
const tableInputs = /^TABLE\(([^,]*),([^,]*)\)$/
export class FormulaWriter {
  readonly #view: View
  readonly #spillMark: () => number
  readonly #formulas: FileFormulas
  #spills: ReadonlyMap<string, { readonly row: number; readonly column: number }> | undefined
  constructor(view: View, spillMark: () => number) {
    this.#view = view
    this.#spillMark = spillMark
    this.#formulas = new FileFormulas(view)
  }
  written(formula: Formula, row: number, column: number): FormulaOut {
    const text =
        formula.parts.length === 1
          ? formulaText(formula, { ...this.#view, row, column })
          : this.#formulas.written(formula),
      always = restless.test(text) ? ' ca="1"' : ''
    if (formula.kind === 'plain') return { text: `<f${always}>${escapeText(text)}</f>`, mark: undefined }
    const ref =
        formula.kind === 'dynamic'
          ? this.#spilled(formula, row, column)
          : formula.area === undefined
            ? undefined
            : refOf(this.#view.sheet, formula.area),
      area = escapeValue(ref ?? `${columnLetters(column)}${row}`)
    if (formula.kind !== 'data_table')
      return {
        text: `<f t="array" ref="${area}"${always}>${escapeText(text)}</f>`,
        mark: formula.kind === 'dynamic' ? this.#spillMark() : undefined,
      }
    const inputs = tableInputs.exec(text),
      across = (inputs?.[1] ?? '').replaceAll('$', ''),
      down = (inputs?.[2] ?? '').replaceAll('$', ''),
      both = across !== '' && down !== ''
    return {
      text: `<f t="dataTable" ref="${area}" dt2D="${both ? 1 : 0}" dtr="${across === '' ? 0 : 1}"${inputText(1, across === '' ? down : across)}${both ? inputText(2, down) : ''}/>`,
      mark: undefined,
    }
  }
  #spilled(formula: Formula, row: number, column: number): string | undefined {
    const to = this.#ends().get(`${row}:${column}`),
      { sheet } = this.#view,
      box = formula.area === undefined ? undefined : boxIn(sheet, formula.area)
    if (to !== undefined) return `${columnLetters(column)}${row}:${columnLetters(to.column)}${to.row}`
    return box?.fromRow === row && box.fromColumn === column && box.toRow === row && box.toColumn === column
      ? `${columnLetters(column)}${row}`
      : undefined
  }
  #ends(): ReadonlyMap<string, { readonly row: number; readonly column: number }> {
    if (this.#spills !== undefined) return this.#spills
    const ends = new Map<string, { readonly row: number; readonly column: number }>(),
      { sheet } = this.#view
    for (const [rowHere, cells] of sheet.filledRows)
      for (const [columnHere, cell] of cells) {
        if (cell.spilledFrom === undefined) continue
        const row = sheet.rows.positionOf(cell.spilledFrom.row),
          column = sheet.columns.positionOf(cell.spilledFrom.column),
          atRow = sheet.rows.positionOf(rowHere),
          atColumn = sheet.columns.positionOf(columnHere)
        if (row === undefined || column === undefined || atRow === undefined || atColumn === undefined) continue
        const key = `${row}:${column}`,
          end = ends.get(key)
        ends.set(key, {
          row: Math.max(row, end?.row ?? row, atRow),
          column: Math.max(column, end?.column ?? column, atColumn),
        })
      }
    this.#spills = ends
    return ends
  }
}
