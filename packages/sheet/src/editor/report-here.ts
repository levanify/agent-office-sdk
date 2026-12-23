import { calculatorOf } from '../calculator/calculate.ts'
import { judgeTyped } from '../calculator/input-rules.ts'
import { readKeyed, textForTyping, type Reading, type Typed } from '../changing/typed-text.ts'
import { quotedSheet, writeBox } from '../model/address.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { shownText } from '../read/cell-reply.ts'
import { readingAt } from './cell-words.ts'
import { visibleNames, type NamedCells } from './named-cells.ts'
import type { Spot } from './states/choosing.ts'

export interface ReportCell {
  readonly name: string
  readonly sheet: SheetId
  readonly row: RowKey
  readonly column: ColumnKey
  readonly spot: Spot
  readonly at: string
  readonly cell: Cell | undefined
}
export interface ReportHere {
  readonly inputs: readonly ReportCell[]
  readonly results: readonly ReportCell[]
}
export const mostReportInputs = 64
export function reportHere(book: WorkbookReader, names: NamedCells, on: SheetId): ReportHere {
  const inputs: ReportCell[] = [],
    results: ReportCell[] = []
  for (const name of visibleNames(book, on)) {
    const found = names.boxOf(name),
      sheet = found === undefined ? undefined : book.sheet(found.sheet)
    if (found === undefined || sheet === undefined) continue
    const { box } = found,
      row = sheet.rows.keyAt(box.fromRow),
      column = sheet.columns.keyAt(box.fromColumn)
    if (box.fromRow !== box.toRow || box.fromColumn !== box.toColumn || row === undefined || column === undefined)
      continue
    const cell = sheet.cell(row, column)
    if (cell?.spilledFrom !== undefined) continue
    ;(cell?.formula === undefined ? inputs : results).push({
      name: name.name,
      sheet: sheet.id,
      row,
      column,
      spot: { row: box.fromRow, column: box.fromColumn },
      at: `${quotedSheet(sheet.name)}!${writeBox(box)}`,
      cell,
    })
  }
  return { inputs, results }
}
type Written = Typed['value']
interface ReportChange extends ReportCell {
  readonly value: Written
}
interface ReportDraft {
  readonly text: string
  readonly from: string
}
export type ReportDrafts = ReadonlyMap<string, ReportDraft>
interface MovedInput {
  readonly name: string
  readonly now: string
  readonly mine: string
}
interface ReportForm {
  readonly inputs: readonly { readonly name: string; readonly at: string; readonly text: string }[]
  readonly results: readonly { readonly name: string; readonly now: string }[]
  readonly changes: readonly ReportChange[]
  readonly problem: string | undefined
  readonly moved: readonly MovedInput[]
  readonly lost: readonly { readonly name: string; readonly why: string }[]
}
const plainOf = (value: Written) => (typeof value === 'object' && value !== null ? value.text : value)
function writtenIn(text: string, reading: Reading): Written {
  const { value } = readKeyed(text, reading)
  return typeof value === 'string' && value.startsWith('=') ? { kind: 'text', text } : value
}
function whyStopped(book: WorkbookReader, changes: readonly ReportChange[]): string | undefined {
  if (changes.length > mostReportInputs) return `Change at most ${mostReportInputs} inputs in one report`
  for (const { name, sheet: id, spot, value } of changes) {
    const sheet = book.sheet(id),
      judged = sheet === undefined ? undefined : judgeTyped(book, sheet, spot, { value: plainOf(value) })
    if (judged?.kind === 'stop') return `${name}: ${judged.message}`
  }
  return undefined
}
export function reportForm(book: WorkbookReader, { inputs, results }: ReportHere, drafts: ReportDrafts): ReportForm {
  const changes: ReportChange[] = [],
    moved: MovedInput[] = [],
    shown = inputs.flatMap((input) => {
      const { name, at, spot, cell } = input,
        sheet = book.sheet(input.sheet)
      if (sheet === undefined) return []
      const reading = readingAt(book, sheet, spot),
        text = textForTyping(shownValue(cell), false, reading),
        draft = drafts.get(name)
      if (draft !== undefined && draft.text !== text) {
        changes.push({ ...input, value: writtenIn(draft.text, reading) })
        if (draft.from !== text) moved.push({ name, now: text, mine: draft.text })
      }
      return [{ name, at, text: draft?.text ?? text }]
    }),
    lost = [...drafts.keys()].flatMap((name) => {
      if (inputs.some((input) => input.name === name)) return []
      const isResult = results.some((result) => result.name === name)
      return [{ name, why: isResult ? 'holds a formula now' : 'is no longer the name of one cell' }]
    })
  return {
    inputs: shown,
    results: results.map(({ name, cell }) => ({ name, now: shownText(book, cell) })),
    changes,
    problem: whyStopped(book, changes),
    moved,
    lost,
  }
}
export function resultsWith(
  book: WorkbookReader,
  results: readonly ReportCell[],
  changes: readonly ReportChange[],
): readonly string[] | undefined {
  const calculator = calculatorOf(book)
  if (calculator === undefined) return undefined
  calculator.readAhead()
  const supposed = changes.map(({ sheet, row, column, value }) => ({ sheet, row, column, value: plainOf(value) }))
  return calculator.suppose(supposed, () =>
    results.map(({ sheet, row, column, cell }) => {
      const node = calculator.workings.cells.keyed(sheet, row, column, true)
      return cell === undefined || node?.usable !== true
        ? 'Not known'
        : shownText(book, { ...cell, result: { state: 'calculated', value: node.value } })
    }),
  )
}
export const withoutDraft = (drafts: ReportDrafts, name: string): ReportDrafts =>
  new Map([...drafts].filter(([other]) => other !== name))
export const withDraft = (drafts: ReportDrafts, name: string, { text, from }: ReportDraft): ReportDrafts =>
  text === from ? withoutDraft(drafts, name) : new Map([...drafts, [name, { text, from }]])
