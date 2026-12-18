import { calculatorOf } from '../calculator/calculate.ts'
import { CellNode, steps } from '../calculator/cell-node.ts'
import { Cells } from '../calculator/cells.ts'
import { Desktop } from '../calculator/desktop.ts'
import { Evaluation } from '../calculator/evaluation.ts'
import { referencesIn } from '../calculator/formula-text.ts'
import { Reads } from '../calculator/reads.ts'
import { Ripple } from '../calculator/ripple.ts'
import { Standing } from '../calculator/standing.ts'
import { momentIn } from '../calculator/today.ts'
import type { Formula, Scalar } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export interface AskedAt { readonly sheet: SheetId; readonly row: number; readonly column: number }
interface Seat { readonly cells: Cells; readonly desk: Desktop; readonly evaluation: Evaluation }
const readsSpill = ({ parts }: Formula): boolean => parts.some((part, i) => typeof part === 'string' && part.startsWith('#') && i > 0 && typeof parts[i - 1] !== 'string')

export class FormulaAnswers {
  readonly #book: WorkbookReader
  #seat: Seat | undefined
  constructor(book: WorkbookReader) { this.#book = book }
  readonly changed = (): void => { this.#seat = undefined }
  readonly ask = (formula: Formula, { sheet, row, column }: AskedAt): Scalar | undefined => {
    const { cells, desk, evaluation } = this.#seat ??= this.#sitDown(), number = cells.numberOf(sheet), on = number === undefined ? undefined : cells.sheet(number), rowKey = on?.rows.keyAt(row), columnKey = on?.columns.keyAt(column)
    if (number === undefined || rowKey === undefined || columnKey === undefined || readsSpill(formula)) return undefined
    const asked: Formula = { ...formula, kind: 'dynamic' }, node = new CellNode({ id: -1, sheet: number, row, column, sheetId: sheet, rowKey, columnKey })
    node.kind = 'plain'
    node.program = { pattern: desk.programs.pattern(asked), references: referencesIn(asked).map((r) => desk.programs.reference(r, number, { down: 0, right: 0 })), text: '' }
    node.step = steps.waiting
    evaluation.begin('editing', this.#book.calculation, false)
    evaluation.run([node])
    evaluation.drop(node)
    desk.forgetCell(node)
    return node.state === 'calculated' ? node.value : undefined
  }
  #sitDown(): Seat {
    const live = calculatorOf(this.#book)?.workings, cells = live?.cells ?? new Cells(this.#book), evaluation = new Evaluation(this.#book.calculation), desk = new Desktop(this.#book, evaluation, cells), { day, date1904 } = this.#book.calculation
    desk.moment = live?.desk.moment ?? (day === undefined ? undefined : momentIn(day, date1904))
    evaluation.sitAt(desk, new Reads(cells, desk, evaluation, new Standing(cells, new Ripple(cells))))
    return { cells, desk, evaluation }
  }
}
