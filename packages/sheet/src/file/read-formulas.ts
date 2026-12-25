import { isRefusal } from '@office/core'
import {
  fileFormula,
  loadFormula,
  moveFormula,
  readFormula,
  RepeatedFormulas,
  storeFormula,
} from '../calculator/formula-text.ts'
import type { Area, Formula, StoredFormula } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { areaIn, type View } from './places.ts'

export interface FormulaTag {
  readonly kind: string
  readonly area: Area | undefined
  readonly group: string | undefined
  readonly table:
    { readonly both: boolean; readonly row: boolean; readonly first: string; readonly second: string } | undefined
}
const attributeIn = (tag: string, name: string): string | undefined => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1]
const yes = (text: string | undefined): boolean => text === '1' || text === 'true'
export const goneInput = '#REF!'
const inputIn = (tag: string, which: 1 | 2): string =>
  yes(attributeIn(tag, `del${which}`)) ? goneInput : (attributeIn(tag, `r${which}`) ?? '')
export function readFormulaTag(tag: string): FormulaTag {
  const kind = attributeIn(tag, 't') ?? 'normal'
  return {
    kind,
    area: areaIn(attributeIn(tag, 'ref')),
    group: kind === 'shared' ? attributeIn(tag, 'si') : undefined,
    table:
      kind === 'dataTable'
        ? {
            both: yes(attributeIn(tag, 'dt2D')),
            row: yes(attributeIn(tag, 'dtr')),
            first: inputIn(tag, 1),
            second: inputIn(tag, 2),
          }
        : undefined,
  }
}
export function tableText({ both, row, first, second }: NonNullable<FormulaTag['table']>): string {
  return both ? `TABLE(${first},${second})` : row ? `TABLE(${first},)` : `TABLE(,${first})`
}

export class FormulaReader {
  readonly #book: WorkbookReader
  readonly #unreadable = new Map<string, number>()
  readonly #repeated = new RepeatedFormulas()
  constructor(book: WorkbookReader) {
    this.#book = book
  }
  get unreadable(): ReadonlyMap<string, number> {
    return this.#unreadable
  }
  read(text: string, sheet: SheetReader, row: number, column: number, kind: Formula['kind'], area?: Area): Formula {
    const parts = this.#repeated.parts(text, { book: this.#book, sheet, row, column })
    if (!isRefusal(parts)) return { kind, parts, area }
    this.#unreadable.set(sheet.name, (this.#unreadable.get(sheet.name) ?? 0) + 1)
    return { kind, parts: [text], area }
  }
  moved(formula: Formula, sheet: SheetReader, rows: number, columns: number): Formula {
    return rows === 0 && columns === 0
      ? formula
      : moveFormula(formula, { rows, columns }, { book: this.#book, from: sheet, to: sheet })
  }
  stored(text: string | undefined, sheet: SheetReader, at?: Area): StoredFormula | undefined {
    if (text === undefined || text.trim() === '') return undefined
    return storeFormula(this.read(text, sheet, at?.fromRow ?? 1, at?.fromColumn ?? 1, 'plain'))
  }
}
export interface WrittenAt extends View {
  readonly row?: number
  readonly column?: number
}
export function formulaText(formula: Formula, at: WrittenAt): string {
  const [only] = formula.parts
  return formula.parts.length === 1 && typeof only === 'string' && isRefusal(readFormula(only, at))
    ? only
    : fileFormula(formula, at)
}
export const writtenFormula = (formula: StoredFormula | undefined, view: View): string | undefined =>
  formula === undefined ? undefined : formulaText(loadFormula(formula), view)
