import { Schema } from 'effect'
import { formulaKinds, type Area, type Formula, type FormulaPart, type Reference } from './cell.ts'
import { addAll } from './extremes.ts'
import { columnKey, rowKey, SheetId, type ColumnKey, type RowKey } from './ids.ts'

const forms = ['cell', 'range', 'rows', 'columns'] as const,
  numbersInReference = 7
class Words {
  readonly #known = new Map<string, number>()
  readonly #all: string[] = []
  readonly #sheets: SheetId[] = []
  numberOf(text: string): number {
    const known = this.#known.get(text)
    if (known !== undefined) return known
    this.#known.set(text, this.#all.length)
    return this.#all.push(text) - 1
  }
  at(number: number): string {
    return this.#all[number] ?? ''
  }
  sheet(number: number): SheetId | undefined {
    return number < 0 ? undefined : (this.#sheets[number] ??= Schema.decodeUnknownSync(SheetId)(this.at(number)))
  }
}

export class FormulaShape {
  readonly #kind: Formula['kind']
  readonly #code: readonly number[]
  readonly #words: Words
  #starts: readonly number[] | undefined
  constructor(code: readonly number[], words: Words) {
    this.#kind = formulaKinds[code[0] ?? 0] ?? 'plain'
    this.#code = code
    this.#words = words
  }
  get kind(): Formula['kind'] {
    return this.#kind
  }
  get references(): number {
    return this.#placesInCode().length
  }
  #placesInCode(): readonly number[] {
    if (this.#starts !== undefined) return this.#starts
    const starts: number[] = [],
      code = this.#code
    for (let i = code[1] === 1 ? 6 : 2; i < code.length;) {
      if ((code[i] ?? 0) < 0) {
        i++
        continue
      }
      starts.push(i)
      i += numbersInReference
    }
    return (this.#starts = starts)
  }
  cellAt(at: number): number {
    const start = this.#placesInCode()[at] ?? -1,
      marks = this.#code[start] ?? -1
    return marks < 0 || (marks & 3) !== 0 || (this.#code[start + 2] ?? -1) >= 0 ? -1 : start
  }
  sheetFrom(cell: number): SheetId | undefined {
    return this.#words.sheet(this.#code[cell + 1] ?? -1)
  }
  fixedFrom(cell: number): { readonly row: boolean; readonly column: boolean } {
    const marks = this.#code[cell] ?? 0
    return { row: (marks & 4) !== 0, column: (marks & 8) !== 0 }
  }
  rowFrom(cell: number, row: RowKey): RowKey {
    return rowKey((this.#code[cell + 3] ?? 0) + (((this.#code[cell] ?? 0) & 4) === 0 ? row : 0))
  }
  columnFrom(cell: number, column: ColumnKey): ColumnKey {
    return columnKey((this.#code[cell + 4] ?? 0) + (((this.#code[cell] ?? 0) & 8) === 0 ? column : 0))
  }
  referenceAt(at: number, row: RowKey, column: ColumnKey): Reference | undefined {
    const start = this.#placesInCode()[at]
    return start === undefined ? undefined : this.#referenceFrom(start, row, column)
  }
  hasCode(code: readonly number[]): boolean {
    return this.#code.length === code.length && this.#code.every((n, i) => n === code[i])
  }
  at(row: RowKey, column: ColumnKey): Formula {
    const partsAt = (): readonly FormulaPart[] => this.partsAt(row, column)
    let parts: readonly FormulaPart[] | undefined
    return {
      kind: this.#kind,
      get parts() {
        return (parts ??= partsAt())
      },
      area: this.#code[1] === 1 ? this.#areaAt(2, 0, row, column) : undefined,
    }
  }
  #areaAt(from: number, fixed: number, row: RowKey, column: ColumnKey): Area {
    const code = this.#code,
      down = (fixed & 1) === 0 ? row : 0,
      right = (fixed & 2) === 0 ? column : 0,
      downTo = (fixed & 4) === 0 ? row : 0,
      rightTo = (fixed & 8) === 0 ? column : 0
    return {
      fromRow: rowKey((code[from] ?? 0) + down),
      fromColumn: columnKey((code[from + 1] ?? 0) + right),
      toRow: rowKey((code[from + 2] ?? 0) + downTo),
      toColumn: columnKey((code[from + 3] ?? 0) + rightTo),
    }
  }
  #referenceFrom(start: number, row: RowKey, column: ColumnKey): Reference {
    const code = this.#code,
      marks = code[start] ?? 0,
      fixed = marks >> 2
    return {
      sheet: this.#words.sheet(code[start + 1] ?? -1),
      lastSheet: this.#words.sheet(code[start + 2] ?? -1),
      shape: forms[marks & 3] ?? 'cell',
      area: this.#areaAt(start + 3, fixed, row, column),
      fixed: {
        fromRow: (fixed & 1) > 0,
        fromColumn: (fixed & 2) > 0,
        toRow: (fixed & 4) > 0,
        toColumn: (fixed & 8) > 0,
      },
    }
  }
  partsAt(row: RowKey, column: ColumnKey): readonly FormulaPart[] {
    const code = this.#code,
      parts: FormulaPart[] = []
    for (let i = code[1] === 1 ? 6 : 2; i < code.length;) {
      const marks = code[i++] ?? 0
      if (marks < 0) {
        parts.push(this.#words.at(-1 - marks))
        continue
      }
      parts.push(this.#referenceFrom(i - 1, row, column))
      i += numbersInReference - 1
    }
    return parts
  }
}
export class FormulaShapes {
  readonly #words = new Words()
  readonly #known = new Map<number, FormulaShape[]>()
  of({ kind, parts, area }: Formula, row: RowKey, column: ColumnKey): FormulaShape {
    const code = [formulaKinds.indexOf(kind), area === undefined ? 0 : 1]
    if (area !== undefined) addAll(code, placed(area, 0, row, column))
    for (const part of parts) {
      if (typeof part === 'string') {
        code.push(-1 - this.#words.numberOf(part))
        continue
      }
      const { fixed, sheet, lastSheet } = part,
        marks =
          Number(fixed.fromRow) + Number(fixed.fromColumn) * 2 + Number(fixed.toRow) * 4 + Number(fixed.toColumn) * 8
      code.push(
        marks * 4 + forms.indexOf(part.shape),
        sheet === undefined ? -1 : this.#words.numberOf(sheet),
        lastSheet === undefined ? -1 : this.#words.numberOf(lastSheet),
      )
      addAll(code, placed(part.area, marks, row, column))
    }
    let print = 17
    for (const n of code) print = (Math.imul(print, 31) + n) | 0
    const alike = this.#known.get(print),
      known = alike?.find((shape) => shape.hasCode(code))
    if (known !== undefined) return known
    const made = new FormulaShape(code, this.#words)
    if (alike === undefined) this.#known.set(print, [made])
    else alike.push(made)
    return made
  }
}
const placed = (area: Area, fixed: number, row: RowKey, column: ColumnKey): readonly number[] => [
  area.fromRow - ((fixed & 1) === 0 ? row : 0),
  area.fromColumn - ((fixed & 2) === 0 ? column : 0),
  area.toRow - ((fixed & 4) === 0 ? row : 0),
  area.toColumn - ((fixed & 8) === 0 ? column : 0),
]
