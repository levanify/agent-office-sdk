import { Result } from 'effect'
import { readAs } from '@office/core'
import { readXml } from '@office/ooxml'
import { meaningOf } from './xml-meaning.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import { bindSheet, withoutBound } from '../calculator/formula-tokens.ts'
import { loadFormula, storeFormula } from '../calculator/formula-text.ts'
import { StoredFormula, type Area, type Formula, type FormulaPart, type Reference } from '../model/cell.ts'
import { SheetId, columnKey, rowKey, type ColumnKey, type RowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const quoted = /("(?:[^"]|"")*"|'(?:[^']|'')*')/
const evenly = (text: string): string =>
  text
    .split(quoted)
    .map((piece, i) =>
      i % 2 === 1
        ? piece
        : piece.replace(/\s+/g, '').toUpperCase().replaceAll('TRUE()', 'TRUE').replaceAll('FALSE()', 'FALSE'),
    )
    .join('')
const rowNames: ReadonlySet<string> = new Set(['fromRow', 'toRow', 'row']),
  columnNames: ReadonlySet<string> = new Set(['fromColumn', 'toColumn', 'column'])

const modelled: ReadonlySet<string> = new Set(['priority', 'dxfId', 'id', 'xr:uid', 'uid', 'ref', 'sqref'])
const quietly = (xml: string): string =>
  JSON.stringify(
    meaningOf(readXml(xml), {
      attributes: (name, of) => modelled.has(name) || of === 'cfRule',
      words: new Set(['formula', 'f', 'sqref']),
    }),
  )

export class Crossing {
  readonly #from: WorkbookReader
  readonly #to: WorkbookReader
  readonly #sheets: ReadonlyMap<SheetId, SheetId>
  readonly #books: ReadonlyMap<string, string>
  constructor(
    from: WorkbookReader,
    to: WorkbookReader,
    sheets: ReadonlyMap<SheetId, SheetId>,
    books: ReadonlyMap<string, string> = new Map(),
  ) {
    this.#from = from
    this.#to = to
    this.#sheets = sheets
    this.#books = books
  }
  readonly sheet = (id: SheetId): { readonly from: SheetReader; readonly to: SheetReader } | undefined => {
    const from = this.#from.sheet(id),
      there = this.#sheets.get(id),
      to = there === undefined ? undefined : this.#to.sheet(there)
    return from === undefined || to === undefined ? undefined : { from, to }
  }
  readonly row = (home: SheetId, key: number): RowKey | undefined => {
    const its = this.sheet(home),
      at = its?.from.rows.positionOf(rowKey(key))
    return at === undefined ? undefined : its?.to.rows.keyAt(at)
  }
  readonly column = (home: SheetId, key: number): ColumnKey | undefined => {
    const its = this.sheet(home),
      at = its?.from.columns.positionOf(columnKey(key))
    return at === undefined ? undefined : its?.to.columns.keyAt(at)
  }
  readonly area = (home: SheetId, area: Area): Area | undefined => {
    const its = this.sheet(home),
      box = its === undefined ? undefined : boxIn(its.from, area)
    return its === undefined || box === undefined ? undefined : areaIn(its.to, box)
  }
  readonly formula = (home: SheetId, formula: Formula): Formula => {
    const parts: FormulaPart[] = []
    for (const part of formula.parts) {
      const next = typeof part === 'string' ? this.#words(part) : (this.#reference(home, part) ?? '#REF!'),
        before = parts.at(-1)
      if (typeof next === 'string' && typeof before === 'string') parts[parts.length - 1] = before + next
      else parts.push(next)
    }
    return { kind: formula.kind, parts, area: formula.area === undefined ? undefined : this.area(home, formula.area) }
  }
  readonly said = (home: SheetId, formula: Formula): string => {
    const crossed = this.formula(home, formula),
      area = formula.kind === 'dynamic' ? undefined : crossed.area
    return `${formula.kind === 'dynamic' ? 'plain' : formula.kind}|${storeFormula({ ...crossed, parts: crossed.parts.map((p) => (typeof p === 'string' ? evenly(p) : p)) }).text}|${JSON.stringify(area ?? null)}`
  }
  readonly value = (home: SheetId, value: unknown): unknown => {
    if (Array.isArray(value)) return value.map((item: unknown) => this.value(home, item))
    if (typeof value !== 'object' || value === null) return value
    const stored = readAs(StoredFormula, value)
    if (Result.isSuccess(stored)) {
      const { kind, parts, area } = this.formula(home, loadFormula(stored.success))
      return { ...storeFormula({ kind, parts, area: undefined }), ...(area === undefined ? {} : { area }) }
    }
    const out: [string, unknown][] = []
    for (const [name, its] of new Map<string, unknown>(Object.entries(value))) {
      const next = this.#field(home, name, its)
      if (next !== undefined) out.push([name, next])
    }
    return Object.fromEntries(out)
  }
  readonly canonical = (home: SheetId, value: unknown): unknown => {
    if (Array.isArray(value)) return value.map((item: unknown) => this.canonical(home, item))
    if (typeof value !== 'object' || value === null) return value
    const stored = readAs(StoredFormula, value)
    if (Result.isSuccess(stored)) return this.said(home, loadFormula(stored.success))
    return [...new Map<string, unknown>(Object.entries(value))]
      .flatMap(([name, its]): readonly (readonly [string, unknown])[] => {
        const next =
          name === 'kept' && typeof its === 'string'
            ? quietly(its)
            : typeof its === 'number' || name === 'rowBreaks' || name === 'columnBreaks'
              ? this.#field(home, name, its)
              : this.canonical(home, its)
        return next === undefined ? [] : [[name, next]]
      })
      .sort(([a], [b]) => (a < b ? -1 : 1))
  }
  readonly isForeign = (formula: Formula): boolean =>
    formula.parts.some(
      (p) =>
        typeof p === 'string' &&
        [...p.matchAll(/\[(\d+)\]/g)].some(([, n]) => n !== undefined && n !== '0' && !this.#books.has(n)),
    )
  #field(home: SheetId, name: string, its: unknown): unknown {
    if (typeof its === 'number')
      return rowNames.has(name) ? this.row(home, its) : columnNames.has(name) ? this.column(home, its) : its
    if (Array.isArray(its) && (name === 'rowBreaks' || name === 'columnBreaks'))
      return its.flatMap((n: unknown) => {
        const next = typeof n !== 'number' ? undefined : name === 'rowBreaks' ? this.row(home, n) : this.column(home, n)
        return next === undefined ? [] : [next]
      })
    return this.value(home, its)
  }
  #words(text: string): string {
    return this.#booksIn(
      withoutBound(text, (id, name) => {
        const there = this.#sheets.get(id)
        return there === undefined ? '#REF!' : `'${bindSheet(there)}'!${name}`
      }),
    )
  }
  #booksIn(text: string): string {
    return this.#books.size === 0
      ? text
      : text.replace(/\[(\d+)\]/g, (all, number: string) => {
          const there = this.#books.get(number)
          return there === undefined ? all : `[${there}]`
        })
  }
  #reference(home: SheetId, { sheet, lastSheet, shape, area, fixed }: Reference): Reference | undefined {
    const on = sheet ?? home,
      next = this.area(on, area),
      to = sheet === undefined ? undefined : this.#sheets.get(sheet),
      last = lastSheet === undefined ? undefined : this.#sheets.get(lastSheet),
      its = this.sheet(on)
    if (
      next === undefined ||
      its === undefined ||
      (sheet !== undefined && to === undefined) ||
      (lastSheet !== undefined && last === undefined)
    )
      return undefined
    const box = shape === 'range' ? boxIn(its.from, area) : undefined,
      whole =
        box === undefined
          ? shape
          : box.fromRow === 1 && box.toRow === its.from.rows.length
            ? 'columns'
            : box.fromColumn === 1 && box.toColumn === its.from.columns.length
              ? 'rows'
              : shape
    return {
      sheet: to,
      lastSheet: last,
      shape: whole,
      area: next,
      fixed:
        whole === shape
          ? fixed
          : {
              ...fixed,
              ...(whole === 'columns' ? { fromRow: true, toRow: true } : { fromColumn: true, toColumn: true }),
            },
    }
  }
}
