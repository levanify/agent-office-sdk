import { Schema } from 'effect'
import { addAll } from '../model/extremes.ts'
import { KeptXml, UserText, type CommentId } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { base64, fromBase64 } from '@office/draw'
import { PictureBytes } from './step.ts'
import type { Comment, Link, LinkId, Source, SourceId } from '@office/draw'
import type { Run } from '../model/axis.ts'
import { doomed } from './runs.ts'
import { calculatorOf } from '../calculator/calculate.ts'
import { storeFormula } from '../calculator/formula-text.ts'
import type { Cell } from '../model/cell.ts'
import { index, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { LineSize, SheetPartName, SheetParts } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import {
  Sheet,
  visibilities,
  type Calculation,
  type Structure,
  type DefinedName,
  type OutsideBook,
} from '../model/workbook.ts'
import { boxIn } from '../model/boxes.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { lastingResult, lastingScalar } from './lasting.ts'
import { partSteps } from './part-steps.ts'
import { same } from './same.ts'
import type { CellWas, Content, SizeWas, Step, Swap } from './step.ts'
import { swapsBack } from './swaps.ts'
import { backwards, type Went } from './went.ts'
import { nameKind, outsideKind } from './list-kinds.ts'

export interface CellContent {
  readonly typed: Cell['typed']
  readonly rich?: Cell['rich'] | undefined
  readonly formula?: Cell['formula'] | undefined
  readonly result?: Cell['result'] | undefined
  readonly spilledFrom?: Cell['spilledFrom']
}
export const nothing: Readonly<CellContent> = { typed: null }
const holds = (cell: Cell | undefined): boolean =>
  cell !== undefined &&
  cell.spilledFrom === undefined &&
  (cell.typed !== null || cell.formula !== undefined || cell.rich !== undefined)
export function contentOf(cell: Cell | undefined): Content {
  if (cell === undefined) return {}
  if (cell.spilledFrom !== undefined)
    return {
      spilledFrom: cell.spilledFrom,
      ...(cell.result === undefined ? {} : { result: lastingResult(cell.result) }),
    }
  return {
    ...(cell.typed === null ? {} : { typed: lastingScalar(cell.typed) }),
    ...(cell.rich === undefined ? {} : { rich: cell.rich }),
    ...(cell.formula === undefined ? {} : { formula: storeFormula(cell.formula) }),
    ...(cell.result === undefined ? {} : { result: lastingResult(cell.result) }),
  }
}
export function sizeWas(book: Workbook, size: LineSize): SizeWas {
  const { style, ...rest } = size
  return style === undefined ? rest : { ...rest, look: book.style(style) }
}

class CellSteps {
  readonly sheet: SheetId
  readonly #styles: CellStyle[] = []
  readonly #numbers = new Map<number, number>()
  readonly #cells: CellWas[] = []
  constructor(sheet: SheetId) {
    this.sheet = sheet
  }
  readonly add = (
    book: Workbook,
    row: RowKey,
    column: ColumnKey,
    before: Cell | undefined,
    what: 'content' | 'style' | 'both',
  ): void => {
    const content = what === 'style' ? {} : { content: contentOf(before) },
      style = what === 'content' || before === undefined ? {} : { style: index(this.#number(book, before.style)) }
    this.#cells.push({ row, column, ...content, ...style, ...(before === undefined ? { absent: what } : {}) })
  }
  step(): Step {
    return { do: 'cells', sheet: this.sheet, styles: this.#styles, cells: [...this.#cells].reverse() }
  }
  #number(book: Workbook, style: number): number {
    const known = this.#numbers.get(style)
    if (known !== undefined) return known
    this.#styles.push(book.style(style))
    this.#numbers.set(style, this.#styles.length - 1)
    return this.#styles.length - 1
  }
}

export class Recording {
  readonly book: Workbook
  readonly #back: (Step | CellSteps)[] = []
  readonly #exact: boolean
  constructor(book: Workbook, exact: boolean) {
    this.book = book
    this.#exact = exact
  }
  steps(): readonly Step[] {
    return this.#back.map((s) => (s instanceof CellSteps ? s.step() : s)).reverse()
  }
  sheet(id: SheetId): Sheet {
    const sheet = this.book.sheet(id)
    if (sheet === undefined) throw new Error('That sheet is not in this workbook')
    return sheet
  }

  readonly content = (
    sheet: SheetId,
    row: RowKey,
    column: ColumnKey,
    next: CellContent | undefined,
    style?: number,
  ): void => {
    const here = this.sheet(sheet),
      before = here.cell(row, column),
      filled =
        next !== undefined &&
        (next.typed !== null || next.formula !== undefined || next.rich !== undefined || next.spilledFrom !== undefined)
    if (!filled && before === undefined && style === undefined) return
    if (!filled && !holds(before) && before?.spilledFrom === undefined && style === undefined) return
    if (next?.formula?.area === undefined) this.#withoutSpill(here, row, column)
    const look = style ?? before?.style ?? inheritedStyle(here, row, column)
    this.#cells(sheet).add(this.book, row, column, before, style === undefined ? 'content' : 'both')
    const plain = !filled && !this.#exact && look === inheritedStyle(here, row, column)
    this.book.putCell(
      sheet,
      row,
      column,
      plain
        ? undefined
        : {
            typed: next?.typed ?? null,
            rich: next?.rich,
            formula: next?.formula,
            result: next?.result,
            spilledFrom: next?.spilledFrom,
            style: look,
          },
    )
  }
  readonly style = (sheet: SheetId, row: RowKey, column: ColumnKey, style: number): void => {
    const here = this.sheet(sheet),
      before = here.cell(row, column),
      inherited = inheritedStyle(here, row, column)
    if (before?.style === style || (before === undefined && style === inherited && !this.#exact)) return
    this.#cells(sheet).add(this.book, row, column, before, 'style')
    if (!this.#exact && style === inherited && before?.spilledFrom === undefined && !holds(before))
      this.book.putCell(sheet, row, column, undefined)
    else
      this.book.putCell(
        sheet,
        row,
        column,
        before === undefined
          ? { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style }
          : { ...before, style },
      )
  }
  readonly cell = (sheet: SheetId, row: RowKey, column: ColumnKey, next: Cell | undefined): void => {
    const before = this.sheet(sheet).cell(row, column)
    if (before === undefined && next === undefined) return
    if (next?.formula?.area === undefined) this.#withoutSpill(this.sheet(sheet), row, column)
    this.#cells(sheet).add(this.book, row, column, before, 'both')
    this.book.putCell(sheet, row, column, next)
  }
  readonly part = <Name extends SheetPartName>(sheet: SheetId, name: Name, next: SheetParts[Name]): void => {
    const here = this.sheet(sheet),
      before = here.parts
    if (before[name] === next) return
    this.book.putPart(sheet, name, next)
    addAll(
      this.#back,
      partSteps(sheet, before, here.parts).filter((step) => !('items' in step) || step.items.length > 0),
    )
  }
  readonly rowSizes = (sheet: SheetId, next: ReadonlyMap<RowKey, LineSize | undefined>): void => {
    const items = [...next].flatMap(([row, size]) => {
      const before = this.sheet(sheet).rowSizes.get(row)
      if (same(before, size)) return []
      this.book.putRowSize(sheet, row, size)
      return [{ row, ...this.#sizes(size, before) }]
    })
    if (items.length > 0) this.#back.push({ do: 'rowSizes', sheet, items })
  }
  readonly columnSizes = (sheet: SheetId, next: ReadonlyMap<ColumnKey, LineSize | undefined>): void => {
    const items = [...next].flatMap(([column, size]) => {
      const before = this.sheet(sheet).columnSizes.get(column)
      if (same(before, size)) return []
      this.book.putColumnSize(sheet, column, size)
      return [{ column, ...this.#sizes(size, before) }]
    })
    if (items.length > 0) this.#back.push({ do: 'columnSizes', sheet, items })
  }
  readonly insertRows = (sheet: SheetId, before: RowKey, rows: readonly Run<'RowKey'>[], forget: boolean): void => {
    const fill = this.book.insertRows(sheet, before, rows)
    this.#back.push({ do: 'rowsOut', sheet, rows, fill, forget })
  }
  readonly insertColumns = (
    sheet: SheetId,
    before: ColumnKey,
    columns: readonly Run<'ColumnKey'>[],
    forget: boolean,
  ): void => {
    const fill = this.book.insertColumns(sheet, before, columns)
    this.#back.push({ do: 'columnsOut', sheet, columns, fill, forget })
  }
  readonly removeRows = (
    sheet: SheetId,
    rows: readonly Run<'RowKey'>[],
    fill: readonly Run<'RowKey'>[],
    forget: boolean,
    before: RowKey,
  ): void => {
    const gone = doomed(rows)
    for (const [row, line] of this.sheet(sheet).filledRows)
      if (gone(row)) for (const column of line.keys()) this.cell(sheet, row, column, undefined)
    this.book.removeRows(sheet, rows, fill, forget)
    this.#back.push({ do: 'rowsIn', sheet, before, rows })
  }
  readonly removeColumns = (
    sheet: SheetId,
    columns: readonly Run<'ColumnKey'>[],
    fill: readonly Run<'ColumnKey'>[],
    forget: boolean,
    before: ColumnKey,
  ): void => {
    const gone = doomed(columns)
    for (const [row, line] of this.sheet(sheet).filledRows)
      for (const column of line.keys()) if (gone(column)) this.cell(sheet, row, column, undefined)
    this.book.removeColumns(sheet, columns, fill, forget)
    this.#back.push({ do: 'columnsIn', sheet, before, columns })
  }
  readonly names = (next: readonly DefinedName[]): void => {
    if (next.length === this.book.names.length && next.every((name, i) => name === this.book.names[i])) return
    const items = swapsBack(this.book.putNames(next), next, nameKind)
    if (items.length > 0) this.#back.push({ do: 'names', items })
  }
  readonly outside = (next: readonly OutsideBook[]): void => {
    const items = swapsBack(this.book.putOutside(next), next, outsideKind)
    if (items.length > 0) this.#back.push({ do: 'outside', items })
  }
  readonly structure = (next: Structure | null): void => {
    this.#back.push({ do: 'structure', from: next, to: this.book.putStructure(next) })
  }
  readonly calculation = (next: Calculation): void => {
    this.#back.push({ do: 'calculation', from: next, to: this.book.putCalculation(next) })
  }
  readonly title = (next: UserText): void => {
    this.#back.push({ do: 'title', from: next, to: Schema.decodeUnknownSync(UserText)(this.book.rename(next)) })
  }
  readonly rename = (
    id: SheetId,
    next: { readonly name: UserText; readonly visibility: (typeof visibilities)[number] },
  ): void => {
    const sheet = this.sheet(id),
      to = { name: Schema.decodeUnknownSync(UserText)(sheet.name), visibility: sheet.visibility }
    if (same(to, next)) return
    sheet.rename(next.name)
    sheet.show(next.visibility)
    this.book.renamed()
    this.#back.push({ do: 'self', sheet: id, from: next, to })
  }
  readonly addSheet = (sheet: Sheet, after: SheetId | null, origin: 'add' | 'copy' = 'add'): void => {
    this.book.putSheets(placed(this.book.sheets, sheet, after))
    this.#back.push({ do: 'sheetOut', sheet: sheet.id, ...(origin === 'copy' ? { copied: true as const } : {}) })
  }
  readonly moveSheet = (id: SheetId, after: SheetId | null): void => {
    const sheet = this.sheet(id),
      before = beforeIn(this.book.sheets, id)
    this.book.putSheets(
      placed(
        this.book.sheets.filter((s) => s !== sheet),
        sheet,
        after,
      ),
    )
    this.#back.push({ do: 'sheetMoved', sheet: id, after: before })
  }
  readonly removeSheet = (id: SheetId, copied?: true): void => {
    const sheet = this.sheet(id),
      after = beforeIn(this.book.sheets, id),
      cells = new CellSteps(id)
    for (const [row, line] of sheet.filledRows)
      for (const [column, cell] of line) cells.add(this.book, row, column, cell, 'both')
    const content = cells.step()
    if (content.do !== 'cells') return
    this.book.putSheets(this.book.sheets.filter((s) => s !== sheet))
    this.#back.push({
      do: 'sheetIn',
      after,
      ...(copied === true ? { copied } : {}),
      sheet: {
        id,
        name: Schema.decodeUnknownSync(UserText)(sheet.name),
        visibility: sheet.visibility,
        ...(sheet.part === undefined ? {} : { part: Schema.decodeUnknownSync(UserText)(sheet.part) }),
        parts: sheet.parts,
        rows: sheet.rows.runs,
        columns: sheet.columns.runs,
        rowSizes: [...sheet.rowSizes].map(([row, size]) => ({ row, size: sizeWas(this.book, size) })),
        columnSizes: [...sheet.columnSizes].map(([column, size]) => ({ column, size: sizeWas(this.book, size) })),
        content: { styles: content.styles, cells: content.cells },
      },
    })
  }
  readonly comments = (changes: readonly (readonly [CommentId, Comment | undefined])[]): void => {
    this.#margin(changes, this.book.margin.putComment, (items) => ({ do: 'comments', items }))
  }
  readonly citedLinks = (changes: readonly (readonly [LinkId, Link | undefined])[]): void => {
    this.#margin(changes, this.book.margin.putLink, (items) => ({ do: 'citedLinks', items }))
  }
  readonly sources = (changes: readonly (readonly [SourceId, Source | undefined])[]): void => {
    this.#margin(changes, this.book.margin.putSource, (items) => ({ do: 'sources', items }))
  }
  readonly results = (sheet: SheetId, cells: Extract<Step, { readonly do: 'results' }>['cells']): void => {
    const was = cells.map(({ row, column }) => {
      const { value, reads } = calculatorOf(this.book)?.savedAnswer({ sheet, row, column }) ?? {}
      return {
        row,
        column,
        ...(value === undefined ? {} : { value: lastingScalar(value) }),
        ...(reads === undefined ? {} : { reads: Schema.decodeUnknownSync(UserText)(reads) }),
      }
    })
    this.book.offer(cells.map(({ row, column, value, reads }) => ({ sheet, row, column, value, reads })))
    this.#back.push({ do: 'results', sheet, cells: was })
  }
  readonly picture = (path: UserText, next: Extract<Step, { readonly do: 'picture' }>['to']): void => {
    const before = this.book.putKept(path, next === undefined ? undefined : fromBase64(next))
    this.#back.push({
      do: 'picture',
      path,
      ...(before === undefined ? {} : { to: Schema.decodeUnknownSync(PictureBytes)(base64(before)) }),
    })
  }
  readonly kept = (path: UserText, next: KeptXml | undefined): void => {
    const before = this.book.putKept(path, next === undefined ? undefined : bytesOfText(next))
    this.#back.push({
      do: 'kept',
      path,
      ...(next === undefined ? {} : { from: next }),
      ...(before === undefined ? {} : { to: Schema.decodeUnknownSync(KeptXml)(textOfBytes(before)) }),
    })
  }
  readonly went = ({ sheet, onto, sorted, parts }: Went): void => {
    this.#back.push({ do: 'went', ...backwards({ sheet, onto, ...(sorted === undefined ? {} : { sorted }), parts }) })
  }
  #withoutSpill(sheet: Sheet, row: RowKey, column: ColumnKey): void {
    const area = this.#exact ? undefined : sheet.cell(row, column)?.formula?.area,
      box = area === undefined ? undefined : boxIn(sheet, area)
    for (let at = box?.fromRow ?? 1; at <= (box?.toRow ?? 0); at++) {
      const key = sheet.rows.keyAt(at)
      for (const [c, { spilledFrom }] of key === undefined ? [] : [...(sheet.cellsIn(key) ?? [])])
        if (key !== undefined && spilledFrom?.row === row && spilledFrom.column === column)
          this.content(sheet.id, key, c, undefined)
    }
  }
  #margin<Id, T>(
    changes: readonly (readonly [Id, T | undefined])[],
    put: (id: Id, next: T | undefined) => T | undefined,
    step: (items: readonly Swap<T>[]) => Step,
  ): void {
    const items = changes.map(([id, from]): Swap<T> => ({ from, to: put(id, from) }))
    if (items.length > 0) this.#back.push(step(items))
  }
  #sizes(from: LineSize | undefined, to: LineSize | undefined): { readonly from?: SizeWas; readonly to?: SizeWas } {
    return {
      ...(from === undefined ? {} : { from: sizeWas(this.book, from) }),
      ...(to === undefined ? {} : { to: sizeWas(this.book, to) }),
    }
  }
  #cells(sheet: SheetId): CellSteps {
    const last = this.#back.at(-1)
    if (last instanceof CellSteps && last.sheet === sheet) return last
    const next = new CellSteps(sheet)
    this.#back.push(next)
    return next
  }
}
const beforeIn = (sheets: readonly Sheet[], id: SheetId): SheetId | null =>
  sheets[sheets.findIndex((s) => s.id === id) - 1]?.id ?? null
function placed(sheets: readonly Sheet[], sheet: Sheet, after: SheetId | null): readonly Sheet[] {
  const found = sheets.findIndex((s) => s.id === after),
    at = after === null ? 0 : found < 0 ? sheets.length : found + 1
  return [...sheets.slice(0, at), sheet, ...sheets.slice(at)]
}
