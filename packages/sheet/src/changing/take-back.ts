import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import { loadFormula } from '../calculator/formula-text.ts'
import { Axis } from '../model/axis.ts'
import type { Cell } from '../model/cell.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { CellStyle } from '../model/style.ts'
import { Sheet } from '../model/workbook.ts'
import { Comment, Link, Source } from '@office/draw'
import {
  drawingKind,
  formatRuleKind,
  inputRuleKind,
  linkKind,
  mergeKind,
  nameKind,
  noteKind,
  outsideKind,
  readCalculation,
  readFilter,
  readPage,
  readProtection,
  readView,
  sparklineKind,
  scenarioKind,
  pivotKind,
  tableKind,
} from './list-kinds.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { Recording, sizeWas, type CellContent } from './recording.ts'
import { below } from './runs.ts'
import { backIn } from './same.ts'
import { SizeWas, type CellWas, type Content, type SheetWhole, type Step, type Swap } from './step.ts'
import { withSwaps } from './swaps.ts'

export function takeBack(to: Recording, steps: readonly Step[]): void {
  for (const step of steps) back(to, step)
}

export const loadContent = ({ typed, rich, formula, result, spilledFrom }: Content): CellContent => ({
  typed: typed ?? null,
  rich,
  formula: formula === undefined ? undefined : loadFormula(formula),
  result,
  spilledFrom,
})
const loadCell = (content: Content | undefined, style: number): Cell => {
  const { typed, rich, formula, result, spilledFrom } = loadContent(content ?? {})
  return { typed, rich, formula, result, spilledFrom, style }
}
const sizeFrom = (book: Workbook, { look, ...size }: SizeWas): LineSize =>
  look === undefined ? size : { ...size, style: Schema.decodeUnknownSync(Amount)(book.numberOfStyle(look)) }

function cells(to: Recording, sheet: SheetId, styles: readonly CellStyle[], list: readonly CellWas[]): void {
  const numbers = styles.map(to.book.numberOfStyle),
    here = to.sheet(sheet)
  for (const { row, column, content, style, absent } of list) {
    const now = here.cell(row, column),
      number = style === undefined ? undefined : numbers[style]
    if (absent === 'both') to.cell(sheet, row, column, undefined)
    else if (absent === 'content') {
      if (now !== undefined && now.style === inheritedStyle(here, row, column)) to.cell(sheet, row, column, undefined)
      else to.content(sheet, row, column, undefined)
    } else if (absent === 'style') {
      if (now !== undefined && now.typed === null && now.formula === undefined && now.rich === undefined)
        to.cell(sheet, row, column, undefined)
      else to.style(sheet, row, column, inheritedStyle(here, row, column))
    } else if (content === undefined) {
      if (number !== undefined) to.style(sheet, row, column, number)
    } else if (number === undefined) to.content(sheet, row, column, loadContent(content))
    else to.cell(sheet, row, column, loadCell(content, number))
  }
}
function wholeSheet(book: Workbook, whole: SheetWhole): Sheet {
  const sheet = new Sheet(
      whole.id,
      whole.name,
      whole.parts,
      { rows: new Axis(rowKey, whole.rows), columns: new Axis(columnKey, whole.columns) },
      whole.part,
    ),
    numbers = whole.content.styles.map(book.numberOfStyle)
  sheet.show(whole.visibility)
  for (const { row, size } of whole.rowSizes) sheet.putRowSize(row, sizeFrom(book, size))
  for (const { column, size } of whole.columnSizes) sheet.putColumnSize(column, sizeFrom(book, size))
  for (const { row, column, content, style } of whole.content.cells)
    sheet.putCell(row, column, loadCell(content, style === undefined ? 0 : (numbers[style] ?? 0)))
  return sheet
}
function size(
  book: Workbook,
  now: LineSize | undefined,
  { from, to }: { readonly from?: SizeWas | undefined; readonly to?: SizeWas | undefined },
): LineSize | undefined {
  if (to === undefined) return undefined
  return sizeFrom(
    book,
    now === undefined || from === undefined
      ? to
      : backIn(sizeWas(book, now), from, to, (v) => Schema.decodeUnknownSync(SizeWas)(v)),
  )
}
const margin = <T extends { readonly id: Id }, Id>(
  list: readonly T[],
  items: readonly Swap<T>[],
  read: (value: unknown) => T,
): readonly (readonly [Id, T | undefined])[] =>
  items.flatMap(({ from, to }) => {
    const id = (from ?? to)?.id,
      now = list.find((x) => x.id === id)
    return id === undefined
      ? []
      : [[id, to === undefined || from === undefined || now === undefined ? to : backIn(now, from, to, read)] as const]
  })
function back(to: Recording, step: Step): void {
  const { book } = to
  switch (step.do) {
    case 'cells':
      cells(to, step.sheet, step.styles, step.cells)
      return
    case 'rowsIn':
      to.insertRows(step.sheet, step.before, step.rows, false)
      return
    case 'rowsOut':
      to.removeRows(step.sheet, step.rows, step.fill, step.forget, below(to.sheet(step.sheet).rows, step.rows))
      return
    case 'columnsIn':
      to.insertColumns(step.sheet, step.before, step.columns, false)
      return
    case 'columnsOut':
      to.removeColumns(
        step.sheet,
        step.columns,
        step.fill,
        step.forget,
        below(to.sheet(step.sheet).columns, step.columns),
      )
      return
    case 'rowSizes': {
      const here = to.sheet(step.sheet)
      to.rowSizes(step.sheet, new Map(step.items.map((x) => [x.row, size(book, here.rowSizes.get(x.row), x)])))
      return
    }
    case 'columnSizes': {
      const here = to.sheet(step.sheet)
      to.columnSizes(
        step.sheet,
        new Map(step.items.map((x) => [x.column, size(book, here.columnSizes.get(x.column), x)])),
      )
      return
    }
    case 'merges':
      to.part(step.sheet, 'merges', withSwaps(to.sheet(step.sheet).parts.merges, step.items, mergeKind))
      return
    case 'links':
      to.part(step.sheet, 'links', withSwaps(to.sheet(step.sheet).parts.links, step.items, linkKind))
      return
    case 'inputRules':
      to.part(step.sheet, 'inputRules', withSwaps(to.sheet(step.sheet).parts.inputRules, step.items, inputRuleKind))
      return
    case 'formatRules':
      to.part(step.sheet, 'formatRules', withSwaps(to.sheet(step.sheet).parts.formatRules, step.items, formatRuleKind))
      return
    case 'scenarios': {
      const next = withSwaps(to.sheet(step.sheet).parts.scenarios ?? [], step.items, scenarioKind)
      to.part(step.sheet, 'scenarios', next.length === 0 ? undefined : next)
      return
    }
    case 'pivots': {
      const next = withSwaps(to.sheet(step.sheet).parts.pivots ?? [], step.items, pivotKind)
      to.part(step.sheet, 'pivots', next.length === 0 ? undefined : next)
      return
    }
    case 'tables':
      to.part(step.sheet, 'tables', withSwaps(to.sheet(step.sheet).parts.tables, step.items, tableKind))
      return
    case 'notes':
      to.part(step.sheet, 'notes', withSwaps(to.sheet(step.sheet).parts.notes, step.items, noteKind))
      return
    case 'drawings':
      to.part(step.sheet, 'drawings', withSwaps(to.sheet(step.sheet).parts.drawings, step.items, drawingKind))
      return
    case 'sparklines':
      to.part(step.sheet, 'sparklines', withSwaps(to.sheet(step.sheet).parts.sparklines, step.items, sparklineKind))
      return
    case 'filter':
      to.part(step.sheet, 'filter', maybeBack(to.sheet(step.sheet).parts.filter, step.from, step.to, readFilter))
      return
    case 'rangePolicies':
      to.part(step.sheet, 'rangePolicies', step.to.length === 0 ? undefined : step.to)
      return
    case 'protection':
      to.part(
        step.sheet,
        'protection',
        maybeBack(to.sheet(step.sheet).parts.protection, step.from, step.to, readProtection),
      )
      return
    case 'view':
      to.part(step.sheet, 'view', backIn(to.sheet(step.sheet).parts.view, step.from, step.to, readView))
      return
    case 'page':
      to.part(step.sheet, 'page', backIn(to.sheet(step.sheet).parts.page, step.from, step.to, readPage))
      return
    case 'standard':
      to.part(step.sheet, 'standardWidth', step.to.standardWidth)
      to.part(step.sheet, 'standardHeight', step.to.standardHeight)
      return
    case 'self': {
      const { name, visibility } = to.sheet(step.sheet)
      to.rename(step.sheet, {
        name: step.from.name === step.to.name ? Schema.decodeUnknownSync(UserText)(name) : step.to.name,
        visibility: step.from.visibility === step.to.visibility ? visibility : step.to.visibility,
      })
      return
    }
    case 'sheetIn':
      to.addSheet(wholeSheet(book, step.sheet), step.after, step.copied === true ? 'copy' : 'add')
      return
    case 'sheetOut':
      to.removeSheet(step.sheet, step.copied)
      return
    case 'sheetMoved':
      to.moveSheet(step.sheet, step.after)
      return
    case 'names':
      to.names(withSwaps(book.names, step.items, nameKind))
      return
    case 'outside':
      to.outside(withSwaps(book.outside, step.items, outsideKind))
      return
    case 'structure':
      to.structure(step.to)
      return
    case 'calculation':
      to.calculation(backIn(book.calculation, step.from, step.to, readCalculation))
      return
    case 'title':
      to.title(step.to)
      return
    case 'comments':
      to.comments(margin(book.margin.comments, step.items, (v) => Schema.decodeUnknownSync(Comment)(v)))
      return
    case 'citedLinks':
      to.citedLinks(margin(book.margin.links, step.items, (v) => Schema.decodeUnknownSync(Link)(v)))
      return
    case 'results':
      to.results(step.sheet, step.cells)
      return
    case 'picture':
      to.picture(step.path, step.to)
      return
    case 'kept':
      to.kept(step.path, step.to)
      return
    case 'went':
      to.went(step)
      return
    case 'sources':
      to.sources(margin(book.margin.sources, step.items, (v) => Schema.decodeUnknownSync(Source)(v)))
      return
  }
}
const maybeBack = <T extends object>(
  now: T | null,
  from: T | null,
  to: T | null,
  read: (value: unknown) => T,
): T | null => (now === null || from === null || to === null ? to : backIn(now, from, to, read))
